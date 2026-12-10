INPUT_FILE = "testdata2.txt"
OUTPUT_FILE = "testdata2.by2"
DECODED_FILE = "testdata2.out" # Use for comparing original input file to ensure correctness after decoding

def read_unsigned_byte_array(path: str) -> bytearray:
    '''
    Reads the contents of a file as an unsigned byte array and returns it.
    If the file cannot be opened or read (missing, no permission, is a directory, etc.),
    prints the reason and exits with status 1.
    '''
    try:
        with open(path, "rb") as file:
            return bytearray(file.read())
    except OSError as error:
        print(f"Error: cannot read '{path}': {error.strerror or error}")
        raise SystemExit(1)

def write_unsigned_byte_array(path: str, data: bytearray) -> None:
    '''
    Writes the byte array to a file.
    If the file cannot be opened or written, prints the reason and exits with status 1.
    '''
    try:
        with open(path, "wb") as file:
            file.write(data)
    except OSError as error:
        print(f"Error: cannot write '{path}': {error.strerror or error}")
        raise SystemExit(1)



# ---------------------------------------------------------------------------
# Bayesian compression with a Group Normal-Jeffreys prior (BC-GNJ)
# (Louizos, Ullrich & Welling, "Bayesian Compression for Deep Learning", 2017)
#
# BC-GNJ compresses a neural network. To apply it to a byte stream the data is
# coded in two parts (an MDL / two-part code):
#   1. MODEL: a small byte-predictor network (previous 2 bytes -> next byte,
#      one hidden layer of HIDDEN units) is trained on the input with
#        - factorised Gaussian posteriors on all weights (local reparam. trick),
#        - one multiplicative scale z_i per hidden unit with a Group
#          Normal-Jeffreys prior  w_ij ~ N(0, z_i^2),  p(z_i) ~ 1/|z_i|,
#      by maximising the ELBO:  mean NLL(data) + KL / n.
#      Afterwards units with large log-alpha_i = log(var z_i / mean z_i^2) are
#      PRUNED, and the remaining weights are QUANTISED to a grid whose step is
#      tied to the posterior standard deviation (reduced bit precision).
#      The pruned/quantised weights are entropy coded into the output.
#   2. DATA: the bytes are arithmetic coded with the quantised network.
# Output layout: u32 length | u8 units kept | f32 step1 | f32 step2 | AC stream
# ---------------------------------------------------------------------------
import math
import os
import struct
for _v in ("OPENBLAS_NUM_THREADS", "MKL_NUM_THREADS", "OMP_NUM_THREADS"):
    os.environ.setdefault(_v, "4")   # many threads are slower on these small matrices
import numpy as np

HIDDEN = 32            # hidden units before pruning
CTX = 512              # one-hot inputs: prev byte (0..255) + prev-prev byte (256..511)
TRAIN_SAMPLES = 60000  # max positions used to train the network
TRAIN_STEPS = 600
BATCH = 1024
LOGA_PRUNE = 0.0       # prune unit when log alpha_z > this
STEP_SCALES = (0.25, 0.5, 1, 2, 4, 8)   # encoder tries these quantiser coarsenesses
K1, K2, K3 = 0.63576, 1.87320, 1.48695  # KL approximation constants (Molchanov et al.)
PROB_BITS = 16
PROB_MAX = (1 << PROB_BITS) - 1


# ---- binary arithmetic coder (same interface for encode/decode/cost) ------
def _split(x1, x2, p):
    r = x2 - x1
    return x1 + (r >> PROB_BITS) * p + (((r & PROB_MAX) * p) >> PROB_BITS)


class _BitEncoder:
    def __init__(self):
        self.out = bytearray()
        self.x1, self.x2 = 0, 0xFFFFFFFF

    def code(self, bit, p1):
        xmid = _split(self.x1, self.x2, p1)
        if bit:
            self.x2 = xmid
        else:
            self.x1 = xmid + 1
        while (self.x1 ^ self.x2) & 0xFF000000 == 0:
            self.out.append(self.x2 >> 24)
            self.x1 = (self.x1 << 8) & 0xFFFFFFFF
            self.x2 = ((self.x2 << 8) & 0xFFFFFFFF) | 0xFF
        return bit

    def finish(self):
        return self.out + self.x1.to_bytes(4, "big")


class _BitDecoder:
    def __init__(self, data):
        self.data = bytes(data) + b"\0" * 8
        self.pos = 4
        self.x = int.from_bytes(self.data[:4], "big")
        self.x1, self.x2 = 0, 0xFFFFFFFF

    def code(self, _bit, p1):
        xmid = _split(self.x1, self.x2, p1)
        if self.x <= xmid:
            bit = 1
            self.x2 = xmid
        else:
            bit = 0
            self.x1 = xmid + 1
        while (self.x1 ^ self.x2) & 0xFF000000 == 0:
            self.x1 = (self.x1 << 8) & 0xFFFFFFFF
            self.x2 = ((self.x2 << 8) & 0xFFFFFFFF) | 0xFF
            if self.pos >= len(self.data):
                self.data += b"\0" * 8
            self.x = ((self.x << 8) & 0xFFFFFFFF) | self.data[self.pos]
            self.pos += 1
        return bit


class _CostCoder:
    """Counts the bits an encoder would spend (used to choose the quantiser)."""
    def __init__(self):
        self.bits = 0.0

    def code(self, bit, p1):
        self.bits -= math.log2((p1 if bit else PROB_MAX + 1 - p1) / (PROB_MAX + 1))
        return bit


# ---- entropy coding of quantised integer weights ---------------------------
class _IntModel:
    """Adaptive (Beta/KT) bit models for zero flag, sign-free magnitude code."""
    def __init__(self):
        self.counts = {}
        self.last_zero = {}

    def p(self, ctx):
        n0, n1 = self.counts.get(ctx, (0, 0))
        return min(PROB_MAX, max(1, int((n1 + 0.4) / (n0 + n1 + 0.8) * (PROB_MAX + 1))))

    def update(self, ctx, bit):
        n = self.counts.get(ctx, (0, 0))
        self.counts[ctx] = (n[0] + (not bit), n[1] + bool(bit))


def _abit(c, m, ctx, bit):
    bit = c.code(bit, m.p(ctx))
    m.update(ctx, bit)
    return bit


def _code_int(c, m, kind, v):
    """Encode v (or decode when v is None) with Elias-gamma-like adaptive code."""
    enc = v is not None
    zero = _abit(c, m, (kind, "z", m.last_zero.get(kind, 0)), int(v == 0) if enc else 0)
    m.last_zero[kind] = zero
    if zero:
        return 0
    neg = c.code(int(v < 0) if enc else 0, 1 << (PROB_BITS - 1))
    mag = abs(v) if enc else 0
    nbits = mag.bit_length() if enc else 0
    k = 1
    while k < 40 and _abit(c, m, (kind, "u", k), int(nbits > k) if enc else 0):
        k += 1
    nbits = k
    value = 1
    for j in range(nbits - 2, -1, -1):
        b = (mag >> j) & 1 if enc else 0
        if j == nbits - 2:
            b = _abit(c, m, (kind, "m", nbits), b)
        else:
            b = c.code(b, 1 << (PROB_BITS - 1))
        value = (value << 1) | b
    return -value if neg else value


def _code_weights(c, m, q, units):
    """q = dict of int arrays (or None entries when decoding); returns the arrays."""
    enc = q is not None
    W1 = np.zeros((CTX, units), dtype=np.int64)
    b1 = np.zeros(units, dtype=np.int64)
    W2 = np.zeros((units, 256), dtype=np.int64)
    b2 = np.zeros(256, dtype=np.int64)
    for u in range(units):
        for r in range(CTX):
            W1[r, u] = _code_int(c, m, "W1", int(q["W1"][r, u]) if enc else None)
    for u in range(units):
        b1[u] = _code_int(c, m, "B1", int(q["b1"][u]) if enc else None)
    for u in range(units):
        for k in range(256):
            W2[u, k] = _code_int(c, m, "W2", int(q["W2"][u, k]) if enc else None)
    for k in range(256):
        b2[k] = _code_int(c, m, "B2", int(q["b2"][k]) if enc else None)
    return {"W1": W1, "b1": b1, "W2": W2, "b2": b2}


# ---- the predictor network -------------------------------------------------
def _predict(W1, b1, W2, b2, i1, i2):
    """P(next byte | prev bytes i1, i2). Identical code path in encoder/decoder."""
    h = np.maximum(W1[i1] + W1[256 + i2] + b1, 0.0)
    logits = h @ W2 + b2
    e = np.exp(logits - logits.max())
    return e / e.sum()


def _code_symbol(c, p, sym):
    """Code one byte through a binary tree whose node probabilities come from p."""
    cum = np.concatenate(([0.0], np.cumsum(p))).tolist()
    lo, hi = 0, 256
    for level in range(8):
        mid = (lo + hi) >> 1
        p1 = (cum[hi] - cum[mid]) / (cum[hi] - cum[lo])
        p16 = min(PROB_MAX, max(1, int(p1 * (PROB_MAX + 1))))
        bit = c.code((sym >> (7 - level)) & 1 if sym is not None else 0, p16)
        if bit:
            lo = mid
        else:
            hi = mid
    return lo


def _contexts(arr):
    prev1 = np.concatenate(([0], arr[:-1])).astype(np.int64)
    prev2 = np.concatenate(([0, 0], arr[:-2]))[:len(arr)].astype(np.int64)
    return prev1, prev2


def _sigmoid(x):
    return 1.0 / (1.0 + np.exp(-x))


def _progress(label, done, total):
    percent = done * 100 // total
    filled = percent * 50 // 100
    print(f"\r{label}: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)


# ---- variational training (BC-GNJ) ----------------------------------------
def _train(arr, n_eff):
    rng = np.random.default_rng(0)
    i1_all, i2_all = _contexts(arr)
    pos = np.arange(len(arr))
    if len(pos) > TRAIN_SAMPLES:
        pos = np.sort(rng.choice(pos, TRAIN_SAMPLES, replace=False))
    i1, i2, y = i1_all[pos], 256 + i2_all[pos], arr[pos].astype(np.int64)
    N, H = len(pos), HIDDEN
    B = min(BATCH, N)

    P = {
        "M1": rng.normal(0, 0.1, (CTX, H)), "L1": np.full((CTX, H), -9.0),
        "mz": np.ones(H), "lz": np.full(H, -9.0), "b1": np.zeros(H),
        "M2": rng.normal(0, 0.1, (H, 256)), "L2": np.full((H, 256), -9.0),
        "b2": np.zeros(256),
    }
    m = {k: np.zeros_like(v) for k, v in P.items()}
    s = {k: np.zeros_like(v) for k, v in P.items()}
    seen = np.zeros(CTX, dtype=bool)
    seen[i1] = True
    seen[i2] = True

    for step in range(1, TRAIN_STEPS + 1):
        lr = 0.02 * 0.5 * (1 + math.cos(math.pi * step / TRAIN_STEPS)) + 1e-4
        bi = rng.integers(0, N, B)
        a1, a2, yb = i1[bi], i2[bi], y[bi]
        V1, V2, sz = np.exp(P["L1"]), np.exp(P["L2"]), np.exp(0.5 * P["lz"])
        # forward (local reparameterisation trick)
        mu_a = P["M1"][a1] + P["M1"][a2]
        v_a = V1[a1] + V1[a2]
        s_a = np.sqrt(v_a + 1e-12)
        e1, e2, e3 = rng.standard_normal((B, H)), rng.standard_normal((B, 256)), rng.standard_normal((B, H))
        a = mu_a + s_a * e1
        z = P["mz"] + sz * e3
        pre = z * a + P["b1"]
        h = np.maximum(pre, 0)
        mu_o = h @ P["M2"] + P["b2"]
        v_o = (h * h) @ V2
        s_o = np.sqrt(v_o + 1e-12)
        logits = mu_o + s_o * e2
        logits -= logits.max(1, keepdims=True)
        pr = np.exp(logits)
        pr /= pr.sum(1, keepdims=True)
        # backward
        d_lg = pr
        d_lg[np.arange(B), yb] -= 1
        d_lg /= B
        G = {}
        G["b2"] = d_lg.sum(0)
        dv_o = d_lg * e2 / (2 * s_o)
        G["M2"] = h.T @ d_lg
        G["L2"] = ((h * h).T @ dv_o) * V2
        dh = d_lg @ P["M2"].T + 2 * h * (dv_o @ V2.T)
        dpre = dh * (pre > 0)
        G["b1"] = dpre.sum(0)
        dz = dpre * a
        da = dpre * z
        G["mz"] = dz.sum(0)
        G["lz"] = (dz * e3).sum(0) * 0.5 * sz
        dv_a = da * e1 / (2 * s_a)
        X = np.zeros((B, CTX))
        X[np.arange(B), a1] = 1
        X[np.arange(B), a2] = 1
        G["M1"] = X.T @ da
        G["L1"] = X.T @ dv_a
        G["L1"] *= V1
        # KL / n_eff : weights N(0,1) prior (conditional on z), z log-uniform (GNJ)
        inv = 1.0 / n_eff
        G["M1"][seen] += inv * P["M1"][seen]
        G["L1"][seen] += inv * 0.5 * (V1[seen] - 1)
        G["M2"] += inv * P["M2"]
        G["L2"] += inv * 0.5 * (V2 - 1)
        la = P["lz"] - np.log(P["mz"] ** 2 + 1e-8)
        sg = _sigmoid(K2 + K3 * la)
        dla = -K1 * K3 * sg * (1 - sg) - 0.5 * _sigmoid(-la)
        G["lz"] += inv * dla
        G["mz"] += inv * dla * (-2 * P["mz"] / (P["mz"] ** 2 + 1e-8))
        # Adam
        for k in P:
            m[k] = 0.9 * m[k] + 0.1 * G[k]
            s[k] = 0.999 * s[k] + 0.001 * G[k] ** 2
            P[k] -= lr * (m[k] / (1 - 0.9 ** step)) / (np.sqrt(s[k] / (1 - 0.999 ** step)) + 1e-8)
        for k in ("L1", "L2", "lz"):
            np.clip(P[k], -14, 1, out=P[k])
        if step % 10 == 0 or step == TRAIN_STEPS:
            _progress("Training", step, TRAIN_STEPS)
    print()
    P["seen"] = seen
    return P, (i1, i2, y)


def _quantise(P, scale):
    """Prune units by log-alpha, quantise rest on a posterior-std-derived grid."""
    la = P["lz"] - np.log(P["mz"] ** 2 + 1e-8)
    alive = np.where((la <= LOGA_PRUNE) & (np.abs(P["mz"]) > 1e-3))[0]
    W1 = (P["mz"][alive] * P["M1"][:, alive])
    sd1 = (np.abs(P["mz"][alive]) * np.exp(0.5 * P["L1"][:, alive]))[P["seen"]]
    sd2 = np.exp(0.5 * P["L2"][alive])
    d1 = float(np.float32(scale * 2 * np.median(sd1))) if sd1.size else 1.0
    d2 = float(np.float32(scale * 2 * np.median(sd2))) if sd2.size else 1.0
    q = {
        "W1": np.rint(W1 / d1).astype(np.int64),
        "b1": np.rint(P["b1"][alive] / d1).astype(np.int64),
        "W2": np.rint(P["M2"][alive] / d2).astype(np.int64),
        "b2": np.rint(P["b2"] / d2).astype(np.int64),
    }
    return len(alive), d1, d2, q


def _dequantise(q, d1, d2):
    return (q["W1"] * d1).astype(np.float64), (q["b1"] * d1).astype(np.float64), \
           (q["W2"] * d2).astype(np.float64), (q["b2"] * d2).astype(np.float64)


def _estimate_data_bits(q, d1, d2, samples, n):
    i1, i2, y = samples
    W1, b1, W2, b2 = _dequantise(q, d1, d2)
    h = np.maximum(W1[i1] + W1[i2] + b1, 0.0)
    lg = h @ W2 + b2
    lg -= lg.max(1, keepdims=True)
    logp = lg - np.log(np.exp(lg).sum(1, keepdims=True))
    return -logp[np.arange(len(y)), y].sum() / math.log(2) * n / len(y)


def bayesian_encode(data: bytearray) -> bytearray:
    '''
    Compresses data using Bayesian compression with a Group Normal-Jeffreys prior
    (BC-GNJ): trains/prunes/quantises a small byte-predictor network, stores its
    compressed weights, then arithmetic codes the data with it.
    '''
    n = len(data)
    if n == 0:
        return bytearray(struct.pack(">IBff", 0, 0, 1.0, 1.0))
    arr = np.frombuffer(bytes(data), dtype=np.uint8)
    P, samples = _train(arr, n)

    best = None
    for scale in STEP_SCALES:                       # pick coarseness minimising total size
        units, d1, d2, q = _quantise(P, scale)
        cost = _CostCoder()
        _code_weights(cost, _IntModel(), q, units)
        total = cost.bits + _estimate_data_bits(q, d1, d2, samples, n)
        if best is None or total < best[0]:
            best = (total, units, d1, d2, q)
    _, units, d1, d2, q = best

    enc = _BitEncoder()
    _code_weights(enc, _IntModel(), q, units)
    W1, b1, W2, b2 = _dequantise(q, d1, d2)
    prev1 = prev2 = 0
    last = -1
    for t, byte in enumerate(data):
        percent = t * 100 // n
        if percent != last:
            last = percent
            _progress("Encoding", t, n)
        _code_symbol(enc, _predict(W1, b1, W2, b2, prev1, prev2), byte)
        prev2, prev1 = prev1, byte
    print(f"\rEncoding: [{'#' * 50}] 100%", flush=True)
    return bytearray(struct.pack(">IBff", n, units, d1, d2)) + enc.finish()


def bayesian_decode(data: bytearray) -> bytearray:
    '''
    Inverse of bayesian_encode: returns the original byte array.
    '''
    n, units, d1, d2 = struct.unpack(">IBff", bytes(data[:13]))
    out = bytearray()
    if n == 0:
        return out
    d1, d2 = float(d1), float(d2)
    dec = _BitDecoder(data[13:])
    q = _code_weights(dec, _IntModel(), None, units)
    W1, b1, W2, b2 = _dequantise(q, d1, d2)
    prev1 = prev2 = 0
    for _ in range(n):
        byte = _code_symbol(dec, _predict(W1, b1, W2, b2, prev1, prev2), None)
        out.append(byte)
        prev2, prev1 = prev1, byte
    return out


if __name__ == "__main__":
    original = read_unsigned_byte_array(INPUT_FILE)
    compressed = bayesian_encode(original)
    write_unsigned_byte_array(OUTPUT_FILE, compressed)
    decoded = bayesian_decode(compressed)
    write_unsigned_byte_array(DECODED_FILE, decoded)
    print(f"{len(original)} -> {len(compressed)} bytes "
          f"({len(compressed) / max(1, len(original)):.2%}), "
          f"roundtrip {'OK' if decoded == original else 'MISMATCH'}")


# ---------------------------------------------------------------------------
# Sparse Bayesian word weights
# ---------------------------------------------------------------------------
from collections import Counter


class BayesianWeights:
    """
    Sparse Bayesian word model. Only observed words / word pairs are stored;
    everything unseen is given its weight on demand from the Dirichlet prior.

      unigram: P(w)        = (c(w) + a) / (N + a*V)            (Dirichlet(a) prior)
      bigram : P(w | prev) = (c(prev,w) + b*P(w)) / (c(prev) + b)
               i.e. a Dirichlet prior centred on the unigram posterior, so an
               unseen pair keeps the weight b*P(w) / (c(prev) + b) (back-off).
    """
    __slots__ = ("vocab", "index", "unigram", "bigram", "prev_total",
                 "n_words", "alpha", "beta")

    def __init__(self, vocab, unigram, bigram, prev_total, n_words, alpha, beta):
        self.vocab = vocab                  # id -> word (bytes), in order of first appearance
        self.index = {w: i for i, w in enumerate(vocab)}
        self.unigram = unigram              # id -> count
        self.bigram = bigram                # prev id -> {next id: count}  (observed only)
        self.prev_total = prev_total        # prev id -> number of successors seen
        self.n_words = n_words
        self.alpha, self.beta = alpha, beta

    def weight(self, word: bytes) -> float:
        """Posterior-mean probability of a word (unseen words share the prior mass)."""
        i = self.index.get(word)
        c = self.unigram[i] if i is not None else 0
        return (c + self.alpha) / (self.n_words + self.alpha * (len(self.vocab) + 1))

    def weight_given(self, prev: bytes, word: bytes) -> float:
        """Posterior-mean probability of `word` following `prev`."""
        p = self.weight(word)
        pi, wi = self.index.get(prev), self.index.get(word)
        if pi is None:
            return p
        c = self.bigram[pi].get(wi, 0) if wi is not None else 0
        return (c + self.beta * p) / (self.prev_total[pi] + self.beta)

    def add(self, prev, word: bytes) -> bool:
        """Observe `word` (after `prev`, or None): update counts online.
        Returns True if the word is new to the vocabulary."""
        i = self.index.get(word)
        new = i is None
        if new:
            i = len(self.vocab)
            self.vocab.append(word)
            self.index[word] = i
            self.unigram.append(0)
        self.unigram[i] += 1
        self.n_words += 1
        if prev is not None:
            pi = self.index[prev]
            d = self.bigram.setdefault(pi, {})
            d[i] = d.get(i, 0) + 1
            self.prev_total[pi] = self.prev_total.get(pi, 0) + 1
        return new

    def stored_pairs(self) -> int:
        return sum(len(d) for d in self.bigram.values())


def bayesian_weights(data: bytearray, alpha: float = 0.5, beta: float = 1.0) -> BayesianWeights:
    '''
    Builds a sparse Bayesian word model from the byte stream. "Words" are the
    strings separated by the blank character (0x20); empty strings are ignored.
    Returns a BayesianWeights object holding the vocabulary, observed unigram
    counts and observed word-pair counts, with posterior weights available via
    .weight(word) and .weight_given(prev, word).
    '''
    words = [w for w in bytes(data).split(b" ") if w]
    counts = Counter(words)
    vocab = [w for w, _ in counts.most_common()]
    index = {w: i for i, w in enumerate(vocab)}
    unigram = [counts[w] for w in vocab]
    bigram = {}
    prev_total = {}
    for a, b in zip(words, words[1:]):
        ia, ib = index[a], index[b]
        d = bigram.setdefault(ia, {})
        d[ib] = d.get(ib, 0) + 1
        prev_total[ia] = prev_total.get(ia, 0) + 1
    return BayesianWeights(vocab, unigram, bigram, prev_total, len(words), alpha, beta)


# ---------------------------------------------------------------------------
# Word-level encoder built on BayesianWeights
#
# The stream is split on blanks (b" ") into word tokens (empty tokens keep runs
# of blanks, so b" ".join(tokens) restores the input exactly). The model is
# BayesianWeights learned ONLINE (the decoder rebuilds the same counts), with
# the weights of bayesian_weights() scaled x4 to integers for the coder:
#   stage 1  successor of the previous word, P ~ 4*c(prev,w), escape ~ 4*beta
#   stage 2  unigram word,            P ~ 4*c(w) + 4*alpha, NEW-word ~ 4*alpha
#   stage 3  a NEW word is spelled out with an adaptive order-1 byte model,
#            ended by a blank (which cannot occur inside a word).
# Output: u32 token count | arithmetic-coded stream
# ---------------------------------------------------------------------------
from ppm import _Encoder, _Decoder


class _Fenwick:
    """Growable Fenwick tree over word frequencies (prefix sums + search)."""
    def __init__(self):
        self.cap = 1024
        self.vals = []
        self.total = 0
        self.t = [0] * (self.cap + 1)

    def _rebuild(self):
        self.t = [0] * (self.cap + 1)
        for i, v in enumerate(self.vals):
            j = i + 1
            while j <= self.cap:
                self.t[j] += v
                j += j & -j

    def add(self, i, d):
        while i >= len(self.vals):
            self.vals.append(0)
        if i >= self.cap:
            while i >= self.cap:
                self.cap *= 2
            self.vals[i] += d
            self.total += d
            self._rebuild()
            return
        self.vals[i] += d
        self.total += d
        j = i + 1
        while j <= self.cap:
            self.t[j] += d
            j += j & -j

    def prefix(self, i):
        r = 0
        while i > 0:
            r += self.t[i]
            i -= i & -i
        return r

    def find(self, target):
        """Return (index, cumulative-before) with prefix(index) <= target < prefix(index+1)."""
        pos, rest = 0, target
        step = self.cap
        while step:
            nxt = pos + step
            if nxt <= self.cap and self.t[nxt] <= rest:
                pos = nxt
                rest -= self.t[nxt]
            step >>= 1
        return pos, target - rest


class _EncSide:
    def __init__(self):
        self.ac = _Encoder()

    def choose(self, freqs, idx):
        self.ac.encode(sum(freqs[:idx]), freqs[idx], sum(freqs))
        return idx

    def choose_word(self, fen, new_freq, wid):
        total = fen.total + new_freq
        if wid is None:
            self.ac.encode(fen.total, new_freq, total)
            return None
        self.ac.encode(fen.prefix(wid), fen.vals[wid], total)
        return wid


class _DecSide:
    def __init__(self, data):
        self.ac = _Decoder(data)

    def choose(self, freqs, _idx):
        total = sum(freqs)
        t = self.ac.target(total)
        cum = 0
        for i, f in enumerate(freqs):
            if t < cum + f:
                self.ac.consume(cum, f, total)
                return i
            cum += f

    def choose_word(self, fen, new_freq, _wid):
        total = fen.total + new_freq
        t = self.ac.target(total)
        if t >= fen.total:
            self.ac.consume(fen.total, new_freq, total)
            return None
        wid, cum = fen.find(t)
        self.ac.consume(cum, fen.vals[wid], total)
        return wid


class _WordCoder:
    def __init__(self, alpha, beta):
        self.w = BayesianWeights([], [], {}, {}, 0, alpha, beta)
        self.fen = _Fenwick()
        self.new_freq = max(1, round(4 * alpha))
        self.esc = max(1, round(4 * beta))
        self.spell = {}

    def _spell(self, side, word):
        ctx, out = 256, bytearray()
        chars = (word + b" ") if word is not None else None
        k = 0
        while True:
            freqs = self.spell.setdefault(ctx, [1] * 256)
            sym = side.choose(freqs, chars[k] if chars is not None else None)
            freqs[sym] += 2
            k += 1
            if sym == 32:
                return bytes(out)
            out.append(sym)
            ctx = sym

    def code(self, side, prev, word):
        """Encode `word` (or decode when None) given the previous word."""
        enc = word is not None
        w = self.w
        wid = w.index.get(word) if enc else None
        pid = w.index.get(prev) if prev is not None else None
        if pid is not None and pid in w.bigram:                    # stage 1
            succ = list(w.bigram[pid].items())
            freqs = [4 * c for _, c in succ] + [self.esc]
            idx = None
            if enc:
                idx = len(succ)
                for k, (sid, _) in enumerate(succ):
                    if sid == wid:
                        idx = k
                        break
            choice = side.choose(freqs, idx)
            if choice < len(succ):
                wid = succ[choice][0]
                word = w.vocab[wid]
                self._observe(prev, word)
                return word
        wid = side.choose_word(self.fen, self.new_freq, wid)       # stage 2
        word = w.vocab[wid] if wid is not None else self._spell(side, word)   # stage 3
        self._observe(prev, word)
        return word

    def _observe(self, prev, word):
        if self.w.add(prev, word):
            self.fen.add(len(self.w.vocab) - 1, self.new_freq)
        self.fen.add(self.w.index[word], 4)


def bayesian_word_encode(data: bytearray, alpha: float = 0.5, beta: float = 1.0) -> bytearray:
    '''
    Word-level Bayesian encoder: models "words" (strings separated by blanks) with
    the sparse BayesianWeights structure (learned online) and arithmetic codes
    each word; unseen words are spelled out. Inverse: bayesian_word_decode.
    '''
    tokens = bytes(data).split(b" ")
    side, coder = _EncSide(), _WordCoder(alpha, beta)
    total, last, prev = len(tokens), -1, None
    for t, word in enumerate(tokens):
        percent = t * 100 // total
        if percent != last:
            last = percent
            _progress("Encoding", t, total)
        coder.code(side, prev, word)
        prev = word
    print(f"\rEncoding: [{'#' * 50}] 100%", flush=True)
    return bytearray(struct.pack(">I", total)) + side.ac.finish()


def bayesian_word_decode(data: bytearray, alpha: float = 0.5, beta: float = 1.0) -> bytearray:
    '''
    Inverse of bayesian_word_encode (use the same alpha and beta).
    '''
    (total,) = struct.unpack(">I", bytes(data[:4]))
    side, coder = _DecSide(bytes(data[4:])), _WordCoder(alpha, beta)
    tokens, prev = [], None
    for _ in range(total):
        prev = coder.code(side, prev, None)
        tokens.append(prev)
    return bytearray(b" ".join(tokens))
