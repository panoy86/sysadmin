import struct
from collections import Counter
import time

INPUT_FILE = "testdata2.txt"
OUTPUT_FILE = "testdata2.by3"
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

def _progress(label, done, total):
    percent = done * 100 // total
    filled = percent * 50 // 100
    print(f"\r{label}: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)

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


if __name__ == "__main__":
    original = read_unsigned_byte_array(INPUT_FILE)
    print(f"Read {len(original)} bytes from {INPUT_FILE}")
    start_time = time.perf_counter()
    compressed = bayesian_word_encode(original)
    print(f"Time spent: {(time.perf_counter() - start_time) / 60:.2f} minutes")
    write_unsigned_byte_array(OUTPUT_FILE, compressed)
    decoded = bayesian_word_decode(compressed)
    write_unsigned_byte_array(DECODED_FILE, decoded)
    print(f"{len(original)} -> {len(compressed)} bytes "
          f"({len(compressed) / max(1, len(original)):.2%}), "
          f"roundtrip {'OK' if decoded == original else 'MISMATCH'}")
