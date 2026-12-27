INPUT_FILE = "testdata2.txt"
ENCODED_FILE = "testdata2.by1"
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
# Bayesian compression
#
# Bitwise arithmetic coding driven by Bayesian model averaging:
#   * Each context model (order 0..MAX_ORDER bytes of history) keeps bit counts
#     per context and predicts with the posterior-mean of a Beta prior
#     (Krichevsky-Trofimov style estimator): p1 = (n1 + a) / (n0 + n1 + 2a).
#   * The models are combined by weighting each with its (exponentially
#     forgotten) posterior probability, i.e. the product of the likelihoods it
#     assigned to the bits seen so far.
# Encoder and decoder run the identical model, so decoding is exact.
# ---------------------------------------------------------------------------
import math
import time

MAX_ORDER = 5          # contexts of 0..6 previous bytes
ALPHA = 0.4            # Beta prior pseudo-count per outcome
FORGET = 0.97          # decay of log-posterior (lets weights adapt to the data)
PROB_BITS = 16
PROB_MAX = (1 << PROB_BITS) - 1


class _BayesModel:
    def __init__(self):
        self.tables = [dict() for _ in range(MAX_ORDER + 1)]
        self.logw = [0.0] * (MAX_ORDER + 1)
        self.history = 0          # last bytes, packed
        self.node = 1             # partial byte with leading 1
        self.slots = None
        self.ps = None

    def predict(self) -> int:
        """Return P(next bit = 1) as an integer in [1, PROB_MAX]."""
        self.slots = []
        self.ps = []
        for order in range(MAX_ORDER + 1):
            ctx = (self.history & ((1 << (8 * order)) - 1), self.node)
            slot = self.tables[order].get(ctx)
            if slot is None:
                slot = self.tables[order][ctx] = [0, 0]
            self.slots.append(slot)
            self.ps.append((slot[1] + ALPHA) / (slot[0] + slot[1] + 2 * ALPHA))
        m = max(self.logw)
        ws = [math.exp(l - m) for l in self.logw]
        p = sum(w * q for w, q in zip(ws, self.ps)) / sum(ws)
        return min(PROB_MAX, max(1, int(p * (PROB_MAX + 1))))

    def update(self, bit: int) -> None:
        for i, (slot, p1) in enumerate(zip(self.slots, self.ps)):
            self.logw[i] = FORGET * self.logw[i] + math.log(p1 if bit else 1.0 - p1)
            slot[bit] += 1
        self.node = (self.node << 1) | bit
        if self.node >= 256:
            self.history = ((self.history << 8) | (self.node & 0xFF)) & ((1 << (8 * MAX_ORDER)) - 1)
            self.node = 1


def _split(x1: int, x2: int, p: int) -> int:
    r = x2 - x1
    return x1 + (r >> PROB_BITS) * p + (((r & PROB_MAX) * p) >> PROB_BITS)


def bayesian_encode(data: bytearray) -> bytearray:
    '''
    Compresses data with Bayesian-averaged context models + arithmetic coding.
    Output: 4-byte big-endian original length followed by the coded bits.
    '''
    out = bytearray(len(data).to_bytes(4, "big"))
    model = _BayesModel()
    x1, x2 = 0, 0xFFFFFFFF
    total = len(data)
    last_percent = -1
    for index, byte in enumerate(data):
        percent = index * 100 // total
        if percent != last_percent:
            last_percent = percent
            filled = percent * 50 // 100
            print(f"\rEncoding: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
        for shift in range(7, -1, -1):
            bit = (byte >> shift) & 1
            xmid = _split(x1, x2, model.predict())
            if bit:
                x2 = xmid
            else:
                x1 = xmid + 1
            model.update(bit)
            while (x1 ^ x2) & 0xFF000000 == 0:
                out.append(x2 >> 24)
                x1 = (x1 << 8) & 0xFFFFFFFF
                x2 = ((x2 << 8) & 0xFFFFFFFF) | 0xFF
    out += x1.to_bytes(4, "big")
    if total:
        print(f"\rEncoding: [{'#' * 50}] 100%", flush=True)
    return out


def bayesian_decode(data: bytearray) -> bytearray:
    '''
    Inverse of bayesian_encode: returns the original byte array.
    '''
    n = int.from_bytes(data[:4], "big")
    pos = 4
    padded = bytes(data) + b"\0" * 8
    x = int.from_bytes(padded[pos:pos + 4], "big")
    pos += 4
    model = _BayesModel()
    x1, x2 = 0, 0xFFFFFFFF
    out = bytearray()
    last_percent = -1
    for index in range(n):
        percent = index * 100 // n
        if percent != last_percent:
            last_percent = percent
            filled = percent * 50 // 100
            print(f"\rDecoding: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
        byte = 0
        for _ in range(8):
            xmid = _split(x1, x2, model.predict())
            if x <= xmid:
                bit = 1
                x2 = xmid
            else:
                bit = 0
                x1 = xmid + 1
            model.update(bit)
            byte = (byte << 1) | bit
            while (x1 ^ x2) & 0xFF000000 == 0:
                x1 = (x1 << 8) & 0xFFFFFFFF
                x2 = ((x2 << 8) & 0xFFFFFFFF) | 0xFF
                if pos >= len(padded):
                    padded += b"\0" * 8
                x = ((x << 8) & 0xFFFFFFFF) | padded[pos]
                pos += 1
        out.append(byte)
    if n:
        print(f"\rDecoding: [{'#' * 50}] 100%", flush=True)
    return out


if __name__ == "__main__":
    input_data = read_unsigned_byte_array(INPUT_FILE)
    print(f"Bayesian1, read {len(input_data) / (1024 * 1024):.2f} MB from {INPUT_FILE}")
    start_time = time.perf_counter()
    compressed = bayesian_encode(input_data)
    print(f"Time spent: {(time.perf_counter() - start_time) / 60:.2f} minutes")
    print(f"Compressed to {len(compressed) / (1024):.2f} KB.")
    print(f"Compression ratio: {len(compressed) / len(input_data):.2%}")
    write_unsigned_byte_array(ENCODED_FILE, compressed)
    
    # Decode
    decoded = bayesian_decode(compressed)
    write_unsigned_byte_array(DECODED_FILE, decoded)
    print(f"{len(input_data)} -> {len(compressed)} bytes "
          f"({len(compressed) / max(1, len(input_data)):.2%}), "
          f"roundtrip {'OK' if decoded == input_data else 'MISMATCH'}")


'''
Bayesian1, read 9.54 MB from testdata2.txt
Encoding: [##################################################] 100%
Time spent: 9.39 minutes
Compressed to 2779.59 KB.
Compression ratio: 28.46%
'''