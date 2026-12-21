# PPM (Prediction by Partial Matching), escape method C with symbol exclusion,
# driven by a 32-bit arithmetic coder with underflow handling.
#
# For each byte the model tries the longest context (up to MAX_ORDER previous
# bytes). If the byte was seen in that context it is coded with its frequency;
# otherwise an ESCAPE is coded and the next shorter context is tried (symbols
# already ruled out by longer contexts are excluded). Order -1 is a uniform
# distribution over the bytes not yet excluded.
import time

# Global constants and variables
INPUT_FILE_PATH = "testdata2.bwt"
ENCODED_FILE_PATH = "testdata2.ppm2"
DECODED_FILE_PATH = "testdata2.out"

#------------------------------------------------------------------------------
# Utility functions for reading and writing unsigned byte arrays
# Provides functions to read and write byte arrays from/to files safely.
#------------------------------------------------------------------------------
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


#------------------------------------------------------------------------------
# PPM2 model and arithmetic encoder constants
#------------------------------------------------------------------------------

MAX_ORDER = 5
MAX_COUNT = 255        # halve a context's counts when one exceeds this
PREC = 32
TOP = (1 << PREC) - 1
HALF = 1 << (PREC - 1)
QUARTER = 1 << (PREC - 2)

class _PPMModel:
    def __init__(self):
        self.tables = [dict() for _ in range(MAX_ORDER + 1)]
        self.hist = bytearray()

    def _ctx(self, order: int) -> bytes:
        return bytes(self.hist[len(self.hist) - order:]) if order else b""

    def levels(self):
        """Yield the context count-dicts to try, longest first."""
        for order in range(min(MAX_ORDER, len(self.hist)), -1, -1):
            d = self.tables[order].get(self._ctx(order))
            if d:
                yield d

    def update(self, sym: int) -> None:
        for order in range(min(MAX_ORDER, len(self.hist)) + 1):
            d = self.tables[order].setdefault(self._ctx(order), {})
            d[sym] = d.get(sym, 0) + 1
            if d[sym] > MAX_COUNT:
                for k in d:
                    d[k] = (d[k] + 1) >> 1
        self.hist.append(sym)


class _Encoder:
    def __init__(self):
        self.low, self.high, self.pending = 0, TOP, 0
        self.bits = []

    def _emit(self, bit):
        self.bits.append(bit)
        self.bits.extend([1 - bit] * self.pending)
        self.pending = 0

    def encode(self, cum, freq, total):
        r = self.high - self.low + 1
        self.high = self.low + r * (cum + freq) // total - 1
        self.low = self.low + r * cum // total
        while True:
            if self.high < HALF:
                self._emit(0)
            elif self.low >= HALF:
                self._emit(1)
                self.low -= HALF
                self.high -= HALF
            elif self.low >= QUARTER and self.high < HALF + QUARTER:
                self.pending += 1
                self.low -= QUARTER
                self.high -= QUARTER
            else:
                break
            self.low <<= 1
            self.high = (self.high << 1) | 1

    def finish(self) -> bytearray:
        self.pending += 1
        self._emit(0 if self.low < QUARTER else 1)
        while len(self.bits) % 8:
            self.bits.append(0)
        out = bytearray()
        for i in range(0, len(self.bits), 8):
            b = 0
            for bit in self.bits[i:i + 8]:
                b = (b << 1) | bit
            out.append(b)
        return out


class _Decoder:
    def __init__(self, data: bytes):
        self.data, self.pos = data, 0
        self.low, self.high = 0, TOP
        self.value = 0
        for _ in range(PREC):
            self.value = (self.value << 1) | self._bit()

    def _bit(self):
        i = self.pos >> 3
        bit = (self.data[i] >> (7 - (self.pos & 7))) & 1 if i < len(self.data) else 0
        self.pos += 1
        return bit

    def target(self, total):
        r = self.high - self.low + 1
        return ((self.value - self.low + 1) * total - 1) // r

    def consume(self, cum, freq, total):
        r = self.high - self.low + 1
        self.high = self.low + r * (cum + freq) // total - 1
        self.low = self.low + r * cum // total
        while True:
            if self.high < HALF:
                pass
            elif self.low >= HALF:
                self.low -= HALF
                self.high -= HALF
                self.value -= HALF
            elif self.low >= QUARTER and self.high < HALF + QUARTER:
                self.low -= QUARTER
                self.high -= QUARTER
                self.value -= QUARTER
            else:
                break
            self.low <<= 1
            self.high = (self.high << 1) | 1
            self.value = (self.value << 1) | self._bit()


def _print_progress(label: str, completed: int, total: int) -> int:
    percent = completed * 100 // total if total else 100
    filled = completed * 50 // total if total else 50
    print(f"\r{label}: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
    return percent


def ppm_encode(data: bytearray) -> bytearray:
    '''
    Compresses data with PPMC (order 0..4, exclusions) + arithmetic coding.
    Output: 4-byte big-endian original length followed by the coded bits.
    '''
    model, enc = _PPMModel(), _Encoder()
    data_length = len(data)
    last_percent = _print_progress("Encoding", 0, data_length)
    for index, sym in enumerate(data, 1):
        excluded = set()
        done = False
        for d in model.levels():
            items = [(s, c) for s, c in d.items() if s not in excluded]
            if not items:
                continue
            esc = len(items)
            total = sum(c for _, c in items) + esc
            if sym in d:
                cum = 0
                for s, c in items:
                    if s == sym:
                        break
                    cum += c
                enc.encode(cum, d[sym], total)
                done = True
                break
            enc.encode(total - esc, esc, total)
            excluded.update(d)
        if not done:
            rest = [s for s in range(256) if s not in excluded]
            enc.encode(rest.index(sym), 1, len(rest))
        model.update(sym)
        percent = index * 100 // data_length
        if percent != last_percent:
            last_percent = _print_progress("Encoding", index, data_length)
    print()
    return bytearray(len(data).to_bytes(4, "big")) + enc.finish()


def ppm_decode(data: bytearray) -> bytearray:
    '''
    Inverse of ppm_encode: returns the original byte array.
    '''
    n = int.from_bytes(data[:4], "big")
    model, dec = _PPMModel(), _Decoder(bytes(data[4:]))
    out = bytearray()
    last_percent = _print_progress("Decoding", 0, n)
    for index in range(1, n + 1):
        excluded = set()
        sym = None
        for d in model.levels():
            items = [(s, c) for s, c in d.items() if s not in excluded]
            if not items:
                continue
            esc = len(items)
            total = sum(c for _, c in items) + esc
            t = dec.target(total)
            if t >= total - esc:                      # escape
                dec.consume(total - esc, esc, total)
                excluded.update(d)
                continue
            cum = 0
            for s, c in items:
                if t < cum + c:
                    sym = s
                    dec.consume(cum, c, total)
                    break
                cum += c
            break
        if sym is None:
            rest = [s for s in range(256) if s not in excluded]
            i = dec.target(len(rest))
            sym = rest[i]
            dec.consume(i, 1, len(rest))
        out.append(sym)
        model.update(sym)
        percent = index * 100 // n
        if percent != last_percent:
            last_percent = _print_progress("Decoding", index, n)
    print()
    return out


#------------------------------------------------------------------------------
# Main
#------------------------------------------------------------------------------

def main():
    # Read the input file and show stats
    input_data = read_unsigned_byte_array(INPUT_FILE_PATH)
    print(f"PPM2, read {len(input_data)} bytes from {INPUT_FILE_PATH}")

    # Start the encoding and who time it took, plus compression ratio
    start_time = time.perf_counter()
    encoded_data = ppm_encode(input_data)
    end_time = time.perf_counter()
    elapsed_time = end_time - start_time
    compression_ratio = len(encoded_data) / len(input_data) if input_data else 0
    print(f"PPM2 encoding took {elapsed_time:.2f} seconds")
    print(f"Compression ratio: {compression_ratio:.2%}, with encoded data size at {len(encoded_data)/1024:.2f} KB")

    # Decode the encoded data and write to the output file, compare with the original
    output_data = ppm_decode(encoded_data)
    write_unsigned_byte_array(DECODED_FILE_PATH, output_data)
    if input_data == output_data:
        print("Decoding successful, output matches the original input.")
    else:
        print("Decoding failed, output does not match the original input.")

if __name__ == "__main__":
    main()