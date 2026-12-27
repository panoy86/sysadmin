
import time

# Global constants and variables
INPUT_FILE_PATH = "testdata1.txt"
ENCODED_FILE_PATH = "testdata1.ppm1"
DECODED_FILE_PATH = "testdata1.out"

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
# PPM (Prediction by Partial Matching), method C escapes, with symbol exclusion,
# driven by a 32-bit arithmetic coder.
#------------------------------------------------------------------------------

# Arithmetic coder precision. Context totals are kept below 2**16, far under the 2**30
# limit this precision allows, so the coder never runs out of resolution.
CODE_BITS = 32
TOP = (1 << CODE_BITS) - 1
HALF = 1 << (CODE_BITS - 1)
QUARTER = 1 << (CODE_BITS - 2)

# When the counts in one context add up to more than this they are halved, which keeps the
# totals small and lets the model adapt when the text changes style.
MAX_CONTEXT_TOTAL = 1 << 13

DEFAULT_MAX_ORDER = 4
MAX_ORDER_LIMIT = 16


class _ArithmeticEncoder:
    '''Integer arithmetic encoder (carry handled by counting pending bits).'''

    def __init__(self) -> None:
        self.low = 0
        self.high = TOP
        self.pending = 0
        self.out = bytearray()
        self._acc = 0                    # bits waiting to be written as whole bytes
        self._nbits = 0

    def _put(self, bit: int) -> None:
        self._acc = (self._acc << 1) | bit
        self._nbits += 1
        if self._nbits == 8:
            self.out.append(self._acc)
            self._acc = 0
            self._nbits = 0

    def _put_with_pending(self, bit: int) -> None:
        self._put(bit)
        while self.pending:
            self._put(1 - bit)
            self.pending -= 1

    def encode(self, cum_low: int, cum_high: int, total: int) -> None:
        '''Narrows the interval to the slice [cum_low, cum_high) out of total.'''
        span = self.high - self.low + 1
        self.high = self.low + span * cum_high // total - 1
        self.low = self.low + span * cum_low // total
        while True:
            if self.high < HALF:
                self._put_with_pending(0)
            elif self.low >= HALF:
                self._put_with_pending(1)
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
        '''Writes enough bits to pin down the final interval and returns the output.'''
        self.pending += 1
        self._put_with_pending(0 if self.low < QUARTER else 1)
        while self._nbits:               # pad the last byte with zeros
            self._put(0)
        return self.out


class _ArithmeticDecoder:
    '''Integer arithmetic decoder, the mirror of _ArithmeticEncoder.'''

    def __init__(self, data: bytes, pos: int) -> None:
        self.data = data
        self.pos = pos                   # next unread byte
        self._acc = 0
        self._nbits = 0
        self.low = 0
        self.high = TOP
        self.code = 0
        for _ in range(CODE_BITS):
            self.code = (self.code << 1) | self._get()

    def _get(self) -> int:
        if self._nbits == 0:
            # Past the end of the input the encoder's padding is all zeros
            self._acc = self.data[self.pos] if self.pos < len(self.data) else 0
            self.pos += 1
            self._nbits = 8
        self._nbits -= 1
        return (self._acc >> self._nbits) & 1

    def target(self, total: int) -> int:
        '''Returns the cumulative count the next symbol falls on, out of total.'''
        span = self.high - self.low + 1
        return ((self.code - self.low + 1) * total - 1) // span

    def consume(self, cum_low: int, cum_high: int, total: int) -> None:
        '''Removes the decoded slice [cum_low, cum_high) from the interval.'''
        span = self.high - self.low + 1
        self.high = self.low + span * cum_high // total - 1
        self.low = self.low + span * cum_low // total
        while True:
            if self.high < HALF:
                pass
            elif self.low >= HALF:
                self.low -= HALF
                self.high -= HALF
                self.code -= HALF
            elif self.low >= QUARTER and self.high < HALF + QUARTER:
                self.low -= QUARTER
                self.high -= QUARTER
                self.code -= QUARTER
            else:
                break
            self.low <<= 1
            self.high = (self.high << 1) | 1
            self.code = (self.code << 1) | self._get()


def _update(table: dict, history: bytes, symbol: int, lowest_order: int, top_order: int) -> None:
    '''
    Adds one occurrence of symbol to the contexts of orders lowest_order..top_order
    (update exclusion: orders below the one that predicted the symbol are left alone).
    Each context is a [total, {symbol: count}] pair and is created on first use.
    '''
    n = len(history)
    for k in range(lowest_order, top_order + 1):
        ctx = history[n - k:] if k else b""
        node = table.get(ctx)
        if node is None:
            table[ctx] = [1, {symbol: 1}]
            continue
        counts = node[1]
        counts[symbol] = counts.get(symbol, 0) + 1
        node[0] += 1
        if node[0] > MAX_CONTEXT_TOTAL:
            # Halve every count (never below 1, so symbols are not forgotten)
            total = 0
            for sym in counts:
                counts[sym] = (counts[sym] + 1) >> 1
                total += counts[sym]
            node[0] = total


def _write_varint(value: int) -> bytearray:
    out = bytearray()
    while value >= 0x80:
        out.append((value & 0x7F) | 0x80)
        value >>= 7
    out.append(value)
    return out


def ppm_encode(data: bytes, max_order: int = DEFAULT_MAX_ORDER) -> bytearray:
    '''
    Compresses a byte stream with PPM and returns the compressed bytes.

    For each byte the model looks for the longest recent context (up to max_order
    previous bytes) that has been seen before and codes the byte from the counts in that
    context. If the byte has not followed that context, an escape is coded and the next
    shorter context is tried, excluding symbols already ruled out, down to order 0 and
    finally a flat 256-symbol alphabet. Counts are updated as it goes, so the decoder
    rebuilds exactly the same model. Escape probabilities use PPMC (escape count = number
    of distinct symbols seen in the context). The probabilities drive an arithmetic coder.

    max_order trades compression for time and memory: 3-5 is the usual range for text.
    Memory grows with the input (one context per byte per order), so very large files
    need a low order.

    Stream layout: 1 byte max_order, the input length as a varint, then the arithmetic
    coded data.
    '''
    if not 0 <= max_order <= MAX_ORDER_LIMIT:
        raise ValueError(f"max_order must be between 0 and {MAX_ORDER_LIMIT}, got {max_order}")

    data = bytes(data)
    out = bytearray([max_order])
    out += _write_varint(len(data))
    if not data:
        return out

    encoder = _ArithmeticEncoder()
    table = {}                           # context bytes -> [total, {symbol: count}]

    total_bytes = len(data)
    next_report = 0                      # input index at which the bar next advances

    for i, symbol in enumerate(data):
        # Redraw the progress bar only when the whole-number percentage changes
        if i >= next_report:
            percent = i * 100 // total_bytes
            filled = percent * 50 // 100
            print(f"\rEncoding: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
            next_report = -(-(percent + 1) * total_bytes // 100)   # first index of the next percent
        history = data[max(0, i - max_order):i]   # only the bytes any context can use
        top = min(max_order, i)
        excluded = set()
        found = -1                       # order that predicted the symbol (-1: none)

        for k in range(top, -1, -1):
            node = table.get(history[len(history) - k:] if k else b"")
            if node is None:
                continue
            counts = node[1]
            if excluded:
                total = 0
                distinct = 0
                for sym, c in counts.items():
                    if sym not in excluded:
                        total += c
                        distinct += 1
            else:
                total = node[0]
                distinct = len(counts)
            if distinct == 0:
                continue                 # every symbol here is excluded: escape is certain

            if symbol in counts and symbol not in excluded:
                cum_low = 0
                for sym, c in counts.items():
                    if sym == symbol:
                        break
                    if sym not in excluded:
                        cum_low += c
                encoder.encode(cum_low, cum_low + counts[symbol], total + distinct)
                found = k
                break
            encoder.encode(total, total + distinct, total + distinct)   # escape
            excluded.update(counts)

        if found < 0:
            # Order -1: flat distribution over the symbols not yet excluded
            cum_low = symbol - sum(1 for e in excluded if e < symbol)
            encoder.encode(cum_low, cum_low + 1, 256 - len(excluded))

        _update(table, history, symbol, max(found, 0), top)

    print(f"\rEncoding: [{'#' * 50}] 100%", flush=True)   # finish the bar and move to a new line

    out += encoder.finish()
    return out


def ppm_decode(data: bytes) -> bytearray:
    '''
    Decompresses a stream produced by ppm_encode and returns the original bytes.
    Raises ValueError if the header is invalid.
    '''
    if not data:
        raise ValueError("empty input: missing PPM header")
    max_order = data[0]
    if max_order > MAX_ORDER_LIMIT:
        raise ValueError(f"invalid PPM header: max_order={max_order}")

    # Read the length varint
    pos = 1
    length = 0
    shift = 0
    while True:
        if pos >= len(data):
            raise ValueError("truncated PPM header")
        byte = data[pos]
        pos += 1
        length |= (byte & 0x7F) << shift
        shift += 7
        if not byte & 0x80:
            break

    out = bytearray()
    if length == 0:
        return out

    decoder = _ArithmeticDecoder(data, pos)
    table = {}

    next_report = 0                      # output index at which the bar next advances

    for i in range(length):
        # Redraw the progress bar only when the whole-number percentage changes
        if i >= next_report:
            percent = i * 100 // length
            filled = percent * 50 // 100
            print(f"\rDecoding: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
            next_report = -(-(percent + 1) * length // 100)   # first index of the next percent
        history = bytes(out[max(0, i - max_order):])
        top = min(max_order, i)
        excluded = set()
        symbol = -1
        found = -1

        for k in range(top, -1, -1):
            node = table.get(history[len(history) - k:] if k else b"")
            if node is None:
                continue
            counts = node[1]
            if excluded:
                total = 0
                distinct = 0
                for sym, c in counts.items():
                    if sym not in excluded:
                        total += c
                        distinct += 1
            else:
                total = node[0]
                distinct = len(counts)
            if distinct == 0:
                continue

            grand = total + distinct
            target = decoder.target(grand)
            if target >= total:
                decoder.consume(total, grand, grand)       # escape
                excluded.update(counts)
                continue
            cum = 0
            for sym, c in counts.items():
                if sym in excluded:
                    continue
                if target < cum + c:
                    decoder.consume(cum, cum + c, grand)
                    symbol = sym
                    break
                cum += c
            found = k
            break

        if symbol < 0:
            # Order -1: pick the target-th symbol that is not excluded
            flat_total = 256 - len(excluded)
            target = decoder.target(flat_total)
            decoder.consume(target, target + 1, flat_total)
            symbol = -1
            seen = 0
            for sym in range(256):
                if sym in excluded:
                    continue
                if seen == target:
                    symbol = sym
                    break
                seen += 1

        out.append(symbol)
        _update(table, history, symbol, max(found, 0), top)

    print(f"\rDecoding: [{'#' * 50}] 100%", flush=True)   # finish the bar and move to a new line

    return out


#------------------------------------------------------------------------------
# Main
#------------------------------------------------------------------------------

def main():
    # Read the input file and show stats
    max_order = 8
    input_data = read_unsigned_byte_array(INPUT_FILE_PATH)
    print(f"PPM1 (max order {max_order}), read {len(input_data)} bytes from {INPUT_FILE_PATH}")

    # Start the encoding and who time it took, plus compression ratio
    start_time = time.perf_counter()
    encoded_data = ppm_encode(input_data, max_order)
    end_time = time.perf_counter()
    elapsed_time = end_time - start_time
    compression_ratio = len(encoded_data) / len(input_data) if input_data else 0
    print(f"PPM1 encoding took {elapsed_time:.2f} seconds")
    print(f"Compression ratio: {compression_ratio:.2%}, with encoded data size at {len(encoded_data)/1024:.2f} KB")
    write_unsigned_byte_array(ENCODED_FILE_PATH, encoded_data)

    # Decode the encoded data and write to the output file, compare with the original
    output_data = ppm_decode(encoded_data)
    write_unsigned_byte_array(DECODED_FILE_PATH, output_data)
    if input_data == output_data:
        print("Decoding successful, output matches the original input.")
    else:
        print("Decoding failed, output does not match the original input.")

if __name__ == "__main__":
    main()