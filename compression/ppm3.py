
import time
import helper_functions as hf # pyright: ignore[reportMissingImports]

# Global constants and variables
INPUT_FILE_PATH = "testdata2.mtf"
ENCODED_FILE_PATH = "testdata2.ppm3"
DECODED_FILE_PATH = "testdata2.out"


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

# Model size cap: when the table holds more contexts than this, contexts seen only once are
# pruned (and the whole table cleared if that is not enough). Encoder and decoder do this at
# the same point, so they stay in step. Roughly 0.5 KB of RAM per context.
DEFAULT_MAX_CONTEXTS = 1_000_000

# Order used by main()
ENCODE_ORDER = 5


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


def _prune(table: dict, max_contexts: int) -> None:
    '''
    Keeps the model within max_contexts: drops contexts seen only once, and clears the table
    if that does not bring it under three quarters of the budget. Deterministic, so the
    decoder prunes exactly as the encoder did.
    '''
    if len(table) <= max_contexts:
        return
    for key in [key for key, node in table.items() if node[0] <= 1]:
        del table[key]
    if len(table) > max_contexts * 3 // 4:
        table.clear()


def _read_varint(data: bytes, pos: int):
    '''Returns (value, next_pos). Raises ValueError if the data ends mid-number.'''
    value = 0
    shift = 0
    while True:
        if pos >= len(data):
            raise ValueError("truncated PPM header")
        byte = data[pos]
        pos += 1
        value |= (byte & 0x7F) << shift
        shift += 7
        if not byte & 0x80:
            return value, pos


def _write_varint(value: int) -> bytearray:
    out = bytearray()
    while value >= 0x80:
        out.append((value & 0x7F) | 0x80)
        value >>= 7
    out.append(value)
    return out


def ppm_encode(data: bytes, max_order: int = DEFAULT_MAX_ORDER,
               max_contexts: int = DEFAULT_MAX_CONTEXTS) -> bytearray:
    '''
    Compresses a byte stream with PPM and returns the compressed bytes.

    For each byte the model looks for the longest recent context (up to max_order
    previous bytes) that has been seen before and codes the byte from the counts in that
    context. If the byte has not followed that context, an escape is coded and the next
    shorter context is tried, excluding symbols already ruled out, down to order 0 and
    finally a flat 256-symbol alphabet. Counts are updated as it goes, so the decoder
    rebuilds exactly the same model. Escape probabilities use PPMD: each symbol gets
    (count - 1/2) and the escape gets (distinct symbols / 2), out of the context total. It is
    done in integers by doubling everything: symbol 2*count-1, escape distinct, total
    2*total. The probabilities drive an arithmetic coder.

    max_order trades compression for time and memory: 3-5 is the usual range for text.
    Memory is bounded by max_contexts (see _prune).

    Stream layout: 1 byte max_order, the input length as a varint, max_contexts as a varint,
    then the arithmetic coded data.
    '''
    if not 0 <= max_order <= MAX_ORDER_LIMIT:
        raise ValueError(f"max_order must be between 0 and {MAX_ORDER_LIMIT}, got {max_order}")
    if max_contexts < 1:
        raise ValueError(f"max_contexts must be at least 1, got {max_contexts}")

    data = bytes(data)
    out = bytearray([max_order])
    out += _write_varint(len(data))
    out += _write_varint(max_contexts)
    if not data:
        return out

    encoder = _ArithmeticEncoder()
    table = {}                           # context bytes -> [total, {symbol: count}]
    total_bytes = len(data)
    for i, symbol in enumerate(data):
        # Redraw the progress bar only when the whole-number percentage changes
        if i % (total_bytes // 100 + 1) == 0:
            hf.print_progress("Encoding", i, total_bytes)

        history = data[max(0, i - max_order):i]   # only the bytes any context can use
        top = min(max_order, i)
        excluded = set()
        found = -1                       # order that predicted the symbol (-1: none)

        for k in range(top, -1, -1):
            node = table.get(history[len(history) - k:] if k else b"")
            if node is None:
                continue
            counts = node[1]
            sym_low = -1                 # start of the symbol's slice, if it is in this context
            if excluded:
                # One pass: totals of the non-excluded symbols and the symbol's slice start
                total = 0
                distinct = 0
                for sym, c in counts.items():
                    if sym in excluded:
                        continue
                    if sym == symbol:
                        sym_low = 2 * total - distinct
                    total += c
                    distinct += 1
                if distinct == 0:
                    continue             # every symbol here is excluded: escape is certain
            else:
                total = node[0]
                distinct = len(counts)
                if symbol in counts:
                    c_before = 0
                    n_before = 0
                    for sym, c in counts.items():
                        if sym == symbol:
                            break
                        c_before += c
                        n_before += 1
                    sym_low = 2 * c_before - n_before

            if sym_low >= 0:
                encoder.encode(sym_low, sym_low + 2 * counts[symbol] - 1, 2 * total)
                found = k
                break
            encoder.encode(2 * total - distinct, 2 * total, 2 * total)   # escape
            excluded.update(counts)

        if found < 0:
            # Order -1: flat distribution over the symbols not yet excluded
            cum_low = symbol - sum(1 for e in excluded if e < symbol)
            encoder.encode(cum_low, cum_low + 1, 256 - len(excluded))

        _update(table, history, symbol, max(found, 0), top)
        _prune(table, max_contexts)

    hf.print_progress("Encoding", total_bytes, total_bytes)   # finish the bar and move to a new line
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

    length, pos = _read_varint(data, 1)
    max_contexts, pos = _read_varint(data, pos)

    out = bytearray()
    if length == 0:
        return out

    decoder = _ArithmeticDecoder(data, pos)
    table = {}

    next_report = 0                      # output index at which the bar next advances

    for i in range(length):
        # Redraw the progress bar only when the whole-number percentage changes
        if i % (length // 100 + 1) == 0:
            hf.print_progress("Decoding", i, length)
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

            grand = 2 * total            # PPMD: symbols weigh 2*count-1, escape weighs distinct
            target = decoder.target(grand)
            if target >= grand - distinct:
                decoder.consume(grand - distinct, grand, grand)   # escape
                excluded.update(counts)
                continue
            cum = 0
            for sym, c in counts.items():
                if sym in excluded:
                    continue
                weight = 2 * c - 1
                if target < cum + weight:
                    decoder.consume(cum, cum + weight, grand)
                    symbol = sym
                    break
                cum += weight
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
        _prune(table, max_contexts)

    hf.print_progress("Decoding", length, length)   # finish the bar and move to a new line
    return out


#------------------------------------------------------------------------------
# Main
#------------------------------------------------------------------------------

def main():
    # Read the input file and show stats
    input_data = hf.read_unsigned_byte_array(INPUT_FILE_PATH)
    print(f"PPM3 (PPM + AC, order-{ENCODE_ORDER}), read {len(input_data)/1024/1024:.2f} MB from {INPUT_FILE_PATH}")

    # Start the encoding and who time it took, plus compression ratio
    start_time = time.perf_counter()
    encoded_data = ppm_encode(input_data, ENCODE_ORDER)
    end_time = time.perf_counter()
    elapsed_time = end_time - start_time
    compression_ratio = len(encoded_data) / len(input_data) if input_data else 0
    print(f"PPM3 encoding took {elapsed_time:.2f} seconds")
    print(f"Compression ratio: {compression_ratio:.2%}, with encoded data size at {len(encoded_data)/1024:.2f} KB")
    hf.write_unsigned_byte_array(ENCODED_FILE_PATH, encoded_data)

    # Decode the encoded data and write to the output file, compare with the original
    output_data = ppm_decode(encoded_data)
    hf.write_unsigned_byte_array(DECODED_FILE_PATH, output_data)
    if input_data == output_data:
        print("Decoding successful, output matches the original input.")
    else:
        print("Decoding failed, output does not match the original input.")

if __name__ == "__main__":
    main()

'''
Results for testdata2.txt:
order-5: 37.03, 25.18%
order-6: 47.17, 25.32%
'''