
# Static order-3 rANS compressor

import time

TEXT_FILE_PATH = "testdata2.txt"
COMPRESSED_FILE_PATH = "testdata2.an3"
TEST_DECODE_PATH = "testdata2.out"

# Read text file into memory as an unsigned byte array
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

# Write byte array to a file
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
# Range Asymmetric Numeral Systems (rANS), static order-3 model
#
# The probability of each byte is conditioned on the three bytes before it,
# (prev3 << 16) | (prev2 << 8) | prev1 (missing history at the start of the data is zero).
# Each context that occurs has its own frequency table summing to PROB_SCALE.
# ---------------------------------------------------------------------------
import struct
from bisect import bisect_right
from collections import Counter

PROB_BITS = 12                  # frequencies are scaled to sum to 2**PROB_BITS
PROB_SCALE = 1 << PROB_BITS
RANS_L = 1 << 23                # lower bound of the normalised state interval
CTX_MASK = 0xFFFFFF             # three bytes of context


def print_progress(label: str, done: int, total: int, last_percent: int) -> int:
    '''
    Prints the progress bar when the integer percentage changed.
    Returns the percentage that is now displayed.
    '''
    percent = 100 if total == 0 else done * 100 // total
    if percent != last_percent:
        filled = percent // 2
        print(f"\r{label}: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
    return percent


def normalize(counts: dict) -> dict:
    '''
    Scales a {symbol: count} dict so the frequencies sum to PROB_SCALE.
    Every symbol present keeps a frequency of at least 1.
    '''
    total = sum(counts.values())
    freqs = {s: max(1, c * PROB_SCALE // total) for s, c in counts.items()}
    diff = PROB_SCALE - sum(freqs.values())
    if diff >= 0:
        freqs[max(freqs, key=freqs.get)] += diff
    else:
        # Rounding up the rare symbols overshot; take the excess from the largest ones.
        while diff < 0:
            biggest = max(freqs, key=freqs.get)
            take = min(-diff, freqs[biggest] - 1)
            freqs[biggest] -= take
            diff += take
    return freqs


def build_models(data: bytearray) -> dict:
    '''
    Returns {context: {symbol: frequency}} for every 3-byte context that occurs.
    '''
    prev1 = b"\x00" + bytes(data[:-1])
    prev2 = b"\x00\x00" + bytes(data[:-2])
    prev3 = b"\x00\x00\x00" + bytes(data[:-3])
    per_context = {}
    for (p3, p2, p1, sym), count in Counter(zip(prev3, prev2, prev1, data)).items():
        per_context.setdefault((p3 << 16) | (p2 << 8) | p1, {})[sym] = count
    return {ctx: normalize(c) for ctx, c in per_context.items()}


def pack_header(total: int, models: dict) -> bytearray:
    '''
    Header layout: original length (uint64), number of contexts (uint32), then for
    each context in ascending order: context (3 bytes: uint8 high, uint16 low),
    symbol count (uint16), and (uint8 symbol, uint16 frequency) pairs.
    '''
    header = bytearray(struct.pack(">QI", total, len(models)))
    for ctx in sorted(models):
        model = models[ctx]
        header += struct.pack(">BHH", ctx >> 16, ctx & 0xFFFF, len(model))
        for sym in sorted(model):
            header += struct.pack(">BH", sym, model[sym])
    return header


def unpack_header(encoded: bytearray):
    '''Returns (original length, models, offset of the first byte after the header).'''
    total, context_count = struct.unpack_from(">QI", encoded, 0)
    pos = 12
    models = {}
    for _ in range(context_count):
        ctx_hi, ctx_lo, n = struct.unpack_from(">BHH", encoded, pos)
        ctx = (ctx_hi << 16) | ctx_lo
        pos += 5
        model = {}
        for _ in range(n):
            sym, freq = struct.unpack_from(">BH", encoded, pos)
            pos += 3
            model[sym] = freq
        if sum(model.values()) != PROB_SCALE:
            raise ValueError("Corrupt frequency table")
        models[ctx] = model
    return total, models, pos


def rans_encode(data: bytearray) -> bytearray:
    '''
    Compresses data with order-3 rANS. Output layout:
        header | 4-byte final state | renormalisation bytes
    '''
    total = len(data)
    if total == 0:
        return pack_header(0, {})

    models = build_models(data)
    header = pack_header(total, models)

    # Debug: print the size of the models and header
    symbol_count = sum(len(m) for m in models.values())
    print(f"Contexts: {len(models)}, header size: {len(header) / 1024:.2f} KB")
    print(f"Total model size: {symbol_count} symbols, with a size of {symbol_count * 3} bytes.")

    # table[ctx][sym] = (frequency, cumulative frequency of the symbols below sym)
    table = {}
    for ctx, model in models.items():
        running, entries = 0, {}
        for sym in sorted(model):
            entries[sym] = (model[sym], running)
            running += model[sym]
        table[ctx] = entries

    # rANS encodes in reverse so that the decoder produces symbols in order.
    # Bytes are emitted in reverse order too and flipped at the end.
    out = bytearray()
    x = RANS_L
    last_percent = -1
    step = max(1, total // 1000)
    x_max_base = (RANS_L >> PROB_BITS) << 8

    for i in range(total - 1, -1, -1):
        s = data[i]
        if i > 2:
            ctx = (data[i - 3] << 16) | (data[i - 2] << 8) | data[i - 1]
        elif i == 2:
            ctx = (data[0] << 8) | data[1]
        else:
            ctx = data[0] if i == 1 else 0
        f, c = table[ctx][s]
        x_max = x_max_base * f
        while x >= x_max:
            out.append(x & 0xFF)
            x >>= 8
        q, r = divmod(x, f)
        x = (q << PROB_BITS) + r + c
        if (total - i) % step == 0:
            last_percent = print_progress("Encoding", total - i, total, last_percent)

    print_progress("Encoding", total, total, last_percent)
    print()

    # Flush the final 32-bit state (low byte first, since we reverse below).
    for _ in range(4):
        out.append(x & 0xFF)
        x >>= 8
    out.reverse()
    return header + out


def rans_decode(encoded: bytearray) -> bytearray:
    '''
    Decompresses data produced by rans_encode.
    '''
    try:
        total, models, pos = unpack_header(encoded)
    except struct.error:
        raise ValueError("Encoded data is too short to contain a valid header")
    if total == 0:
        return bytearray()

    # Per-context tables: symbols (ascending), the cumulative start of each symbol's
    # slot range, and its frequency. A slot is mapped back to a symbol with bisect,
    # which keeps memory small even when tens of thousands of contexts occur.
    tables = {}
    for ctx, model in models.items():
        syms = sorted(model)
        starts, running = [], 0
        for sym in syms:
            starts.append(running)
            running += model[sym]
        tables[ctx] = (syms, starts, [model[sym] for sym in syms])

    x = int.from_bytes(encoded[pos:pos + 4], "big")
    pos += 4
    mask = PROB_SCALE - 1
    out = bytearray(total)
    ctx = 0
    last_percent = -1
    step = max(1, total // 1000)

    for i in range(total):
        slot = x & mask
        syms, starts, freqs = tables[ctx]
        k = bisect_right(starts, slot) - 1
        s = syms[k]
        out[i] = s
        x = freqs[k] * (x >> PROB_BITS) + slot - starts[k]
        while x < RANS_L:
            x = (x << 8) | encoded[pos]
            pos += 1
        ctx = ((ctx << 8) | s) & CTX_MASK
        if (i + 1) % step == 0:
            last_percent = print_progress("Decoding", i + 1, total, last_percent)

    print_progress("Decoding", total, total, last_percent)
    print()
    return out


def main() -> None:
    original = read_unsigned_byte_array(TEXT_FILE_PATH)
    print(f"rANS, read {len(original)} bytes from {TEXT_FILE_PATH}")

    # Compress and measure time
    start_time = time.perf_counter()
    encoded = rans_encode(original)
    print(f"Time spent: {(time.perf_counter() - start_time) / 60:.2f} minutes")
    print(f"Compression ratio: {len(encoded) / len(original):.2%} with a size of {len(encoded) / 1024:.2f} KB")
    write_unsigned_byte_array(COMPRESSED_FILE_PATH, encoded)

    # Decompress and check fidelity
    decoded = rans_decode(read_unsigned_byte_array(COMPRESSED_FILE_PATH))
    write_unsigned_byte_array(TEST_DECODE_PATH, decoded)
    if decoded == original:
        print("Verification: PASSED (decoded output matches the original)")
    else:
        print("Verification: FAILED (decoded output differs from the original)")
        raise SystemExit(1)

if __name__ == "__main__":
    main()
