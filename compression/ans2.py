TEXT_FILE_PATH = "testdata1.txt"
#TEXT_FILE_PATH = "testdata2.phrase_replaced1"
COMPRESSED_FILE_PATH = "testdata1.an2"
TEST_DECODE_PATH = "testdata1.out"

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

# ---------------------------------------------------------------------------------------------
# Tabled Asymmetric Numeral Systems (tANS) with a 3-byte window: every byte is coded with a table
# chosen by the CONTEXT_LENGTH bytes before it (the context). With the default of 2 the window is 3 bytes.
# ---------------------------------------------------------------------------------------------
from array import array
from collections import Counter

CONTEXT_LENGTH = 2        # number of previous bytes used as context (0 = one table for the whole stream)
TABLE_LOG = 11            # every context uses a table of L = 2**TABLE_LOG states
TABLE_SIZE = 1 << TABLE_LOG


def _normalize_freqs(counts: dict[int, int]) -> dict[int, int]:
    '''
    Scales symbol counts so they sum to exactly TABLE_SIZE, keeping every present symbol >= 1.
    '''
    total = sum(counts.values())
    freqs = {s: max(1, c * TABLE_SIZE // total) for s, c in counts.items()}
    diff = TABLE_SIZE - sum(freqs.values())
    if diff > 0:
        freqs[max(freqs, key=freqs.get)] += diff  # give the leftover to the most frequent symbol
    while diff < 0:
        for s in sorted(freqs, key=freqs.get, reverse=True):
            take = min(freqs[s] - 1, -diff)
            freqs[s] -= take
            diff += take
            if diff == 0:
                break
    return freqs


def _spread_symbols(freqs: dict[int, int]) -> list[int]:
    '''
    Spreads each symbol over the TABLE_SIZE states in proportion to its frequency.
    Encoder and decoder both call this with the same (sorted) freqs, so the layout is identical.
    '''
    step = (TABLE_SIZE >> 1) + (TABLE_SIZE >> 3) + 3  # odd, so it visits every state exactly once
    mask = TABLE_SIZE - 1
    table = [0] * TABLE_SIZE
    pos = 0
    for sym in sorted(freqs):
        for _ in range(freqs[sym]):
            table[pos] = sym
            pos = (pos + step) & mask
    return table


def tans_encode(byte_array: bytes) -> bytearray:
    '''
    Compresses a byte stream with tANS using a context of the previous CONTEXT_LENGTH bytes.
    Output format (all integers big-endian):
      - 4 bytes: original length in bytes
      - 1 byte: context length n used (the decoder reads it from here, not from CONTEXT_LENGTH)
      - 4 bytes: number of contexts C that occur in the data
      - for each of the C contexts, ascending:
          n bytes: the previous n bytes as one big-endian number (missing history counts as 0)
          2 bytes: number of symbols N in the context
          N entries of 3 bytes: symbol (1 byte) + normalised frequency (2 bytes)
      - 2 bytes: final encoder state
      - the renormalisation bits, MSB first, last byte zero-padded
    tANS encodes in reverse, so the bits are written back to front and the decoder reads forward.
    param byte_array: The data to compress.
    return: The compressed byte array.
    '''
    total = len(byte_array)
    n = CONTEXT_LENGTH
    if not 0 <= n <= 8:
        raise ValueError("CONTEXT_LENGTH must be between 0 and 8")
    mask = (1 << (8 * n)) - 1
    output = bytearray(total.to_bytes(4, "big"))
    output.append(n)

    # Count symbols per context
    context_counts: dict[int, Counter] = {}
    ctx = 0
    for b in byte_array:
        counter = context_counts.get(ctx)
        if counter is None:
            counter = context_counts[ctx] = Counter()
        counter[b] += 1
        ctx = ((ctx << 8) | b) & mask

    # Build the encoding table of every context and write its frequencies to the header
    output.extend(len(context_counts).to_bytes(4, "big"))
    # context -> ({symbol: (freq, start)}, slots), where slots[start + rank] is the state index of that rank
    tables: dict[int, tuple[dict[int, tuple[int, int]], array]] = {}
    for context in sorted(context_counts):
        freqs = _normalize_freqs(context_counts[context])
        output.extend(context.to_bytes(n, "big"))
        output.extend(len(freqs).to_bytes(2, "big"))
        starts: dict[int, tuple[int, int]] = {}
        start = 0
        for sym in sorted(freqs):
            output.append(sym)
            output.extend(freqs[sym].to_bytes(2, "big"))
            starts[sym] = (freqs[sym], start)
            start += freqs[sym]
        symbol_at = _spread_symbols(freqs)
        slots = array("H", bytes(2 * TABLE_SIZE))
        fill = {sym: starts[sym][1] for sym in starts}
        for index, sym in enumerate(symbol_at):  # ascending index == ascending rank of each symbol
            slots[fill[sym]] = index
            fill[sym] += 1
        tables[context] = (starts, slots)

    # Encode back to front, collecting (bits, bit count) chunks
    chunk_bits = array("H")
    chunk_len = array("B")
    state = TABLE_SIZE
    step = max(1, total // 100)
    for i in range(total - 1, -1, -1):
        if (total - 1 - i) % step == 0:
            percent = (total - 1 - i) * 100 // total
            filled = percent // 2
            print(f"\rEncoding: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
        # the n bytes before position i; a shorter slice at the start equals zero-padded history
        ctx = int.from_bytes(byte_array[max(0, i - n):i], "big")
        starts, slots = tables[ctx]
        freq, start = starts[byte_array[i]]
        nb = state.bit_length() - freq.bit_length()
        v = state >> nb
        if v < freq:
            nb -= 1
            v = state >> nb
        chunk_bits.append(state & ((1 << nb) - 1))
        chunk_len.append(nb)
        state = TABLE_SIZE + slots[start + v - freq]

    output.extend(state.to_bytes(2, "big"))

    # The decoder runs forward, so write the chunks in reverse order of creation
    bit_buffer = 0
    bit_count = 0
    for k in range(len(chunk_len) - 1, -1, -1):
        nb = chunk_len[k]
        bit_buffer = (bit_buffer << nb) | chunk_bits[k]
        bit_count += nb
        while bit_count >= 8:
            bit_count -= 8
            output.append((bit_buffer >> bit_count) & 0xFF)
        bit_buffer &= (1 << bit_count) - 1
    if bit_count:
        output.append((bit_buffer << (8 - bit_count)) & 0xFF)
    print(f"\rEncoding: [{'#' * 50}] 100%")
    return output


def tans_decode(compressed: bytes) -> bytearray:
    '''
    Decompresses a byte stream produced by tans_encode.
    Rebuilds each context's decoding table from the stored frequencies, then walks the bit stream
    forward, using the previously decoded bytes (the stored context length) to pick the table.
    param compressed: The compressed byte array.
    return: The decompressed byte array.
    '''
    total = int.from_bytes(compressed[0:4], "big")
    n = compressed[4]
    mask = (1 << (8 * n)) - 1
    context_count = int.from_bytes(compressed[5:9], "big")
    pos = 9

    # Each entry packs: symbol (8 bits) | bits to read (4 bits) << 8 | base state << 12
    decode_tables: dict[int, array] = {}
    for _ in range(context_count):
        context = int.from_bytes(compressed[pos:pos + n], "big")
        count = int.from_bytes(compressed[pos + n:pos + n + 2], "big")
        pos += n + 2
        freqs = {}
        for _ in range(count):
            freqs[compressed[pos]] = int.from_bytes(compressed[pos + 1:pos + 3], "big")
            pos += 3
        symbol_at = _spread_symbols(freqs)
        next_value = dict(freqs)
        table = array("I", bytes(4 * TABLE_SIZE))
        for index in range(TABLE_SIZE):
            sym = symbol_at[index]
            v = next_value[sym]
            next_value[sym] = v + 1
            nb = TABLE_LOG - (v.bit_length() - 1)
            table[index] = sym | (nb << 8) | ((v << nb) << 12)
        decode_tables[context] = table

    state = int.from_bytes(compressed[pos:pos + 2], "big")
    pos += 2
    output = bytearray()
    if total == 0:
        return output

    data = compressed
    end = len(data)
    acc = 0          # bit accumulator
    acc_bits = 0
    ctx = 0
    step = max(1, total // 100)
    for i in range(total):
        if i % step == 0:
            percent = i * 100 // total
            filled = percent // 2
            print(f"\rDecoding: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
        entry = decode_tables[ctx][state - TABLE_SIZE]
        sym = entry & 0xFF
        nb = (entry >> 8) & 0xF
        while acc_bits < nb:
            acc = (acc << 8) | (data[pos] if pos < end else 0)
            pos += 1
            acc_bits += 8
        acc_bits -= nb
        bits = (acc >> acc_bits) & ((1 << nb) - 1)
        acc &= (1 << acc_bits) - 1
        state = (entry >> 12) + bits
        output.append(sym)
        ctx = ((ctx << 8) | sym) & mask
    print(f"\rDecoding: [{'#' * 50}] 100%")
    return output


def main():
    import time
    original = read_unsigned_byte_array(TEXT_FILE_PATH)
    print(f"Read {len(original)} bytes from {TEXT_FILE_PATH}")
    start_time = time.perf_counter()
    encoded = tans_encode(original)
    print(f"Time spent: {(time.perf_counter() - start_time) / 60:.2f} minutes")
    print(f"Compressed to {len(encoded)} bytes.")
    print(f"Compression ratio: {len(encoded) / max(1, len(original)):.2f}")
    write_unsigned_byte_array(COMPRESSED_FILE_PATH, encoded)
    decoded = tans_decode(read_unsigned_byte_array(COMPRESSED_FILE_PATH))
    write_unsigned_byte_array(TEST_DECODE_PATH, decoded)
    print(f"Round trip {'OK' if decoded == original else 'MISMATCH'}")

if __name__ == "__main__":
    main()