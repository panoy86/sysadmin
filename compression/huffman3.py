# Static three-level Huffman coding implementation with order-2 context (prediction based on previous two symbols)

import heapq, time
from collections import Counter

# Global constants and variables
TEXT_FILE_PATH = "testdata1.an2"
COMPRESSED_FILE_PATH = "testdata1.hf3"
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

def build_code_lengths(freqs: dict[int, int]) -> dict[int, int]:
    '''
    Builds Huffman code lengths from symbol frequencies.
    param freqs: Mapping of byte value -> occurrence count (must be non-empty).
    return: Mapping of byte value -> code length in bits.
    '''
    if len(freqs) == 1:
        return {next(iter(freqs)): 1}  # a lone symbol still needs one bit

    # Heap entries: (frequency, tie_breaker, node); node is a byte value (leaf) or (left, right)
    heap = [(count, i, sym) for i, (sym, count) in enumerate(sorted(freqs.items()))]
    heapq.heapify(heap)
    counter = len(heap)
    while len(heap) > 1:
        f1, _, left = heapq.heappop(heap)
        f2, _, right = heapq.heappop(heap)
        heapq.heappush(heap, (f1 + f2, counter, (left, right)))
        counter += 1

    lengths: dict[int, int] = {}
    stack = [(heap[0][2], 0)]
    while stack:
        node, depth = stack.pop()
        if isinstance(node, tuple):
            stack.append((node[0], depth + 1))
            stack.append((node[1], depth + 1))
        else:
            lengths[node] = depth
    return lengths


def canonical_codes(lengths: dict[int, int]) -> dict[int, tuple[int, int]]:
    '''
    Assigns canonical Huffman codes from code lengths, so a decoder can rebuild
    the exact same codes from the lengths alone.
    param lengths: Mapping of byte value -> code length in bits.
    return: Mapping of byte value -> (code value, code length).
    '''
    codes: dict[int, tuple[int, int]] = {}
    code = 0
    prev_length = 0
    for sym, length in sorted(lengths.items(), key=lambda item: (item[1], item[0])):
        code <<= (length - prev_length)
        codes[sym] = (code, length)
        code += 1
        prev_length = length
    return codes


def huffman_order2_encode(byte_array: bytes) -> bytearray:
    '''
    Context-based Huffman compression with a 2-byte context (3 bytes in view:
    the two previous bytes plus the current one). The context, (prev2 << 8) | prev1,
    selects a code table; the current byte is Huffman-coded within that table.
    The first two bytes use zeros for the missing history.
    Output format (all integers big-endian):
      - 4 bytes: original length in bytes
      - 4 bytes: number of contexts C that occur in the data
      - for each of the C contexts, in ascending order:
          2 bytes: context value
          2 bytes: number of symbols N used in this context
          N entries of 2 bytes: symbol (1 byte) + code length (1 byte)
      - the encoded bit stream, MSB first, last byte zero-padded
    Codes are canonical, so only lengths are stored.
    param byte_array: The data to compress.
    return: The compressed byte array.
    '''
    output = bytearray()
    total_length = len(byte_array)
    output.extend(total_length.to_bytes(4, "big"))

    # Level 1: count how often each byte follows each 2-byte context
    context_freqs: dict[int, Counter] = {}
    ctx = 0
    for b in byte_array:
        freqs = context_freqs.get(ctx)
        if freqs is None:
            freqs = context_freqs[ctx] = Counter()
        freqs[b] += 1
        ctx = ((ctx << 8) | b) & 0xFFFF

    # Debug: print size of context frequency table
    print(f"Number of contexts: {len(context_freqs)} with {sum(len(freqs) for freqs in context_freqs.values())} context/symbol entries")

    # Level 2: build a canonical code table per context and write its lengths
    output.extend(len(context_freqs).to_bytes(4, "big"))
    tables: dict[int, dict[int, tuple[int, int]]] = {}
    for context in sorted(context_freqs):
        codes = canonical_codes(build_code_lengths(context_freqs[context]))
        output.extend(context.to_bytes(2, "big"))
        output.extend(len(codes).to_bytes(2, "big"))
        for sym in sorted(codes):
            output.append(sym)
            output.append(codes[sym][1])
        tables[context] = codes

    # Debug: print size of canonical code tables
    print(f"Number of canonical code tables: {len(tables)}, header size (stored tables) is {len(output) / 1024:.2f} KB")

    # Encode the data using the table selected by the previous two bytes
    bit_buffer = 0
    bit_count = 0
    ctx = 0
    step = max(1, total_length // 100)  # redraw roughly once per percent
    for i, b in enumerate(byte_array):
        # Progress bar
        if i % step == 0:
            percent = i * 100 // total_length
            filled = percent // 2
            print(f"\rEncoding: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
        value, length = tables[ctx][b]
        bit_buffer = (bit_buffer << length) | value
        bit_count += length
        while bit_count >= 8:
            bit_count -= 8
            output.append((bit_buffer >> bit_count) & 0xFF)
        bit_buffer &= (1 << bit_count) - 1  # drop bits already written
        ctx = ((ctx << 8) | b) & 0xFFFF
    if bit_count:
        output.append((bit_buffer << (8 - bit_count)) & 0xFF)  # pad final byte with zeros
    print(f"\rEncoding: [{'#' * 50}] 100%")
    return output

def huffman_order2_decode(compressed: bytes) -> bytearray:
    '''
    Decompresses a byte stream produced by huffman_order2_encode.
    Rebuilds each context's canonical code table from the stored code lengths,
    then decodes the bit stream, using the previous two decoded bytes to pick the table.
    param compressed: The compressed byte array.
    return: The decompressed byte array.
    '''
    total_length = int.from_bytes(compressed[0:4], "big")
    context_count = int.from_bytes(compressed[4:8], "big")
    pos = 8

    # Each table maps a marker-prefixed code, (1 << length) | code, to its symbol,
    # so one dict lookup identifies both the code and its length.
    decode_tables: dict[int, dict[int, int]] = {}
    for _ in range(context_count):
        context = int.from_bytes(compressed[pos:pos + 2], "big")
        count = int.from_bytes(compressed[pos + 2:pos + 4], "big")
        pos += 4
        lengths = {compressed[pos + 2 * k]: compressed[pos + 2 * k + 1] for k in range(count)}
        pos += 2 * count
        decode_tables[context] = {
            (1 << length) | code: sym for sym, (code, length) in canonical_codes(lengths).items()
        }

    output = bytearray()
    if total_length == 0:
        return output

    ctx = 0
    table = decode_tables[ctx]
    current = 1  # marker bit followed by the bits read so far
    step = max(1, total_length // 100)  # redraw roughly once per percent
    next_update = 0
    for byte in compressed[pos:]:
        for shift in range(7, -1, -1):
            current = (current << 1) | ((byte >> shift) & 1)
            sym = table.get(current)
            if sym is None:
                continue
            output.append(sym)
            current = 1
            if len(output) >= next_update:
                next_update = len(output) + step
                percent = len(output) * 100 // total_length
                filled = percent // 2
                print(f"\rDecoding: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
            if len(output) == total_length:
                print(f"\rDecoding: [{'#' * 50}] 100%")
                return output  # remaining bits are just padding
            ctx = ((ctx << 8) | sym) & 0xFFFF
            table = decode_tables[ctx]
    raise ValueError(f"Compressed data ended after {len(output)} of {total_length} bytes")

def main():
    input_array = read_unsigned_byte_array(TEXT_FILE_PATH)
    print(f"Huffman3, read {len(input_array)} bytes from {TEXT_FILE_PATH}")

    # Compress and measure time
    start_time = time.perf_counter()
    hfm_array = huffman_order2_encode(input_array)
    print(f"Time spent: {(time.perf_counter() - start_time) / 60:.2f} minutes")
    print(f"Compression ratio: {len(hfm_array) / len(input_array):.2%} with a size of {len(hfm_array) / 1024:.2f} KB")
    write_unsigned_byte_array(COMPRESSED_FILE_PATH, hfm_array)
    
    # Round-trip check: decode and manually compare to the original
    input_encoded = read_unsigned_byte_array(COMPRESSED_FILE_PATH)
    decoded = huffman_order2_decode(input_encoded)
    with open(TEST_DECODE_PATH, "wb") as f:
        f.write(decoded)
    print(f"Compare {TEXT_FILE_PATH} with {TEST_DECODE_PATH}")
    if (input_array != decoded):
        print("Round-trip check failed: decoded data does not match the original.")
    else:
        print("Round-trip check passed: decoded data matches the original.")

if __name__ == "__main__":
    main()