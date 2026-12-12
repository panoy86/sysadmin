import heapq, time
from collections import Counter

# Global constants and variables
TEXT_FILE_PATH = "testdata2.txt"
COMPRESSED_FILE_PATH = "testdata2.hf2"
TEST_DECODE_PATH = "testdata2.out"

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


def huffman_2level_encode(byte_array: bytes) -> bytearray:
    '''
    Two-level Huffman compression (context-based). Level 1 selects a code table
    from the previous byte (the context); level 2 is the Huffman code of the
    current byte within that table. Each byte is therefore coded by its
    probability given the byte before it, which beats a single global table
    whenever neighbouring bytes are correlated (text, BWT output, etc.).
    The first byte uses context 0.
    Output format (all integers big-endian):
      - 4 bytes: original length in bytes
      - for each of the 256 contexts, in order:
          2 bytes: number of symbols N used in this context (0 = context unused)
          N entries of 2 bytes: symbol (1 byte) + code length (1 byte)
      - the encoded bit stream, MSB first, last byte zero-padded
    Codes are canonical, so only lengths are stored.
    param byte_array: The data to compress.
    return: The compressed byte array.
    '''
    output = bytearray()
    total_length = len(byte_array)
    output.extend(total_length.to_bytes(4, "big"))

    # Level 1: count how often each byte follows each context byte
    context_freqs: list[Counter] = [Counter() for _ in range(256)]
    prev = 0
    for b in byte_array:
        context_freqs[prev][b] += 1
        prev = b

    # Level 2: build a canonical code table per context and write its lengths
    tables: list[dict[int, tuple[int, int]]] = []
    for freqs in context_freqs:
        if not freqs:
            output.extend((0).to_bytes(2, "big"))
            tables.append({})
            continue
        lengths = build_code_lengths(freqs)
        codes = canonical_codes(lengths)
        output.extend(len(codes).to_bytes(2, "big"))
        for sym in sorted(codes):
            output.append(sym)
            output.append(codes[sym][1])
        tables.append(codes)

    # Encode the data using the table selected by the previous byte
    bit_buffer = 0
    bit_count = 0
    prev = 0
    step = max(1, total_length // 100)  # redraw roughly once per percent
    for i, b in enumerate(byte_array):
        # Progress bar
        if i % step == 0:
            percent = i * 100 // total_length
            filled = percent // 2
            print(f"\rEncoding: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
        value, length = tables[prev][b]
        bit_buffer = (bit_buffer << length) | value
        bit_count += length
        while bit_count >= 8:
            bit_count -= 8
            output.append((bit_buffer >> bit_count) & 0xFF)
        bit_buffer &= (1 << bit_count) - 1  # drop bits already written
        prev = b
    if bit_count:
        output.append((bit_buffer << (8 - bit_count)) & 0xFF)  # pad final byte with zeros
    print(f"\rEncoding: [{'#' * 50}] 100%")
    return output

def huffman_2level_decode(compressed: bytes) -> bytearray:
    '''
    Decompresses a byte stream produced by huffman_2level_encode.
    Rebuilds each context's canonical code table from the stored code lengths,
    then decodes the bit stream, using the previously decoded byte to pick the table.
    param compressed: The compressed byte array.
    return: The decompressed byte array.
    '''
    total_length = int.from_bytes(compressed[0:4], "big")
    pos = 4

    # Read the per-context code lengths and build lookup tables.
    # Each table maps a marker-prefixed code, (1 << length) | code, to its symbol,
    # so one dict lookup identifies both the code and its length.
    decode_tables: list[dict[int, int]] = []
    for _ in range(256):
        count = int.from_bytes(compressed[pos:pos + 2], "big")
        pos += 2
        lengths = {compressed[pos + 2 * k]: compressed[pos + 2 * k + 1] for k in range(count)}
        pos += 2 * count
        decode_tables.append(
            {(1 << length) | code: sym for sym, (code, length) in canonical_codes(lengths).items()}
        )

    output = bytearray()
    if total_length == 0:
        return output

    prev = 0
    table = decode_tables[prev]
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
            prev = sym
            table = decode_tables[prev]
            current = 1
            if len(output) >= next_update:
                next_update = len(output) + step
                percent = len(output) * 100 // total_length
                filled = percent // 2
                print(f"\rDecoding: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
            if len(output) == total_length:
                print(f"\rDecoding: [{'#' * 50}] 100%")
                return output  # remaining bits are just padding
    raise ValueError(f"Compressed data ended after {len(output)} of {total_length} bytes")

def main():
    input_array = read_unsigned_byte_array(TEXT_FILE_PATH)
    print(f"Read {len(input_array)} bytes from {TEXT_FILE_PATH}")
    start_time = time.perf_counter()
    hfm_array = huffman_2level_encode(input_array)
    print(f"Time spent: {(time.perf_counter() - start_time) / 60:.2f} minutes")
    print(f"Compressed to {len(hfm_array)} bytes.")
    print(f"Compression ratio: {len(hfm_array) / len(input_array):.2f}")
    write_unsigned_byte_array(COMPRESSED_FILE_PATH, hfm_array)
    
    # Round-trip check: decode and manually compare to the original
    encoded_array = read_unsigned_byte_array(COMPRESSED_FILE_PATH)
    decoded = huffman_2level_decode(encoded_array)
    with open(TEST_DECODE_PATH, "wb") as f:
        f.write(decoded)
        f.write(decoded)
    print(f"Compare {TEXT_FILE_PATH} with {TEST_DECODE_PATH}")
    if (input_array != decoded):
        print("Round-trip check failed: decoded data does not match the original.")
    else:
        print("Round-trip check passed: decoded data matches the original.")
if __name__ == "__main__":
    main()