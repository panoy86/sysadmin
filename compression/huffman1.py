# Static Huffman coding implementation with order-0 context (no prediction based on previous symbols)

import heapq
from collections import Counter
import time

# Global constants and variables
INPUT_FILE = "testdata1.an2"
ENCODED_FILE = "testdata1.hf1"
DECODED_FILE = "testdata1.out"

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


def build_huffman_codes(freqs: dict[int, int]) -> dict[int, str]:
    '''
    Builds a Huffman code table from symbol frequencies.
    param freqs: Mapping of byte value -> occurrence count (must be non-empty).
    return: Mapping of byte value -> code as a string of '0'/'1' characters.
    '''
    if len(freqs) == 1:
        # A lone symbol still needs one bit so the stream has a length
        return {next(iter(freqs)): "0"}

    # Heap entries: (frequency, tie_breaker, node); node is a byte value (leaf) or (left, right).
    # The unique tie_breaker keeps ordering deterministic and avoids comparing nodes.
    heap = [(count, i, sym) for i, (sym, count) in enumerate(sorted(freqs.items()))]
    heapq.heapify(heap)
    counter = len(heap)
    while len(heap) > 1:
        f1, _, left = heapq.heappop(heap)
        f2, _, right = heapq.heappop(heap)
        heapq.heappush(heap, (f1 + f2, counter, (left, right)))
        counter += 1

    codes: dict[int, str] = {}
    stack = [(heap[0][2], "")]
    while stack:
        node, prefix = stack.pop()
        if isinstance(node, tuple):
            stack.append((node[0], prefix + "0"))
            stack.append((node[1], prefix + "1"))
        else:
            codes[node] = prefix
    return codes


def huffman_encode(byte_array: bytes) -> bytearray:
    '''
    Compresses a byte stream using Huffman coding.
    Output format (all integers big-endian):
      - 4 bytes: original length in bytes
      - 2 bytes: number of distinct symbols N
      - N entries of 5 bytes each: symbol (1 byte) + frequency (4 bytes)
      - the encoded bit stream, MSB first, last byte zero-padded
    The decoder rebuilds the same tree from the frequency table, so the code
    table itself is not stored.
    param byte_array: The data to compress.
    return: The compressed byte array.
    '''
    output = bytearray()
    output.extend(len(byte_array).to_bytes(4, "big"))
    if not byte_array:
        output.extend((0).to_bytes(2, "big"))
        return output

    freqs = Counter(byte_array)
    output.extend(len(freqs).to_bytes(2, "big"))
    for symbol, count in sorted(freqs.items()):
        output.append(symbol)
        output.extend(count.to_bytes(4, "big"))

    codes = build_huffman_codes(freqs)
    # Pre-convert each code to (value, bit_length) so the hot loop does integer math only
    int_codes = {sym: (int(code, 2), len(code)) for sym, code in codes.items()}

    bit_buffer = 0
    bit_count = 0
    total_length = len(byte_array)
    step = max(1, total_length // 100)  # redraw roughly once per percent
    for i, b in enumerate(byte_array):
        # Progress bar
        if i % step == 0:
            percent = i * 100 // total_length
            filled = percent // 2
            print(f"\rEncoding: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
        value, length = int_codes[b]
        bit_buffer = (bit_buffer << length) | value
        bit_count += length
        while bit_count >= 8:
            bit_count -= 8
            output.append((bit_buffer >> bit_count) & 0xFF)
        bit_buffer &= (1 << bit_count) - 1  # drop bits already written
    if bit_count:
        output.append((bit_buffer << (8 - bit_count)) & 0xFF)  # pad final byte with zeros
    print(f"\rEncoding: [{'#' * 50}] 100%")
    return output

def main():
    global input_array, hfm_array
    input_array = read_unsigned_byte_array(INPUT_FILE)
    print(f"Read {len(input_array)} bytes from the input file {INPUT_FILE}.")
    start_time = time.perf_counter()
    hfm_array = huffman_encode(input_array)
    print(f"Time spent: {(time.perf_counter() - start_time) / 60:.2f} minutes")
    print(f"Compression ratio: {len(hfm_array) / len(input_array):.2f} size of {len(hfm_array)} bytes")
    with open(ENCODED_FILE, "wb") as f:
        f.write(hfm_array)
    
    # Round-trip check: decode and manually compare to the original
    #input_array = read_unsigned_byte_array(ENCODED_FILE)
    #decoded = huffman_decode(input_array)
    #with open(DECODED_FILE, "wb") as f:
    #    f.write(decoded)
    #print(f"Compare {INPUT_FILE} with {DECODED_FILE}")

if __name__ == "__main__":
    main()