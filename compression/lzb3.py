'''
LZ77-based compression and decompression module.
It uses byte-size operators for compression, does not use bit-wise oprators and relies on escape characters for matched sequences.
Pattern used for a match is: escape_char (1 byte) + match_index (3 bytes) + match_length (1 byte)
Minimum match length is 6 bytes.
'''
import time
from collections import deque

# Global constants and variables
TEXT_FILE_PATH = "testdata1.txt"
COMPRESSED_FILE_PATH = "testdata1.lz3"
TEST_DECODE_PATH = "testdata1.out"
WINDOW_SIZE = 16777214  # 3-bytes - 1bit (maximum distance that can be encoded with 3 bytes)
ESCAPE_CHAR_INDEX = 16777215
KEY_LENGTH = 6
MAX_CANDIDATES = 256  # max previous positions kept per hash key (speed vs. compression trade-off)
input_array = bytearray()  # input byte array
lzb_array = bytearray()    # compressed output array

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

def find_least_used_byte(data: bytearray) -> tuple[int, int]:
    '''
    Finds the least used byte value (0-255) in the data. Byte values that never
    appear count as zero uses, so an unused value is returned if one exists.
    param data: The byte array to scan.
    return: A tuple (byte_value, count) of the least used byte and how many times it appeared.
    '''
    counts = [0] * 256
    for b in data:
        counts[b] += 1
    least_count = min(counts)
    return counts.index(least_count), least_count

def create_hash_key(byte_array: bytearray, start_index: int, length: int) -> bytes:
    '''
    Creates a hash key for a given slice of the byte array. The slice itself is
    used as the key (Python hashes bytes natively), avoiding MD5 overhead.
    param byte_array: The byte array to create the hash key from.
    param start_index: The starting index of the slice.
    param length: The length of the slice.
    return: The slice as an immutable bytes object.
    '''
    return bytes(byte_array[start_index:start_index + length])

def remove_old_indices(indices: deque[int], current_index: int) -> None:
    '''
    Removes, in place, indices that are too far back in the sliding window.
    Indices are stored in increasing order, so only the oldest (left) end needs checking.
    param indices: The deque of previous indices for a given hash key.
    param current_index: The current input index.
    '''
    while indices and current_index - indices[0] > WINDOW_SIZE:
        indices.popleft()

def find_longest_match(byte_array: bytearray, input_index: int, matching_indices: deque[int]) -> tuple[int, int]:
    '''
    Finds the longest match of the given hash key in the sliding window.
    param byte_array: The byte array to search within.
    param input_index: The current input index in the byte array.
    param matching_indices: The list of previous indices for the current hash key.
    return: A tuple (distance, match_length) of the longest match, where distance is how far
            back from input_index the match starts, or (-1, 0) if not found.
    '''
    longest_match = 0
    longest_match_index = -1
    max_length = min(255, len(byte_array) - input_index)
    # Newest candidates first: they are closest, and ties keep the shorter distance
    for start in reversed(matching_indices):
        match_length = 0
        while match_length < max_length and byte_array[start + match_length] == byte_array[input_index + match_length]:
            match_length += 1
        if match_length > longest_match:
            longest_match = match_length
            longest_match_index = input_index - start
            if match_length == max_length:
                break
    if longest_match == 0:
        return -1, 0
    return longest_match_index, longest_match

def lz_encode(byte_array: bytearray) -> bytearray:
    '''
    Encodes the given byte array using LZ77 compression.
    param byte_array: The byte array to encode.
    return: The compressed byte array.
    '''
    hash_table: dict[bytes, deque[int]] = {}
    output_array = bytearray()
    input_index = 0

    # Find a suitable escape character for the compression scheme and append to start of the output array
    escape_char, escape_char_count = find_least_used_byte(byte_array)
    print(f"Escape character: {escape_char}, Escape character count: {escape_char_count}")
    output_array.append(escape_char)

    # Start encoding loop
    total_length = len(byte_array)
    progress_step = max(1, total_length // 100)  # redraw roughly once per percent
    next_update = 0
    while input_index < total_length:
        # Progress bar (a threshold, not a modulo, because matches can jump over positions)
        if input_index >= next_update:
            next_update = input_index + progress_step
            percent = input_index * 100 // total_length
            filled = percent // 2
            print(f"\rEncoding: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
        
        # Create the hash key for the current input index
        hash_key = create_hash_key(byte_array, input_index, KEY_LENGTH)

        # Try to find a match if the hash key exists in the hash table
        if hash_key in hash_table:
            # Drop indices that are too far back in the sliding window (in place)
            candidates = hash_table[hash_key]
            remove_old_indices(candidates, input_index)
            # Then find the longest match for the current input index
            match_index, match_length = find_longest_match(byte_array, input_index, candidates)
        else:
            match_index = -1

        if match_index == -1:
            # No match found, output the literal byte
            input_byte = byte_array[input_index]
            output_array.append(input_byte)
            # If the input byte is the escape character, append the escape character index as well so that our decoder knows it was an actual escape character in the input.
            if input_byte == escape_char:
                output_array.extend(ESCAPE_CHAR_INDEX.to_bytes(3, "big"))        
        else:
            output_array.append(escape_char)
            output_array.extend(match_index.to_bytes(3, "big"))
            output_array.append(match_length)
            # Debug check
            if match_length < KEY_LENGTH:
                raise ValueError(f"Invalid match length {match_length} at index {input_index}")
        
        # Update our hash table for the next input index
        if match_index == -1:
            i_range = 1
        else:
            i_range = match_length
        for i in range(i_range):
            # The first position's key was already computed above; only hash the skipped positions
            if i > 0:
                hash_key = create_hash_key(byte_array, input_index, KEY_LENGTH)
            if hash_key not in hash_table:
                hash_table[hash_key] = deque([input_index], maxlen=MAX_CANDIDATES)
            else:
                hash_table[hash_key].append(input_index)  # a full deque drops its oldest entry
            input_index += 1

    print(f"\rEncoding: [{'#' * 50}] 100%")
    return output_array

def lz_decode(compressed: bytearray) -> bytearray:
    '''
    Decodes a byte stream produced by lz_encode.
    Stream format:
      - byte 0 is the escape character used when encoding
      - any other byte that is not the escape character is a literal
      - escape_char + ESCAPE_CHAR_INDEX (3 bytes, big-endian) is a literal escape_char
      - escape_char + distance (3 bytes, big-endian) + length (1 byte) is a back-reference
    param compressed: The compressed byte array.
    return: The decompressed byte array.
    '''
    if not compressed:
        return bytearray()
    escape_char = compressed[0]
    input_index = 1
    output = bytearray()
    total_length = len(compressed)
    while input_index < total_length:
        input_byte = compressed[input_index]
        if input_byte != escape_char:
            output.append(input_byte)
            input_index += 1
            continue
        if input_index + 3 >= total_length:
            raise ValueError(f"Truncated escape sequence at offset {input_index}")
        distance = int.from_bytes(compressed[input_index + 1:input_index + 4], "big")
        if distance == ESCAPE_CHAR_INDEX:
            # Literal escape character from the original input (escape + 3-byte marker)
            output.append(escape_char)
            input_index += 4
            continue
        if input_index + 4 >= total_length:
            raise ValueError(f"Truncated back-reference at offset {input_index}")
        length = compressed[input_index + 4]
        if distance == 0 or distance > len(output):
            raise ValueError(f"Invalid distance {distance} at offset {input_index}")
        # Copy byte by byte so overlapping matches (length > distance) work
        start = len(output) - distance
        for k in range(length):
            output.append(output[start + k])
        input_index += 5  # escape + 3-byte distance + 1-byte length
    return output

def main():
    # Read the input file and start the LZ compression
    global input_array, lzb_array
    input_array = read_unsigned_byte_array(TEXT_FILE_PATH)
    print(f"LZB3, read {len(input_array) / (1024 * 1024):.2f} MB from {TEXT_FILE_PATH}")

    # Compress and measure time
    start_time = time.perf_counter()
    lzb_array = lz_encode(input_array)
    print(f"Time spent: {(time.perf_counter() - start_time) / 60:.2f} minutes")
    print(f"Compression ratio: {len(lzb_array) / len(input_array):.2%} with a size of {len(lzb_array) / 1024:.2f} KB")

    # Save the compressed output to a file
    with open(COMPRESSED_FILE_PATH, "wb") as f:
        f.write(lzb_array)
    
    # Round-trip check: decode and manually compare to the original
    encoded_array = read_unsigned_byte_array(COMPRESSED_FILE_PATH)
    decoded = lz_decode(encoded_array)
    with open(TEST_DECODE_PATH, "wb") as f:
        f.write(decoded)
    print(f"Compare {TEXT_FILE_PATH} with {TEST_DECODE_PATH}")
    if (input_array != decoded):
        print("Round-trip check failed: decoded data does not match the original.")
    else:
        print("Round-trip check passed: decoded data matches the original.")

if __name__ == "__main__":
    main()