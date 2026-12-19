import csv
import time
import numpy as np

# Define constants and global variables
INPUT_FILE = "testdata2.txt"
ENCODED_FILE = "testdata2.rep"
DECODED_FILE = "testdata2.out"
MIN_MATCH_LENGTH = 2
MAX_MATCH_LENGTH = 16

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

def get_frequent_phrases(input_data: bytearray, match_length: int = 5, return_count: int = 64) -> dict[bytes, int]:
    """
    Perform a first pass analysis of the byte stream to find phrases of a given length.
    Vectorized with numpy: every window is reduced to a 64-bit key (exact for lengths <= 8,
    a polynomial hash modulo 2**64 for longer ones), then counted with np.unique.
    Ties are ordered by first occurrence, matching the pure Python version.
    Args:
        input_data: The byte array to analyze
        match_length: Length of phrases to consider
        return_count: Number of top phrases to return
    Returns:
        Dictionary with phrases as keys and their occurrence counts as values
    """
    window_count = len(input_data) - match_length + 1
    if window_count <= 0:
        return {}
    data = np.frombuffer(input_data, dtype=np.uint8)

    multiplier = np.uint64(256 if match_length <= 8 else 0x100000001B3)  # exact packing / FNV prime
    keys = np.zeros(window_count, dtype=np.uint64)
    with np.errstate(over="ignore"):  # uint64 wraparound is intended
        for j in range(match_length):
            keys *= multiplier
            keys += data[j:j + window_count]

    _, first_index, counts = np.unique(keys, return_index=True, return_counts=True)
    # Highest count first; ties broken by earliest position
    order = np.lexsort((first_index, -counts.astype(np.int64)))[:return_count]
    return {bytes(data[first_index[k]:first_index[k] + match_length]): int(counts[k]) for k in order}

def get_frequent_phrases_python(input_data: bytearray, match_length: int = 5, return_count: int = 64) -> dict[bytes, int]:
    """Pure Python reference implementation of get_frequent_phrases (slow)."""
    phrase_counts = {}
    for i in range(len(input_data) - match_length + 1):
        phrase = bytes(input_data[i:i + match_length])
        if phrase in phrase_counts:
            phrase_counts[phrase] += 1
        else:
            phrase_counts[phrase] = 1
    
    # Return only the top 'return_count' phrases by occurrence count
    sorted_phrases = sorted(phrase_counts.items(), key=lambda x: x[1], reverse=True)
    return dict(sorted_phrases[:return_count])

def get_phrase_analysis(input_data: bytearray, min_length: int = 2, max_length: int = 32) -> dict[bytes, int]:
    phrase_counts = {}
    for match_length in range(min_length, max_length + 1):
        phrase_counts |= get_frequent_phrases(input_data, match_length, 256)
        filled = int(50 * (match_length - min_length) / (max_length - min_length))
        percent = int(100 * (match_length - min_length) / (max_length - min_length))
        print(f"\rAnalyzing: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
    print(f"\rAnalyzing: [{'#' * 50}] 100%")

    # Calculate compression potential (length * occurrences) for each phrase
    compression_data = []
    for phrase, count in phrase_counts.items():
        length = len(phrase)
        potential = length * count
        compression_data.append((length, count, potential, phrase))
    
    # Sort by compression potential (descending)
    compression_data.sort(key=lambda x: x[2], reverse=True)
    return compression_data

def find_unused_bytes(input_data: bytearray) -> list[int]:
    """
    Find unused byte values in the input data.
    Args:
        input_data: The byte array to analyze
    """
    byte_counts = [0] * 256  # Initialize counts for all possible byte values
    for byte in input_data:
        byte_counts[byte] += 1
    return [i for i in range(256) if byte_counts[i] == 0]

def build_header(replacements: dict[int, bytes]) -> bytes:
    header = bytearray([len(replacements)])
    for byte, phrase in replacements.items():
        header += bytes([byte, len(phrase)]) + phrase
    return bytes(header)

def parse_header(data: bytes) -> tuple[dict[int, bytes], int]:
    """Inverse of build_header. Returns (replacements, offset where the payload starts)."""
    count = data[0]
    pos, replacements = 1, {}
    for _ in range(count):
        byte, plen = data[pos], data[pos + 1]
        replacements[byte] = bytes(data[pos + 2:pos + 2 + plen])
        pos += 2 + plen
    return replacements, pos

def phrase_encode(input_data: bytearray) -> bytearray:
    """Replace repeated phrases with unused byte values."""
    unused_bytes = find_unused_bytes(input_data)
    if not unused_bytes:
        print("No unused byte values available for phrase replacement, bypassing this phase.")
        return bytearray([0]) + input_data  # Empty header (no replacements) so the format stays parseable
    print(f"Unused bytes count: {len(unused_bytes)}")

    # Analyze the byte stream for compressible phrases
    print(f"Analyzing byte stream for compressible phrases of varying lengths({MIN_MATCH_LENGTH}..{MAX_MATCH_LENGTH})")
    first_pass_phrases = get_phrase_analysis(input_data, MIN_MATCH_LENGTH, MAX_MATCH_LENGTH)

    # Replace phrases from phrase_counts with unused bytes in the input data
    replacements: dict[int, bytes] = {}
    total_phrases = len(first_pass_phrases)
    for index, (length, count, potential, phrase) in enumerate(first_pass_phrases):
        # Show progress for phrase replacement
        filled = 50 * index // total_phrases
        percent = 100 * index // total_phrases
        print(f"\rReplacing: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)

        # Once all unused bytes are assigned, stop replacing phrases
        if len(replacements) == len(unused_bytes):
            break  # No unused bytes left

        # Replace the phrase with an unused byte if it meets the criteria
        occurrences = input_data.count(phrase)
        if occurrences > (count - 5):  # Only replace if occurrences are greater than the length of the phrase minus 5
            unused_byte = unused_bytes[len(replacements)]
            #print(f"Replacing phrase {phrase} (length {length}) with unused byte {unused_byte} (occurrences: {occurrences})")
            input_data = input_data.replace(phrase, bytes([unused_byte]))
            replacements[unused_byte] = phrase
    print(f"\rReplacing: [{'#' * 50}] 100%")
    print(f"Unused byte values remaining after replacement: {len(unused_bytes) - len(replacements)}")
    # Prepend the header so the replacement table can be rebuilt from the byte stream
    return bytearray(build_header(replacements)) + input_data

def decode_file_and_compare(input_file_path: str, encoded_file_path: str) -> None:
    '''Decode the encoded file and verify it matches the original input.'''
    original_data = read_unsigned_byte_array(input_file_path)
    encoded_data = read_unsigned_byte_array(encoded_file_path)
    replacements, payload_start = parse_header(encoded_data)
    decoded_data = bytearray(encoded_data[payload_start:])
    for unused_byte, phrase in replacements.items():
        decoded_data = decoded_data.replace(bytes([unused_byte]), phrase)
    if decoded_data != original_data:
        raise ValueError("Decoded data does not match the original input.")
    print(f"Decoded {len(decoded_data)} bytes; matches the original input.")

def main():
    # Read the input text file
    input_data = read_unsigned_byte_array(INPUT_FILE)
    print(f"Phrase replacement, read {len(input_data)} bytes from {INPUT_FILE}")

    # Run the first pass, and save the results
    start_time = time.perf_counter()
    first_pass_data = phrase_encode(input_data)
    print(f"Time spent: {(time.perf_counter() - start_time) / 60:.2f} minutes")
    print(f"Compression ratio: {len(first_pass_data) / len(input_data):.2%}")
    write_unsigned_byte_array(ENCODED_FILE, first_pass_data)

    # Decode and test the first pass
    decode_file_and_compare(INPUT_FILE, ENCODED_FILE)

if __name__ == "__main__":
    main()