import csv
import heapq
import time
from array import array
from collections import Counter
from operator import itemgetter

# Define constants and global variables
TEXT_FILE_PATH = "testdata1.txt"
COMPRESSED_FILE_PATH = "testdata1.rep"
TEST_DECODE_PATH = "testdata1.out"
MIN_MATCH_LENGTH = 2
MAX_MATCH_LENGTH = 32
PHRASES_PER_LENGTH = 256   # top phrases kept for each phrase length
PHRASE_POOL_SIZE = 4096    # phrases of one length extended to the next (bigger = closer to exact, slower)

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

def _top(counts: dict, n: int) -> list:
    '''The n (phrase, count) pairs with the highest counts, without sorting everything.'''
    return heapq.nlargest(n, counts.items(), key=itemgetter(1))

def get_phrase_analysis(input_data: bytearray, min_length: int = 2, max_length: int = 32,
                        return_count: int = PHRASES_PER_LENGTH, pool_size: int = PHRASE_POOL_SIZE):
    """
    Finds the most frequent phrases of every length from min_length to max_length and
    returns them as (length, count, potential, phrase) tuples sorted by potential
    (length * count), best first.

    Instead of counting every window at every length, it grows phrases one byte at a time
    (Apriori): a phrase can only be frequent if its prefix (one byte shorter) is frequent.
    Every window of min_length is counted once; then only the pool_size most frequent
    phrases of each length are extended, using the positions where they occur, so each
    longer length only touches the positions of the surviving prefixes. Counts of the phrases
    that are examined are exact (overlapping occurrences included); the only approximation
    is that a phrase whose prefix fell outside the pool is never considered.
    """
    data = bytes(input_data)
    n = len(data)
    span = max(1, max_length - min_length)
    phrase_counts: dict[bytes, int] = {}

    def show_progress(length: int) -> None:
        percent = int(100 * (length - min_length) / span)
        filled = percent // 2
        print(f"\rAnalyzing: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)

    # Shortest length: count every window, all in C (map/slice/Counter)
    counts = Counter(map(data.__getitem__, map(slice, range(n - min_length + 1), range(min_length, n + 1))))
    phrase_counts.update(_top(counts, return_count))
    typecode = "I" if n < (1 << 32) else "Q"
    positions: dict[bytes, array] = {}   # surviving phrase -> ascending start positions
    for phrase, _ in _top(counts, pool_size):
        found = array(typecode)
        pos = data.find(phrase)
        while pos != -1:
            found.append(pos)
            pos = data.find(phrase, pos + 1)
        positions[phrase] = found
    del counts
    show_progress(min_length)

    # Longer lengths: extend the surviving prefixes by one byte
    for length in range(min_length + 1, max_length + 1):
        last_start = n - length
        groups: dict[bytes, array] = {}
        for starts in positions.values():
            for p in starts:
                if p > last_start:
                    break                # starts are ascending, so the rest run off the end too
                phrase = data[p:p + length]
                group = groups.get(phrase)
                if group is None:
                    group = groups[phrase] = array(typecode)
                group.append(p)
        if not groups:
            break                        # nothing survives, so no longer phrase can occur twice
        counts = {phrase: len(group) for phrase, group in groups.items()}
        phrase_counts.update(_top(counts, return_count))
        positions = {phrase: groups[phrase] for phrase, _ in _top(counts, pool_size)}
        show_progress(length)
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
    input_data = bytes(input_data)       # immutable bytes: no extra copies when replacing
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
        # One scan does both jobs: every replacement shortens the data by (length - 1) bytes,
        # so the number of occurrences follows from how much the data shrank.
        unused_byte = unused_bytes[len(replacements)]
        replaced = input_data.replace(phrase, bytes([unused_byte]))
        occurrences = (len(input_data) - len(replaced)) // (length - 1)
        if occurrences > (count - 5):  # Only replace if occurrences are greater than the length of the phrase minus 5
            #print(f"Replacing phrase {phrase} (length {length}) with unused byte {unused_byte} (occurrences: {occurrences})")
            input_data = replaced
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
    input_data = read_unsigned_byte_array(TEXT_FILE_PATH)
    print(f"Phrase replacement, read {len(input_data)} bytes from {TEXT_FILE_PATH}")

    # Run the first pass, and save the results
    start_time = time.perf_counter()
    first_pass_data = phrase_encode(input_data)
    print(f"Time spent: {(time.perf_counter() - start_time) / 60:.2f} minutes")
    print(f"Compression ratio: {len(first_pass_data) / len(input_data):.2%}")
    write_unsigned_byte_array(COMPRESSED_FILE_PATH, first_pass_data)

    # Decode and test the first pass
    #decode_file_and_compare(TEXT_FILE_PATH, COMPRESSED_FILE_PATH)

if __name__ == "__main__":
    main()