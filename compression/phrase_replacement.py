import csv

# Define constants and global variables
TEXT_FILE_PATH = "testdata2.txt"
COMPRESSED_FILE_PATH1 = "testdata2.phrase_replaced1"
COMPRESSED_FILE_PATH2 = "testdata2.phrase_replaced2"
lzb_byte = None # Reserve an escape byte for LZB phrase replacement, later on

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

def get_frequent_phrases(input_data: bytearray, match_length: int = 5, return_length: int = 64) -> dict[bytes, int]:
    """
    Perform a first pass analysis of the byte stream to find phrases of a given length.    
    Args:
        input_data: The byte array to analyze
        match_length: Length of phrases to consider
        return_length: Number of top phrases to return
    Returns:
        Dictionary with phrases as keys and their occurrence counts as values
    """
    phrase_counts = {}
    for i in range(len(input_data) - match_length + 1):
        phrase = bytes(input_data[i:i + match_length])
        if phrase in phrase_counts:
            phrase_counts[phrase] += 1
        else:
            phrase_counts[phrase] = 1
    
    # Return only the top 'return_length' phrases by occurrence count
    sorted_phrases = sorted(phrase_counts.items(), key=lambda x: x[1], reverse=True)
    return dict(sorted_phrases[:return_length])

def get_phrase_analysis(input_data: bytearray, min_length: int = 2, max_length: int = 32) -> dict[bytes, int]:
    phrase_counts = {}
    for match_length in range(min_length, max_length + 1):
        phrase_counts |= get_frequent_phrases(input_data, match_length, 192)
        filled = int(50 * (match_length - min_length) / (max_length - min_length))
        percent = int(100 * (match_length - min_length) / (max_length - min_length))
        print(f"\rAnalyzing: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)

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

def find_least_used_bytes(input_data: bytearray, count: int = 1) -> list[int]:
    """
    Find the least frequently occurring byte values in the input data.
    Args:
        input_data: The byte array to analyze
        count: Number of byte values to return
    """
    byte_counts = [0] * 256
    for byte in input_data:
        byte_counts[byte] += 1
    return sorted(range(256), key=lambda i: byte_counts[i])[:count]

def build_header(lzb_byte: int, replacements: dict[int, bytes]) -> bytes:
    header = bytearray([lzb_byte, len(replacements)])
    for byte, phrase in replacements.items():
        header += bytes([byte, len(phrase)]) + phrase
    return bytes(header)

def parse_header(data: bytes) -> tuple[int, dict[int, bytes], int]:
    """Inverse of build_header. Returns (lzb_byte, replacements, offset where the payload starts)."""
    lzb_byte, count = data[0], data[1]
    pos, replacements = 2, {}
    for _ in range(count):
        byte, plen = data[pos], data[pos + 1]
        replacements[byte] = bytes(data[pos + 2:pos + 2 + plen])
        pos += 2 + plen
    return lzb_byte, replacements, pos

def first_pass(input_data: bytearray) -> bytearray:
    """Replace repeated phrases with unused byte values, using the first unused byte as an escape."""
    unused_bytes = find_unused_bytes(input_data)
    if not unused_bytes:
        print("No unused byte values available for phrase replacement, bypassing this phase.")
        return bytearray([0, 0]) + input_data  # Empty header (no replacements) so the format stays parseable
    lzb_byte = unused_bytes[0] # Reserve the first unused byte as the LZB escape byte
    unused_bytes = unused_bytes[1:]

    # Analyze the byte stream for compressible phrases
    print("Analyzing byte stream for compressible phrases of varying lengths(2..32)")
    first_pass_phrases = get_phrase_analysis(input_data, 2, 32)

    # Maps each replacement byte to the phrase it stands for (only used bytes are stored)
    replacements: dict[int, bytes] = {}
    print(f"Unused bytes count: {len(unused_bytes)}")

    # Replace phrases from phrase_counts with unused bytes in the input data
    for length, count, potential, phrase in first_pass_phrases:
        if len(replacements) == len(unused_bytes):
            break  # No unused bytes left
        occurrences = input_data.count(phrase)
        if occurrences > (count - 5):  # Only replace if occurrences are greater than the length of the phrase minus 5
            unused_byte = unused_bytes[len(replacements)]
            #print(f"Replacing phrase {phrase} (length {length}) with unused byte {unused_byte} (occurrences: {occurrences})")
            input_data = input_data.replace(phrase, bytes([unused_byte]))
            replacements[unused_byte] = phrase
    #print(f"Replaced phrases with unused bytes. New length of input data: {len(input_data)}")
    #print(f"Unused byte values remaining after replacement: {len(unused_bytes) - len(replacements)}")
    # Prepend the header so the replacement table can be rebuilt from the byte stream
    return bytearray(build_header(lzb_byte, replacements)) + input_data


def next_pass(input_data: bytearray) -> bytearray:
    '''Run another phrase replacement pass on the encoded data.'''
    # Find the overhead of using the lzb_byte as the escapte character
    lzb_byte = 0
    overhead_bytes = input_data.count(bytes([lzb_byte])) * 2
    print(f"Overhead of using lzb_byte {lzb_byte} as the escape character: {overhead_bytes} bytes")
    
    # Analyze the byte stream for compressible phrases
    print("Analyzing byte stream for compressible phrases of varying lengths(3..32)")
    next_pass_phrases = get_phrase_analysis(input_data, 3, 32)
    print(f"\nTop 10 of {len(next_pass_phrases)} phrases:")
    for length, count, potential, phrase in next_pass_phrases[:10]:
        print(f"Phrase {phrase.hex(' ')} (length {length}): {count} occurrences, compression potential {potential}")

    # Sum the count and compression potential of all phrases with a potential greater than 10
    total_count = 0
    total_potential = 0
    for length, count, potential, phrase in next_pass_phrases:
        if potential > 10:
            total_count += count
            total_potential += potential
    print(f"Phrases with potential > 10: total count {total_count}, total potential {total_potential / 1024:.2f} KB")

    # Start encoding
    # One dict per byte value: key 0 holds the byte value (0..255), key 1 holds the replaced phrase (empty for now)
    replacement_table = [{0: i, 1: ""} for i in range(256)]
    i = 0
    for length, count, potential, phrase in next_pass_phrases:
        if (i >= 256):
            break  # No byte values left
        occurrences = input_data.count(phrase)
        if occurrences > (count - 5):  # Only replace if occurrences are greater than the length of the phrase minus 5
            print(f"Replacing phrase {phrase} (length {length}) with escaped byte {i} (occurrences: {occurrences})")
            input_data = input_data.replace(phrase, bytes([lzb_byte, i]))
            replacement_table[i][1] = phrase
            i += 1
    print(f"Replaced phrases with unused bytes. New length of input data: {len(input_data)}")
    print(f"Unused byte values remaining after replacement: {256 - i}")
    # Prepend the header so the replacement table can be rebuilt from the byte stream
    return bytearray(build_header(lzb_byte, {entry[0]: entry[1] for entry in replacement_table if entry[1]})) + input_data


def decode_file_and_compare(input_file_path: str, encoded_file_path: str) -> None:
    '''Decode the encoded file and verify it matches the original input.'''
    original_data = read_unsigned_byte_array(input_file_path)
    encoded_data = read_unsigned_byte_array(encoded_file_path)
    lzb_byte, replacements, payload_start = parse_header(encoded_data)
    decoded_data = bytearray(encoded_data[payload_start:])
    for unused_byte, phrase in replacements.items():
        decoded_data = decoded_data.replace(bytes([unused_byte]), phrase)
    if decoded_data != original_data:
        raise ValueError("Decoded data does not match the original input.")
    print(f"Decoded {len(decoded_data)} bytes; matches the original input.")

def main():
    do_first_pass = True
    do_second_pass = False

    if do_first_pass:
        # Read the input text file
        input_data = read_unsigned_byte_array(TEXT_FILE_PATH)
        print(f"Read {len(input_data)} bytes from {TEXT_FILE_PATH}")

        # Run the first pass, and save the results
        first_pass_data = first_pass(input_data)
        print(f"Compression ratio: {len(first_pass_data) / len(input_data):.2f}")
        write_unsigned_byte_array(COMPRESSED_FILE_PATH1, first_pass_data)

        # Decode and test the first pass
        decode_file_and_compare(TEXT_FILE_PATH, COMPRESSED_FILE_PATH1)

    if do_second_pass:
        input_data = read_unsigned_byte_array(COMPRESSED_FILE_PATH1)
        original_size = len(input_data)
        print(f"Read {len(input_data)} bytes from {COMPRESSED_FILE_PATH1}")
        input_data = next_pass(input_data)

        # Compare the new size against the original size
        new_size = len(input_data)
        saved = original_size - new_size
        print(f"Original size: {original_size} bytes, new size: {new_size} bytes")
        print(f"Saved {saved} bytes; compression rate: {100 * saved / original_size:.2f}% reduction (ratio {original_size / new_size:.3f}:1)")

    #with open(COMPRESSED_FILE_PATH2, "wb") as file:
    #    file.write(input_data)

    # Decode and test the second pass
    #decode_file_and_compare(COMPRESSED_FILE_PATH1, COMPRESSED_FILE_PATH2)
'''
    # Analyze only the payload, not the header, from here on
    _, _, payload_start = parse_header(input_data)
    input_data = input_data[payload_start:]

    # Find unused byte values in the input data, but exit out if there are no unused bytes
    unused_bytes = find_unused_bytes(input_data)
    if not unused_bytes:
        print("No unused byte values found in the input data. Exiting.")
        exit(0)
    else:
        print(f"Found {len(unused_bytes)} unused byte values in the input data.")
        print({unused_byte: f'{unused_byte:02x}' for unused_byte in unused_bytes})

    second_pass_phrases = get_phrase_analysis(input_data, 3, 32)
    print(f"Found {len(second_pass_phrases)} phrases in the second pass.")
    for length, count, potential, phrase in second_pass_phrases[:100]:  # Only show the top 100
        print(f"Phrase {phrase.hex(' ')} (length {length}): {count} occurrences, compression potential {potential}")
'''
if __name__ == "__main__":
    main()