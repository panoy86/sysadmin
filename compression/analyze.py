import csv

# Define constants and global variables
TEXT_FILE_PATH = "testdata2.txt"
COMPRESSED_FILE_PATH = "testdata2.phrase_replaced"
TEMP_PHRASE_COUNTS_CSV = "phrase_counts.csv"

def read_unsigned_byte_array(path: str) -> bytearray:
    '''Reads the contents of a file as an unsigned byte array and returns it.'''
    try:
        with open(path, "rb") as file:
            return bytearray(file.read())
    except FileNotFoundError:
        print(f"Error: The file '{path}' was not found.")
        exit(1)
    except PermissionError:
        print(f"Error: Permission denied when trying to read the file '{path}'.")
        exit(1)
    except Exception as e:
        print(f"Error: An unexpected error occurred while reading the file '{path}': {e}")
        exit(1)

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

def first_pass_analysis(input_data: bytearray, min_length: int = 5, max_length: int = 50) -> dict[bytes, int]:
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

def main():
    # Read the input text file
    input_data = read_unsigned_byte_array(TEXT_FILE_PATH)
    print(f"Read {len(input_data)} bytes from {TEXT_FILE_PATH}")

    # Find unused byte values in the input data, but exit out if there are no unused bytes
    unused_bytes = find_unused_bytes(input_data)
    if not unused_bytes:
        print("No unused byte values found in the input data. Exiting.")
        exit(0)

    # Add a new 2nd column with a value of zero to denote that an unused byte is being used for replacement
    unused_bytes = [[byte, 0] for byte in unused_bytes]
    unused_bytes[0][1] = 1  # Mark the first unused byte as already used, we will use this later as an escape character
    # Add a new 3rd column to store the phrase that is being replaced by the unused byte
    unused_bytes = [[byte, used_flag, ''] for byte, used_flag in unused_bytes]
    print(f"Unused bytes count: {len(unused_bytes)}")

    # Analyze the byte stream for compressible phrases of varying lengths and save the phrase counts to a CSV file
    csv_path = TEMP_PHRASE_COUNTS_CSV
    if 0:
        # Analyze the byte stream for compressible phrases
        print("Analyzing byte stream for compressible phrases of varying lengths(2..32)")
        first_pass_phrases = first_pass_analysis(input_data, 2, 32)
        
        # Save the phrase counts to a CSV file
        csv_path = TEMP_PHRASE_COUNTS_CSV
        with open(csv_path, "w", newline="", encoding="utf-8") as csv_file:
            writer = csv.writer(csv_file)
            writer.writerow(["Length", "Occurrences", "Compression Potential", "Phrase"])  # Header row
            for length, count, potential, phrase in first_pass_phrases:
                # Convert bytes to hex representation for CSV storage
                phrase_hex = ' '.join(f'{b:02x}' for b in phrase)
                writer.writerow([length, count, potential, phrase_hex])
        print(f"Saved phrase counts to '{csv_path}' with a count of {len(first_pass_phrases)} phrases")

    # Read back the saved phrase counts from the CSV file    
    try:
        with open(csv_path, "r", newline="", encoding="utf-8") as csv_file:
            reader = csv.reader(csv_file)
            next(reader)  # Skip header row
            phrase_counts = []
            for row in reader:
                length, count, potential, phrase_hex = row
                phrase_bytes = bytes.fromhex(phrase_hex)
                phrase_counts.append((int(length), int(count), int(potential), phrase_bytes))
        print(f"Read {len(phrase_counts)} phrases from '{csv_path}'")
    except FileNotFoundError:
        print(f"Error: The file '{csv_path}' was not found.")
        exit(1)
    except Exception as e:
        print(f"Error: An unexpected error occurred while reading the file '{csv_path}': {e}")
        exit(1)

    # Replace phrases from phrase_counts with unused bytes in the input data
    for length, count, potential, phrase in phrase_counts:
        occurrences = input_data.count(phrase)
        if occurrences > (count - 5):  # Only replace if occurrences are greater than the length of the phrase minus 5
            for i, (unused_byte, used_flag, replaced_phrase) in enumerate(unused_bytes):
                if used_flag == 0:  # Only use unused bytes that haven't been marked as used
                    print(f"Replacing phrase {phrase} (length {length}) with unused byte {unused_byte} (occurrences: {occurrences})")
                    input_data = input_data.replace(phrase, bytes([unused_byte]))
                    unused_bytes[i][1] = 1
                    unused_bytes[i][2] = ' '.join(f'{b:02x}' for b in phrase)
                    break
    print(f"Replaced phrases with unused bytes. New length of input data: {len(input_data)}")
    print(f"Unused byte values after replacement: {unused_bytes}")
    # Save the phrase_count to the same CSV file for troubleshooting and verification
    with open(csv_path, "w", newline="", encoding="utf-8") as csv_file:
        writer = csv.writer(csv_file)
        writer.writerow(["Unused Byte", "Used Flag", "Replaced Phrase"])  # Header row
        for unused_byte, used_flag, replaced_phrase in unused_bytes:
            # Replaced phrases are already stored as space-separated hexadecimal strings
            writer.writerow([unused_byte, used_flag, replaced_phrase if replaced_phrase else None])

    # Save the modified input data to a new file, but add the unused_bytes list to start of the file for later use in decompression
    with open(COMPRESSED_FILE_PATH, "wb") as file:
        # Write the unused_bytes list to the start of the file
        for unused_byte, used_flag, replaced_phrase in unused_bytes:
            file.write(bytes([unused_byte, used_flag]))
            if replaced_phrase:
                phrase_bytes = bytes.fromhex(replaced_phrase)
                file.write(len(phrase_bytes).to_bytes(1, 'big'))  # Write length of phrase
                file.write(phrase_bytes)  # Write the actual phrase
            else:
                file.write(bytes([0]))  # No phrase, write length as 0
        # Write the modified input data after the unused_bytes list
        file.write(input_data)

    # Find unused byte values in the input data, but exit out if there are no unused bytes
    unused_bytes = find_unused_bytes(input_data)
    if not unused_bytes:
        print("No unused byte values found in the input data. Exiting.")
        exit(0)

if __name__ == "__main__":
    main()