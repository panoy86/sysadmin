import hashlib

# Global constants and variables
TEXT_FILE_PATH = "testdata2.txt"
OUTPUT_FILE_PATH = "testdata2.lz1"
TEST_DECODE_PATH = "testdata2.out"
WINDOW_SIZE = 65534
SENTINEL_INDEX = 65535
KEY_LENGTH = 5
sentinel_value = None
input_array = bytearray()  # input byte array
lzb_array = bytearray()    # compressed output array

def read_unsigned_byte_array(path: str) -> bytearray:
    '''Reads the contents of a file as an unsigned byte array and returns it.'''
    with open(path, "rb") as file:
        return bytearray(file.read())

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

def create_hash_key(byte_array: bytearray, start_index: int, length: int) -> str:
    '''
    Creates a hash key for a given slice of the byte array using MD5 and returns it.
    param byte_array: The byte array to create the hash key from.
    param start_index: The starting index of the slice.
    param length: The length of the slice.
    return: The MD5 hash key as a hexadecimal string.
    '''
    value = hashlib.md5(byte_array[start_index:start_index + length]).hexdigest()
    return value

def find_longest_match(byte_array: bytearray, input_index: int, sliding_window: list[str], hash_key: str) -> tuple[int, int]:
    '''
    Finds the longest match of the given hash key in the sliding window.
    param byte_array: The byte array to search within.
    param input_index: The current input index in the byte array.
    param sliding_window: The sliding window containing previous hash keys.
    param hash_key: The hash key to search for.
    return: A tuple (distance, match_length) of the longest match, where distance is how far
            back from input_index the match starts, or (-1, 0) if not found.
    '''
    longest_match = 0
    longest_match_index = -1
    current_slot = input_index % WINDOW_SIZE
    lap_start = (input_index // WINDOW_SIZE) * WINDOW_SIZE
    max_length = min(255, len(byte_array) - input_index)  # longest match possible from here
    window_index = sliding_window.index  # list.index scans in C, much faster than a Python loop
    i = -1
    while True:
        # Jump straight to the next slot whose key equals hash_key
        try:
            i = window_index(hash_key, i + 1)
        except ValueError:
            break
        if i == current_slot: # Don't compare with the current input index
            continue
        # Slot i holds the key for absolute position lap_start + i if that is already
        # behind input_index, otherwise it still holds one from the previous lap.
        start = lap_start + i
        if start > input_index:
            start -= WINDOW_SIZE
        if start < 0:
            continue
        # Count matching bytes between start and input_index (bounded by max_length)
        match_length = 0
        while match_length < max_length and byte_array[start + match_length] == byte_array[input_index + match_length]:
            match_length += 1
        if match_length > longest_match:
            longest_match = match_length
            longest_match_index = input_index - start  # distance back
            if match_length == max_length:
                break  # cannot be beaten
    if longest_match == 0:
        return -1, 0
    return longest_match_index, longest_match

def compress_byte_array():
    '''Compresses the global byte array using a sliding window and updates the LZB array.'''
    global input_array, lzb_array, sentinel_value
    input_index = 0
    sliding_index = 0
    sliding_window = [""] * WINDOW_SIZE  # Initialize all elements of the sliding window to ""
    total_steps = len(input_array)

    # Loop thru the input byte array using the input_index and sliding_index
    while input_index < total_steps:
        # Show progress
        if input_index % 1000 == 0:
            print(f"\r{input_index * 100 / total_steps:5.1f}%", end="", flush=True)

        # Create the hash key for the current input index and update the sliding window
        key = create_hash_key(input_array, input_index, KEY_LENGTH)
        sliding_window[sliding_index] = key

        # Find the longest match for the current hash key in the sliding window
        longest_match_index, longest_match_count = find_longest_match(input_array, input_index, sliding_window, key)
        if (longest_match_index != -1 and longest_match_count >= KEY_LENGTH):

            # Debug
            #if (input_index > WINDOW_SIZE):
            #    print(f"Input index: {input_index}, Longest match index: {longest_match_index}, Longest match count: {longest_match_count}")
            #    break
            
            # The index we save is relative to the start of the input array
            match_index = longest_match_index
            # Increment the input index and sliding windows by the length of the match
            for i in range(0, longest_match_count - 1):  # the final +1 below makes it a full skip
                input_index += 1
                sliding_index = input_index % WINDOW_SIZE
                key = create_hash_key(input_array, input_index, KEY_LENGTH)
                sliding_window[sliding_index] = key
            lzb_array.append(sentinel_value)
            lzb_array.extend(match_index.to_bytes(2, "big"))  # 16-bit index, high byte first
            lzb_array.append(longest_match_count)
        else:
            lzb_array.append(input_array[input_index])
            if input_array[input_index] == sentinel_value:
                lzb_array.extend(SENTINEL_INDEX.to_bytes(2, "big")) # Used for escaping the sentinel value
        # Increment the input index and update the sliding index for the next iteration
        input_index += 1
        sliding_index = input_index % WINDOW_SIZE
    print("\r100.0%")  # overwrite the last progress value and end the line

def decode_byte_array():
    '''Decodes the LZB array back into the original byte array.'''
    global lzb_array, sentinel_value
    decoded_array = []
    i = 0
    while i < len(lzb_array):
        if lzb_array[i] == sentinel_value:
            temp_index = int.from_bytes(lzb_array[i+1:i+3], "big")
            # Two possible states, either the sentinel value itself or a match reference
            if temp_index == SENTINEL_INDEX:
                decoded_array.append(sentinel_value)
                i += 3  # sentinel + 2-byte escape marker
            else:
                # temp_index is the distance back from the current output position
                length = lzb_array[i+3]
                start = len(decoded_array) - temp_index
                for j in range(length):
                    decoded_array.append(decoded_array[start + j])  # works for overlapping matches
                i += 4  # sentinel + 2-byte distance + length
        else:
            decoded_array.append(lzb_array[i])
            i += 1
    return decoded_array

def main():
    # Read the input file and identify the sentinel value or escape character
    global input_array, lzb_array, sentinel_value
    input_array = read_unsigned_byte_array(TEXT_FILE_PATH)
    print(f"Read {len(input_array)} bytes from the input file.")
    sentinel_value, sentinel_count = find_least_used_byte(input_array)
    print(f"Sentinel value: {sentinel_value}, Sentinel count: {sentinel_count}")
    
    compress_byte_array()  # Compress the byte array after initialization
    
    print(f"Compressed to {len(lzb_array)} bytes.")
    print(f"Compression ratio: {len(lzb_array) / len(input_array):.2f}")

    with open(OUTPUT_FILE_PATH, "wb") as file:
        file.write(lzb_array)
    print(f"Saved {len(lzb_array)} bytes to {OUTPUT_FILE_PATH}")
    
    # Decode the compressed array and save to test decode path
    decoded_array = decode_byte_array()
    with open(TEST_DECODE_PATH, "wb") as file:
        file.write(bytearray(decoded_array))
    print(f"Saved decoded bytes to {TEST_DECODE_PATH}")

if __name__ == "__main__":
    main()