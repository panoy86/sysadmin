'''
LZ77-based compression and decompression module.
It uses byte-size operators for compression, does not use bit-wise oprators and relies on escape characters for matched sequences.
Pattern used for a match is: escape_char (1 byte) + match_index (2 bytes) + match_length (1 byte)
Minimum match length is 5 bytes.
'''
import time
from array import array
import helper_functions as hf # pyright: ignore[reportMissingImports]

# Global constants and variables
TEXT_FILE_PATH = "testdata2.rle"
COMPRESSED_FILE_PATH = "testdata2.lz4"
TEST_DECODE_PATH = "testdata2.out"
WINDOW_SIZE = 65534       # If escaped 2-byte is between 0..65534, it represents a match index
ESCAPE_CHAR_INDEX = 65535 # If found, next character is an escaped byte
MIN_MATCH_LENGTH = 5
MAX_MATCH_LENGTH = 255
MAX_CHAIN_LENGTH = 32     # candidates tried per search by find_longest_match_v4

'''
Help functions
- Find the least used byte in a byte array.
'''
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


#------------------------------------------------------------------------------
# LZB v4 Compressor class
#------------------------------------------------------------------------------
class LZB4Compressor:
    def __init__(self):
        self.window_size = WINDOW_SIZE
        self.escape_char_index = ESCAPE_CHAR_INDEX
        self.min_match_length = MIN_MATCH_LENGTH
        self.max_match_length = MAX_MATCH_LENGTH
        self.escape_char = None
        self.encoded_data = bytearray()
        self.max_chain_length = MAX_CHAIN_LENGTH
        self.hash_table = {}        # used by find_longest_match_v4
        self.next_insert = 0        # first position not yet added to hash_table

    # Hash-chain search: no scanning of the window at all
    def find_longest_match_v4(self, data: bytearray, window_start: int, position: int) -> tuple[int, int]:
        '''
        Finds a long match of the bytes starting at data[position] in the sliding window
        data[window_start:position], using a hash table instead of scanning the window.
        The table maps every min_match_length-byte string seen so far to the list of positions
        where it starts. Those candidates are tried from the most recent backwards and each is
        extended; the search gives up after max_chain_length candidates, so the cost per call
        no longer depends on the window size.
        Positions must be queried in increasing order: the table is filled up to `position`
        on each call, and lz_encode resets it. A match lies completely inside the window,
        as in v1..v3.
        param data: The whole input as a bytearray (or bytes).
        param window_start: Index in data where the sliding window starts.
        param position: Index in data where the string to match starts (the window ends here).
        return: A tuple (offset, length) of the match, with offset relative to window_start.
                If no match is found, returns (0, 0). On equal lengths the nearest candidate wins,
                and when max_chain_length cuts the search short the result may be shorter than
                the true longest match.
        '''
        min_len = self.min_match_length
        table = self.hash_table

        # Add every position that can start a complete match inside the window: p + min_len <= position
        for p in range(self.next_insert, position - min_len + 1):
            key = bytes(data[p:p + min_len])
            positions = table.get(key)
            if positions is None:
                table[key] = [p]
            else:
                positions.append(p)
        if position - min_len + 1 > self.next_insert:
            self.next_insert = position - min_len + 1

        longest = min(self.max_match_length, len(data) - position)
        if longest < min_len:
            return 0, 0
        candidates = table.get(bytes(data[position:position + min_len]))
        if candidates is None:
            return 0, 0

        best_position = -1
        best_length = 0
        tried = 0
        for k in range(len(candidates) - 1, -1, -1):        # most recent first
            p = candidates[k]
            if p < window_start or tried >= self.max_chain_length:
                break
            tried += 1
            limit = min(longest, position - p)              # the match must end inside the window
            if limit <= best_length:
                continue                                    # cannot beat the current best
            if best_length >= min_len and data[p + best_length] != data[position + best_length]:
                continue                                    # quick reject: differs where the best one ends
            length = min_len
            while length < limit and data[p + length] == data[position + length]:
                length += 1
            if length > best_length:
                best_position = p
                best_length = length
                if length == longest:
                    break                                   # cannot do better
        if best_length == 0:
            return 0, 0
        return best_position - window_start, best_length

    # Uses Python's native bytearray search functions
    def find_longest_match_v3(self, data: bytearray, window_start: int, position: int) -> tuple[int, int]:
        '''
        Finds the longest match of the bytes starting at data[position] in the sliding window
        data[window_start:position], using Python's native bytearray search functions.
        The search runs in place on data, so the window is never copied.
        param data: The whole input as a bytearray (or bytes).
        param window_start: Index in data where the sliding window starts.
        param position: Index in data where the string to match starts (the window ends here).
        return: A tuple (offset, length) of the match, with offset relative to window_start.
                If no match is found, returns (0, 0).
        '''
        best_offset = 0
        best_length = 0
        search_start = window_start
        longest = min(self.max_match_length, len(data) - position)
        for length in range(self.min_match_length, longest + 1):
            index = data.find(data[position:position + length], search_start, position)
            if index != -1:
                best_offset = index - window_start
                best_length = length
                # The leftmost match of a longer pattern can't be left of the leftmost match
                # of its shorter prefix, so the next search can resume from here.
                search_start = index
            else:
                break # break the loop early since we know longer matches won't be found
        return best_offset, best_length

    # BMH (Boyer-Moore-Horspool) search for the longest match
    def find_longest_match_v2(self, sliding_window: memoryview, string_to_match: memoryview) -> tuple[int, int]:
        '''
        Finds the longest match of string_to_match in the sliding_window, using the
        Boyer-Moore-Horspool (BMH) algorithm with a shift table.
        param sliding_window: The memoryview of the sliding window.
        param string_to_match: The memoryview of the string to match.
        return: A tuple (offset, length) of the match. If no match is found, returns (0, 0).

        BMH is run once, for the first min_match_length bytes. Every place that pattern occurs
        is a candidate, and each candidate is extended byte by byte as far as it keeps matching.
        The longest wins, and on a tie the leftmost, the same result as a brute-force scan.
        '''
        window_length = len(sliding_window)
        pattern_length = self.min_match_length
        longest = min(self.max_match_length, len(string_to_match))
        if longest < pattern_length or window_length < pattern_length:
            return 0, 0

        pattern = string_to_match[:pattern_length]
        last = pattern_length - 1

        # Shift table: how far the window position may move when the byte under the last
        # pattern position is c. Bytes not in the table shift by the whole pattern length.
        shift_table = {}
        for j in range(last):
            shift_table[pattern[j]] = last - j

        best_offset = 0
        best_length = 0
        position = 0
        while position + pattern_length <= window_length:
            # Compare from the last byte backwards
            k = last
            while k >= 0 and sliding_window[position + k] == pattern[k]:
                k -= 1
            if k < 0:
                # Candidate: the pattern matches here, so extend it as far as it goes
                length = pattern_length
                while (length < longest and position + length < window_length
                       and sliding_window[position + length] == string_to_match[length]):
                    length += 1
                if length > best_length:
                    best_offset = position
                    best_length = length
                    if length == longest:
                        break               # cannot do better
            position += shift_table.get(sliding_window[position + last], pattern_length)
        return best_offset, best_length

    # Brute-force search for the longest match of string_to_match in sliding_window
    def find_longest_match_v1(self, sliding_window: memoryview, string_to_match: memoryview) -> tuple[int, int]:
        '''
        Finds the longest match of string_to_match in the sliding_window.
        param sliding_window: The memoryview of the sliding window.
        param string_to_match: The memoryview of the string to match.
        return: A tuple (offset, length) of the match. If no match is found, returns (0, 0).
        '''
        best_offset = 0
        best_length = 0
        for offset in range(len(sliding_window)):
            length = 0
            while length < len(string_to_match) and offset + length < len(sliding_window) and sliding_window[offset + length] == string_to_match[length]:
                length += 1
            if length > best_length:
                best_offset = offset
                best_length = length
        return best_offset, best_length

    def lz_encode(self, data: bytearray) -> bytearray:
        # Initialize the escape character based on the least used byte in the data
        self.escape_char = find_least_used_byte(data)[0]
        print(f"Chosen escape character: {self.escape_char} with count {find_least_used_byte(data)[1]}")

        # Add the first byte as the escape character, and the first MIN_MATCH_LENGTH bytes as literal
        self.encoded_data.append(self.escape_char)
        self.encoded_data.extend(data[:self.min_match_length])
      
        # Start with an empty hash table for find_longest_match_v4
        self.hash_table = {}
        self.next_insert = 0

        # Iterate thru the rest of the data and apply LZB encoding
        i = self.min_match_length
        total_bytes = len(data)
        while i < total_bytes:
            # The sliding window is data[sliding_window_start:i]
            sliding_window_start = max(0, i - self.window_size)

            # Find the longest match in the sliding window
            offset, length = self.find_longest_match_v4(data, sliding_window_start, i)
            if length >= self.min_match_length:
                # Encode as (offset, length) pair using escape character
                self.encoded_data.append(self.escape_char)
                self.encoded_data.extend(offset.to_bytes(2, "big"))
                self.encoded_data.append(length)
                i += length
            else:
                # Encode as a literal byte
                self.encoded_data.append(data[i])
                i += 1
            hf.print_progress("Encoding", i, total_bytes)

            # Debug output for each step
            #print(f"i={i}, offset={offset}, length={length}")
            #if (i > 50):
            #    break
            
        hf.print_progress("Encoding", total_bytes, total_bytes)
        return self.encoded_data

#------------------------------------------------------------------------------
# Main function
#------------------------------------------------------------------------------
def main():
    # Read the input file and start the LZ compression
    input_data = hf.read_unsigned_byte_array(TEXT_FILE_PATH)
    print(f"LZB4, read {len(input_data) / (1024 * 1024):.2f} MB from {TEXT_FILE_PATH}")

    start_time = time.time()
    compressor = LZB4Compressor()
    compressed_data = compressor.lz_encode(input_data)
    end_time = time.time()
    print(f"Compression time: {end_time - start_time:.2f} seconds")
    print(f"Compression ratio: {len(compressed_data) / len(input_data):.2%}")

if __name__ == "__main__":
    main()

'''
Results for testdata3.txt:
find_longest_match_v1: 4355.31, 0.53
find_longest_match_v2: 1333.18, 53.22%
find_longest_match_v3:   53.15, 53.22%
find_longest_match_v4:   29.74, 53.46%

Results for testdata2.txt:
find_longest_match_v3:   279.74, 54.41%
find_longest_match_v4:   150.38, 54.67%
'''