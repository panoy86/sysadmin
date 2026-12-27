import helper_functions as hf # pyright: ignore[reportMissingImports]

BLOCK_LENGTH = 1024 * 256
INPUT_FILE = "testdata2.txt"
ENCODED_FILE = "testdata2.bwt"
DECODED_FILE = "testdata2.out" # Use for comparing original input file to ensure correctness after decoding

def sort_rotations(text):
    """
    Returns the start indexes of all cyclic rotations of text in sorted order (the suffix
    array of the cyclic string), built by prefix doubling in O(n log^2 n).

    Every rotation gets a rank for its first `length` characters. Each round sorts by the pair
    (rank of the rotation, rank of the rotation `length` characters later), which orders the
    rotations by their first 2 * length characters, and then the ranks are recomputed. The
    rotations are fully ordered once length reaches n or all ranks are different. Equal
    rotations (periodic text) keep ascending index order, as a stable sort of the rotations
    would give.
    """
    n = len(text)
    symbols = {char: rank for rank, char in enumerate(sorted(set(text)))}
    rank = [symbols[char] for char in text]
    classes = len(symbols)
    order = sorted(range(n), key=rank.__getitem__)       # right as it stands if every char is different
    length = 1
    while classes < n and length < n:
        later = rank[length:] + rank[:length]            # rank of the rotation `length` further on
        key = [r * classes + s for r, s in zip(rank, later)]
        order = sorted(range(n), key=key.__getitem__)    # stable: ties stay in index order
        rank = [0] * n
        current = 0
        previous = key[order[0]]
        for i in order:
            if key[i] != previous:
                current += 1
                previous = key[i]
            rank[i] = current
        classes = current + 1
        length *= 2
    return order

def bwt_encode_block(text):
    """Encode a text block (1..BLOCK_LENGTH chars) as (last_column, original_row)."""
    n = len(text)
    if not 0 < n <= BLOCK_LENGTH:
        raise ValueError(f"text must be between 1 and {BLOCK_LENGTH} characters long")

    order = sort_rotations(text)
    last_column = "".join(text[i - 1] for i in order)    # text[-1] wraps for i = 0
    return last_column, order.index(0)

def bwt_decode_block(last_column, original_row):
    """Decode a block produced by bwt_encode_block()."""
    n = len(last_column)
    if not 0 < n <= BLOCK_LENGTH:
        raise ValueError(f"last_column must be between 1 and {BLOCK_LENGTH} characters long")
    if not isinstance(original_row, int) or not 0 <= original_row < n:
        raise ValueError("original_row must be an integer within the block")

    counts = {}
    occurrence = []
    for char in last_column:
        occurrence.append(counts.get(char, 0))
        counts[char] = counts.get(char, 0) + 1

    first_row = {}
    offset = 0
    for char in sorted(counts):
        first_row[char] = offset
        offset += counts[char]

    row = original_row
    result = []
    for _ in range(n):
        char = last_column[row]
        result.append(char)
        row = first_row[char] + occurrence[row]
    return "".join(reversed(result))

def bwt_encode(byte_array: bytearray) -> bytearray:
    """Encode data in blocks. Each block: 4-byte row, 4-byte length (little endian), then last column."""
    output = bytearray()
    total = len(byte_array)
    for i in range(0, total, BLOCK_LENGTH):
        block = bytes(byte_array[i:i + BLOCK_LENGTH]).decode("latin-1")
        last_column, original_row = bwt_encode_block(block)
        output += original_row.to_bytes(4, "little")
        output += len(last_column).to_bytes(4, "little")
        output += last_column.encode("latin-1")
        # Show progress
        done = min(i + BLOCK_LENGTH, total)
        percent = done * 100 // total
        filled = done * 50 // total
        hf.print_progress("BWT progress",done, total)
        
    if total:
        print()
    return output

def bwt_decode(byte_array: bytearray) -> bytearray:
    decoded_blocks = []
    offset = 0
    while offset < len(byte_array):
        if len(byte_array) - offset < 8:
            raise ValueError("incomplete block header")
        original_row = int.from_bytes(byte_array[offset:offset + 4], "little")
        block_length = int.from_bytes(byte_array[offset + 4:offset + 8], "little")
        offset += 8
        if block_length > len(byte_array) - offset:
            raise ValueError("incomplete block data")
        last_column = bytes(byte_array[offset:offset + block_length]).decode("latin-1")
        offset += block_length
        decoded_blocks.append(bwt_decode_block(last_column, original_row))
    return bytearray("".join(decoded_blocks).encode("latin-1"))

def main():
    # Start the BWT encoding process
    input_data = hf.read_unsigned_byte_array(INPUT_FILE)
    bwt_data = bwt_encode(input_data)
    hf.write_unsigned_byte_array(ENCODED_FILE, bwt_data)

    # Decode the file to verify correctness
    decoded_data = bwt_decode(bwt_data)
    hf.write_unsigned_byte_array(DECODED_FILE, decoded_data)
    print("Round trip OK" if decoded_data == input_data else "Round trip FAILED")

if __name__ == "__main__":
    main()
