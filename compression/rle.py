import helper_functions as hf # pyright: ignore[reportMissingImports]

# Script-wide varriables
INPUT_FILE = "testdata2.bwt"  # 6616 KB - 64kb-bwt
                              # 6421 KB - 128kb-bwt
                              # 6233 KB - 256kb-bwt
#INPUT_FILE = "testdata2.mtf"  # 6636 KB - 256kb-bwt
#INPUT_FILE = "testdata2.txt"  # 6636 KB - 256kb-bwt
ENCODED_FILE = "testdata2.rle"
DECODED_FILE = "testdata2.out"

# Find the least used byte in a byte array.
def find_least_used_byte(byte_array: bytearray) -> int:
    hash_counts = {}
    for b in byte_array:
        hash_counts[b] = hash_counts.get(b, 0) + 1
    least_frequent_byte = min(hash_counts, key=hash_counts.get)
    return least_frequent_byte

# Compress the byte array with RLE using a sentinel byte.
#   Runs of more than 4 identical bytes are encoded as: sentinel, count (5..255), byte.
#   Shorter runs are copied as-is. A literal sentinel byte is escaped as: sentinel, 0.
#   The first byte of the output is the sentinel byte itself, so the decoder needs no other input.
def rle_encode(byte_array: bytearray, sentinel_byte: int) -> bytearray:
    result = bytearray([sentinel_byte])
    total = len(byte_array)
    i = 0
    next_report = 0
    while i < total:
        if i >= next_report:                # redraw about once per percent, not once per byte
            hf.print_progress("Encoding", i, total)
            next_report = i + max(1, total // 100)

        # Measure the run of identical bytes starting at i (max 255)
        b = byte_array[i]
        run = 1
        while i + run < total and run < 255 and byte_array[i + run] == b:
            run += 1
        if run > 3:
            result.append(sentinel_byte)
            result.append(run)
            result.append(b)
        else:
            for _ in range(run):
                result.append(b)
                if b == sentinel_byte:
                    result.append(0)
        i += run
    hf.print_progress("Encoding", total, total)
    return result

# Decompress a byte array produced by rle_encode. The first byte is the sentinel byte.
def rle_decode(byte_array: bytearray) -> bytearray:
    if len(byte_array) == 0:
        raise ValueError("empty input: missing sentinel byte")
    sentinel_byte = byte_array[0]
    result = bytearray()
    total = len(byte_array)
    i = 1                                   # skip the sentinel byte
    while i < total:
        b = byte_array[i]
        if b == sentinel_byte:
            count = byte_array[i + 1]
            if count == 0:
                result.append(sentinel_byte)
                i += 2
            else:
                run_byte = byte_array[i + 2]
                result.extend([run_byte] * count)
                i += 3
        else:
            result.append(b)
            i += 1
    return result


# Main script
def main():
    input_data = hf.read_unsigned_byte_array(INPUT_FILE)
    print(f"RLE, read {len(input_data)/1024/1024:.2f} MB from the input file {INPUT_FILE}")

    # Identify the least frequent byte to use as a sentinel value.
    sentinel_byte = find_least_used_byte(input_data)
    print(f"Sentinel byte: {sentinel_byte}")

    # Start RLE compression
    encoded_data = rle_encode(input_data, sentinel_byte)
    print(f"Compression ratio: {len(encoded_data) / len(input_data):.2%} with size {len(encoded_data) / 1024:.2f} KB")
    hf.write_unsigned_byte_array(ENCODED_FILE, encoded_data)

    # Start RLE decompression
    decoded_data = rle_decode(encoded_data)
    hf.write_unsigned_byte_array(DECODED_FILE, decoded_data)
    print("Round trip OK" if decoded_data == input_data else "Round trip FAILED")

if __name__ == "__main__":
    main()