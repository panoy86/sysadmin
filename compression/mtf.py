import helper_functions as hf # pyright: ignore[reportMissingImports]

INPUT_FILE = "testdata2.bwt"
ENCODED_FILE = "testdata2.mtf"
DECODED_FILE = "testdata2.out"

# Move-to-front transform.
#   Keeps a list of all 256 byte values, initially in order 0..255.
#   Each input byte is replaced by its current position in the list, then moved to the front.
#   Recently used bytes get small numbers, so data with locality (e.g. BWT output) becomes
#   a stream dominated by 0s and other small values, which entropy coders handle well.
#   Output is the same length as the input, and no header is needed.
def mtf_encode(byte_array: bytearray) -> bytearray:
    table = list(range(256))
    result = bytearray(len(byte_array))
    total = len(byte_array)
    next_report = 0
    for i in range(total):
        if i >= next_report:                # redraw about once per percent, not once per byte
            hf.print_progress("MTF encoding", i, total)
            next_report = i + max(1, total // 100)

        b = byte_array[i]
        index = table.index(b)
        result[i] = index
        if index:
            del table[index]
            table.insert(0, b)
    hf.print_progress("MTF encoding", total, total)
    return result

# Reverse the transform: each input value is a position in the list. Output the byte found
# there, then move it to the front, exactly as the encoder did.
def mtf_decode(byte_array: bytearray) -> bytearray:
    table = list(range(256))
    result = bytearray(len(byte_array))
    total = len(byte_array)
    next_report = 0
    for i in range(total):
        if i >= next_report:
            hf.print_progress("MTF decoding", i, total)
            next_report = i + max(1, total // 100)

        index = byte_array[i]
        b = table[index]
        result[i] = b
        if index:
            del table[index]
            table.insert(0, b)
    hf.print_progress("MTF decoding", total, total)
    return result


# Main script
def main():
    input_data = hf.read_unsigned_byte_array(INPUT_FILE)
    print(f"MTF, read {len(input_data)/1024/1024:.2f} MB from the input file {INPUT_FILE}")

    # Start MTF transform
    encoded_data = mtf_encode(input_data)
    zeros = encoded_data.count(0)
    print(f"Zeros in output: {zeros / max(1, len(encoded_data)):.2%} (input had {input_data.count(0) / max(1, len(input_data)):.2%})")
    hf.write_unsigned_byte_array(ENCODED_FILE, encoded_data)

    # Start MTF inverse transform
    decoded_data = mtf_decode(encoded_data)
    hf.write_unsigned_byte_array(DECODED_FILE, decoded_data)
    print("Round trip OK" if decoded_data == input_data else "Round trip FAILED")

if __name__ == "__main__":
    main()
