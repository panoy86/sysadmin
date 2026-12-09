import lzb3, huffman_2level, bwt, phrase_replacement
import time

FILE_PATH1 = "testdata2.txt"
FILE_PATH2 = "testdata2.compressed"
FILE_DECODE = "testdata2.out"  # Only used for verifying the algorithm being tested

def main():
    do_encode = True
    do_decode = False

    # Compression stage
    if do_encode:
        # Read the input test file
        input_data = lzb3.read_unsigned_byte_array(FILE_PATH1)
        print(f"Read {len(input_data)} bytes from the input file.")

        # Try this combo
        start_time = time.perf_counter()
        #input_data = bwt.bwt_encode(input_data)
        phrase_data = phrase_replacement.first_pass(input_data)
        lzb_array = lzb3.lz_encode(phrase_data)
        h2l_array = huffman_2level.huffman_2level_encode(lzb_array)
        print(f"Time spent: {(time.perf_counter() - start_time) / 60:.2f} minutes")
        print(f"Compression ratio: {len(h2l_array) / len(input_data):.2f}")
        
        # Save the compressed output to a file
        lzb3.write_unsigned_byte_array(FILE_PATH2, h2l_array)

    # Decompression stage and verifying output is the same as input
    if do_decode:
        h2l_array = lzb3.read_unsigned_byte_array(FILE_PATH2)
        lzb_array = huffman_2level.huffman_2level_decode(h2l_array)
        output_data = lzb3.lz_decode(lzb_array)
        #output_data = bwt.bwt_decode(output_data)
        lzb3.write_unsigned_byte_array(FILE_DECODE, output_data)

        # Compare the original file with the decoded file
        with open(FILE_PATH1, "rb") as f1, open(FILE_DECODE, "rb") as f2:
            original = f1.read()
            decoded = f2.read()
        if original == decoded:
            print("Verification OK: decoded file is identical to the original.")
        else:
            if len(original) != len(decoded):
                print(f"Verification FAILED: size mismatch ({len(original)} vs {len(decoded)} bytes).")
            first_diff = next((i for i, (a, b) in enumerate(zip(original, decoded)) if a != b), None)
            if first_diff is not None:
                print(f"Verification FAILED: first difference at byte {first_diff}.")

if __name__ == "__main__":
    main()  
