import bwt, rle, ppm2, helper_functions as hf # pyright: ignore[reportMissingImports]
import time

def main():
    do_encode = True
    do_decode = False
    do_compare = False

    # BWT stage
    if do_encode:
        print("Starting BWT encoding...")
        input_data = hf.read_unsigned_byte_array("testdata2.txt")
        bwt_data = bwt.bwt_encode(input_data)
        hf.write_unsigned_byte_array("testdata2.bwt", bwt_data)

        # RLE encoding stage
        sentinel_byte = rle.find_least_used_byte(bwt_data)
        rle_data = rle.rle_encode(bwt_data, sentinel_byte)
        print(f"Compression ratio: {len(rle_data) / len(input_data):.2%}")

    if do_decode:
        print("Starting BWT decoding...")
        input_data1 = hf.read_unsigned_byte_array("testdata2.rle")
        input_data1 = rle.rle_decode(input_data1)
        input_data1 = ppm2.ppm_decode(input_data1)
        input_data1 = bwt.bwt_decode(input_data1)
        hf.write_unsigned_byte_array("testdata2.out", input_data1)

    # Compare input and output for fidelity
    if do_compare:
        with open("testdata2.txt", "rb") as f1, open("testdata2.out", "rb") as f2:
            original = f1.read()
            decoded = f2.read()
        if original == decoded:
            print("Verification OK: decoded file is identical to the original.")
        else:
            print("Verification failed.")

if __name__ == "__main__":
    main()  
