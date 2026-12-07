DIVISOR_VALUE = 100
TEXT_FILE_PATH = "c:/Scripts/hutter/enwik9"
OUTPUT_FILE_PATH = "c:/Scripts/hutter/testdata2.txt"

# Reads the contents of a file as an unsigned byte array
def read_unsigned_byte_array(path: str) -> bytearray:
    with open(path, "rb") as file:
        return bytearray(file.read())

# Split the byte array into "divisor" sections and return the first one
def get_first_section(byte_array: bytearray, divisor: int) -> bytearray:
    section_size = len(byte_array) // divisor
    return byte_array[:section_size]

# Main script
def main():
    byte_array = read_unsigned_byte_array(TEXT_FILE_PATH)
    print(f"Read {len(byte_array)} bytes from the input file.")

    first_section = get_first_section(byte_array, DIVISOR_VALUE)
    with open(OUTPUT_FILE_PATH, "wb") as file:
        file.write(first_section)
    print(f"Saved the first section ({len(first_section)} bytes) to {OUTPUT_FILE_PATH}.")

if __name__ == "__main__":
    main()
