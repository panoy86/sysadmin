'''
Helper functions:
Includes functions for reading and writing unsigned byte arrays and printing progress.
Progress is displayed as a 50-character wide bar with percentage.
'''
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

def print_progress(status: str, done: int, total: int) -> None:
    percent = done * 100 // total if total else 100
    filled = percent // 2
    print(f"\r{status}: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
    if done == total:
        print()