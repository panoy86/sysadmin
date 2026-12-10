TEXT_FILE_PATH = "testdata1.lzb"
COMPRESSED_FILE_PATH = "testdata1.ans"
TEST_DECODE_PATH = "testdata1.out"

# Byte-oriented rANS (Asymmetric Numeral Systems) codec.
_MAGIC = b"ANS1"
_SCALE_BITS = 12
_SCALE = 1 << _SCALE_BITS
_RANS_L = 1 << 23
_SYMBOLS = 256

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

def _frequencies(data):
    counts = [0] * _SYMBOLS
    for symbol in data:
        counts[symbol] += 1
    present = [symbol for symbol, count in enumerate(counts) if count]
    if not present:
        return [0] * _SYMBOLS

    frequencies = [0] * _SYMBOLS
    remaining = _SCALE - len(present)
    remainders = []
    for symbol in present:
        share, remainder = divmod(counts[symbol] * remaining, len(data))
        frequencies[symbol] = share + 1
        remainders.append((remainder, symbol))
    for _, symbol in sorted(remainders, reverse=True)[:_SCALE - sum(frequencies)]:
        frequencies[symbol] += 1
    return frequencies

def ans_encode(data):
    """Encode a bytes-like stream; the returned bytes include its model and length."""
    if not isinstance(data, (bytes, bytearray, memoryview)):
        raise TypeError("data must be bytes-like")
    data = bytes(data)
    if len(data) >= 1 << 64:
        raise ValueError("input is too large")

    frequencies = _frequencies(data)
    cumulative = [0] * _SYMBOLS
    total = 0
    for symbol, frequency in enumerate(frequencies):
        cumulative[symbol] = total
        total += frequency

    state = _RANS_L
    emitted = bytearray()
    
    # Add progress bar for encoding
    total_length = len(data)
    if total_length > 0:
        progress_step = max(1, total_length // 100)  # redraw roughly once per percent
        next_update = 0
        for i, symbol in enumerate(reversed(data)):
            # Progress bar (a threshold, not a modulo, because matches can jump over positions)
            if i >= next_update:
                next_update = i + progress_step
                percent = i * 100 // total_length
                filled = percent // 2
                print(f"\rEncoding: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
            
            frequency = frequencies[symbol]
            threshold = ((_RANS_L >> _SCALE_BITS) << 8) * frequency
            while state >= threshold:
                emitted.append(state & 0xFF)
                state >>= 8
            state = ((state // frequency) << _SCALE_BITS) + state % frequency + cumulative[symbol]
        print(f"\rEncoding: [{'#' * 50}] 100%")
    else:
        # Handle empty input
        for symbol in reversed(data):
            frequency = frequencies[symbol]
            threshold = ((_RANS_L >> _SCALE_BITS) << 8) * frequency
            while state >= threshold:
                emitted.append(state & 0xFF)
                state >>= 8
            state = ((state // frequency) << _SCALE_BITS) + state % frequency + cumulative[symbol]

    header = _MAGIC + len(data).to_bytes(8, "big")
    header += b"".join(frequency.to_bytes(2, "big") for frequency in frequencies)
    return header + state.to_bytes(4, "little") + bytes(reversed(emitted))

def ans_decode(encoded):
    """Decode an ``encode`` result. Raises ValueError for invalid/truncated input."""
    if not isinstance(encoded, (bytes, bytearray, memoryview)):
        raise TypeError("encoded data must be bytes-like")
    encoded = bytes(encoded)
    header_size = 4 + 8 + 2 * _SYMBOLS
    if len(encoded) < header_size + 4 or encoded[:4] != _MAGIC:
        raise ValueError("invalid or truncated ANS data")

    length = int.from_bytes(encoded[4:12], "big")
    frequencies = [
        int.from_bytes(encoded[12 + 2 * i:14 + 2 * i], "big")
        for i in range(_SYMBOLS)
    ]
    if (length == 0 and any(frequencies)) or (
        length != 0 and sum(frequencies) != _SCALE
    ):
        raise ValueError("invalid frequency table")

    cumulative = [0] * _SYMBOLS
    table = [0] * _SCALE
    total = 0
    for symbol, frequency in enumerate(frequencies):
        cumulative[symbol] = total
        for slot in range(total, total + frequency):
            table[slot] = symbol
        total += frequency

    offset = header_size
    state = int.from_bytes(encoded[offset:offset + 4], "little")
    offset += 4
    if state < _RANS_L:
        raise ValueError("invalid ANS state")

    output = bytearray()
    try:
        for _ in range(length):
            slot = state & (_SCALE - 1)
            symbol = table[slot]
            frequency = frequencies[symbol]
            state = frequency * (state >> _SCALE_BITS) + slot - cumulative[symbol]
            while state < _RANS_L:
                state = (state << 8) | encoded[offset]
                offset += 1
            output.append(symbol)
    except IndexError as error:
        raise ValueError("truncated ANS data") from error

    if offset != len(encoded) or state != _RANS_L:
        raise ValueError("invalid ANS data")
    return bytes(output)

def main():
    # Read the input text file
    input_data = read_unsigned_byte_array(TEXT_FILE_PATH)
    print(f"Read {len(input_data)} bytes from {TEXT_FILE_PATH}")

    # Encode the data
    ans_data = ans_encode(input_data)

    # Write the encoded data to a compressed file
    with open(COMPRESSED_FILE_PATH, "wb") as f:
        f.write(ans_data)
    print(f"Compression ratio: {len(ans_data) / len(input_data):.2f}")

    # Decode the data back
    decoded_data = ans_decode(ans_data)

    # Write the decoded data to an output file
    with open(TEST_DECODE_PATH, "wb") as f:
        f.write(decoded_data)

    # Verify that the original and decoded data are the same
    assert input_data == decoded_data, "Decoded data does not match original!"

if __name__ == "__main__":
    main()