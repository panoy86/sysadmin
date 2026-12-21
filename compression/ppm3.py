import time
from typing import List, Union

# Global constants and variables
MAX_ORDER = 5
MAX_COUNT = 255
INPUT_FILE_PATH = "testdata2.txt"
ENCODED_FILE_PATH = "testdata2.ppm3"
DECODED_FILE_PATH = "testdata2.out"

#------------------------------------------------------------------------------
# Utility functions for reading and writing unsigned byte arrays
# Provides functions to read and write byte arrays from/to files safely.
# Simple progress bar function to display progress during encoding/decoding.
#------------------------------------------------------------------------------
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

def print_progress(label: str, completed: int, total: int) -> int:
    percent = completed * 100 // total if total else 100
    filled = completed * 50 // total if total else 50
    print(f"\r{label}: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
    return percent

#------------------------------------------------------------------------------
# PPM Compression and Decompression Functions
# works on a word-by-word basis, using whitespace as the delimiter between words.
#------------------------------------------------------------------------------

_PREC = 32
_TOP = (1 << _PREC) - 1
_HALF = 1 << (_PREC - 1)
_QUARTER = 1 << (_PREC - 2)
_WHITESPACE = frozenset(b" \t\n\r\v\f")
_WORD_STREAM_MAGIC = b"PPMW"

class _WordPPMModel:
    def __init__(self) -> None:
        self.tables = [dict() for _ in range(MAX_ORDER + 1)]
        self.history = []

    def levels(self):
        for order in range(min(MAX_ORDER, len(self.history)), -1, -1):
            context = tuple(self.history[-order:]) if order else ()
            counts = self.tables[order].get(context)
            if counts:
                yield counts

    def update(self, symbol: int) -> None:
        for order in range(min(MAX_ORDER, len(self.history)) + 1):
            context = tuple(self.history[-order:]) if order else ()
            counts = self.tables[order].setdefault(context, {})
            counts[symbol] = counts.get(symbol, 0) + 1
            if counts[symbol] > MAX_COUNT:
                for item in counts:
                    counts[item] = (counts[item] + 1) >> 1
        self.history.append(symbol)
        if len(self.history) > MAX_ORDER:
            del self.history[0]


class _WordArithmeticEncoder:
    def __init__(self) -> None:
        self.low, self.high, self.pending = 0, _TOP, 0
        self.bits = []

    def _emit(self, bit: int) -> None:
        self.bits.append(bit)
        self.bits.extend([1 - bit] * self.pending)
        self.pending = 0

    def encode(self, cumulative: int, frequency: int, total: int) -> None:
        interval = self.high - self.low + 1
        self.high = self.low + interval * (cumulative + frequency) // total - 1
        self.low = self.low + interval * cumulative // total
        while True:
            if self.high < _HALF:
                self._emit(0)
            elif self.low >= _HALF:
                self._emit(1)
                self.low -= _HALF
                self.high -= _HALF
            elif self.low >= _QUARTER and self.high < _HALF + _QUARTER:
                self.pending += 1
                self.low -= _QUARTER
                self.high -= _QUARTER
            else:
                break
            self.low <<= 1
            self.high = (self.high << 1) | 1

    def finish(self) -> bytearray:
        self.pending += 1
        self._emit(0 if self.low < _QUARTER else 1)
        while len(self.bits) % 8:
            self.bits.append(0)
        output = bytearray()
        for index in range(0, len(self.bits), 8):
            value = 0
            for bit in self.bits[index:index + 8]:
                value = (value << 1) | bit
            output.append(value)
        return output


class _WordArithmeticDecoder:
    def __init__(self, data: bytes):
        self.data, self.position = data, 0
        self.low, self.high = 0, _TOP
        self.value = 0
        for _ in range(_PREC):
            self.value = (self.value << 1) | self._bit()

    def _bit(self) -> int:
        byte_index = self.position >> 3
        bit = (
            (self.data[byte_index] >> (7 - (self.position & 7))) & 1
            if byte_index < len(self.data)
            else 0
        )
        self.position += 1
        return bit

    def target(self, total: int) -> int:
        interval = self.high - self.low + 1
        return ((self.value - self.low + 1) * total - 1) // interval

    def consume(self, cumulative: int, frequency: int, total: int) -> None:
        interval = self.high - self.low + 1
        self.high = self.low + interval * (cumulative + frequency) // total - 1
        self.low = self.low + interval * cumulative // total
        while True:
            if self.high < _HALF:
                pass
            elif self.low >= _HALF:
                self.low -= _HALF
                self.high -= _HALF
                self.value -= _HALF
            elif self.low >= _QUARTER and self.high < _HALF + _QUARTER:
                self.low -= _QUARTER
                self.high -= _QUARTER
                self.value -= _QUARTER
            else:
                break
            self.low <<= 1
            self.high = (self.high << 1) | 1
            self.value = (self.value << 1) | self._bit()


def _split_words(data: Union[bytes, bytearray]) -> List[bytes]:
    if not data:
        return []

    words = []
    start = 0
    in_whitespace = data[0] in _WHITESPACE
    for index in range(1, len(data)):
        is_whitespace = data[index] in _WHITESPACE
        if is_whitespace != in_whitespace:
            words.append(bytes(data[start:index]))
            start = index
            in_whitespace = is_whitespace
    words.append(bytes(data[start:]))
    return words


def ppm_word_encode(data: Union[bytes, bytearray]) -> bytearray:
    """Compress a byte stream using PPM over whitespace-delimited word runs."""
    words = _split_words(data)
    word_ids = {}
    vocabulary = []
    sequence = []
    for word in words:
        symbol = word_ids.get(word)
        if symbol is None:
            symbol = len(vocabulary)
            word_ids[word] = symbol
            vocabulary.append(word)
        sequence.append(symbol)

    output = bytearray(_WORD_STREAM_MAGIC)
    output.extend(len(sequence).to_bytes(4, "big"))
    output.extend(len(vocabulary).to_bytes(4, "big"))
    for word in vocabulary:
        output.extend(len(word).to_bytes(4, "big"))
        output.extend(word)

    last_percent = print_progress("Encoding", 0, len(sequence))
    if not sequence:
        print()
        return output

    model = _WordPPMModel()
    encoder = _WordArithmeticEncoder()
    for index, symbol in enumerate(sequence, 1):
        excluded = set()
        encoded = False
        for counts in model.levels():
            items = [(item, count) for item, count in counts.items() if item not in excluded]
            if not items:
                continue
            escape_frequency = len(items)
            total = sum(count for _, count in items) + escape_frequency
            if symbol in counts and symbol not in excluded:
                cumulative = 0
                for item, count in items:
                    if item == symbol:
                        break
                    cumulative += count
                encoder.encode(cumulative, counts[symbol], total)
                encoded = True
                break
            encoder.encode(total - escape_frequency, escape_frequency, total)
            excluded.update(counts)
        if not encoded:
            remaining = [item for item in range(len(vocabulary)) if item not in excluded]
            encoder.encode(remaining.index(symbol), 1, len(remaining))
        model.update(symbol)
        percent = index * 100 // len(sequence)
        if percent != last_percent:
            last_percent = print_progress("Encoding", index, len(sequence))

    output.extend(encoder.finish())
    print()
    return output


def ppm_word_decode(data: Union[bytes, bytearray]) -> bytearray:
    """Decompress a byte stream produced by ppm_word_encode."""
    if len(data) < 12 or bytes(data[:4]) != _WORD_STREAM_MAGIC:
        raise ValueError("Invalid PPM word stream header")

    sequence_length = int.from_bytes(data[4:8], "big")
    vocabulary_size = int.from_bytes(data[8:12], "big")
    if sequence_length == 0:
        if vocabulary_size != 0:
            raise ValueError("Invalid PPM word stream vocabulary")
        print_progress("Decoding", 0, 0)
        print()
        return bytearray()
    if vocabulary_size == 0 or vocabulary_size > sequence_length:
        raise ValueError("Invalid PPM word stream vocabulary")

    position = 12
    vocabulary = []
    seen_words = set()
    for _ in range(vocabulary_size):
        if position + 4 > len(data):
            raise ValueError("Truncated PPM word stream vocabulary")
        word_length = int.from_bytes(data[position:position + 4], "big")
        position += 4
        if word_length == 0 or position + word_length > len(data):
            raise ValueError("Invalid PPM word stream entry")
        word = bytes(data[position:position + word_length])
        position += word_length
        if word in seen_words:
            raise ValueError("Duplicate PPM word stream entry")
        seen_words.add(word)
        vocabulary.append(word)

    last_percent = print_progress("Decoding", 0, sequence_length)
    model = _WordPPMModel()
    decoder = _WordArithmeticDecoder(bytes(data[position:]))
    output = bytearray()
    for index in range(1, sequence_length + 1):
        excluded = set()
        symbol = None
        for counts in model.levels():
            items = [(item, count) for item, count in counts.items() if item not in excluded]
            if not items:
                continue
            escape_frequency = len(items)
            total = sum(count for _, count in items) + escape_frequency
            target = decoder.target(total)
            if target >= total - escape_frequency:
                decoder.consume(total - escape_frequency, escape_frequency, total)
                excluded.update(counts)
                continue

            cumulative = 0
            for item, count in items:
                if target < cumulative + count:
                    symbol = item
                    decoder.consume(cumulative, count, total)
                    break
                cumulative += count
            break

        if symbol is None:
            remaining = [item for item in range(vocabulary_size) if item not in excluded]
            symbol_index = decoder.target(len(remaining))
            if symbol_index >= len(remaining):
                raise ValueError("Invalid PPM word stream symbol")
            symbol = remaining[symbol_index]
            decoder.consume(symbol_index, 1, len(remaining))

        output.extend(vocabulary[symbol])
        model.update(symbol)
        percent = index * 100 // sequence_length
        if percent != last_percent:
            last_percent = print_progress("Decoding", index, sequence_length)
    print()
    return output


#------------------------------------------------------------------------------
# Main function to run the PPM word compression and decompression
#------------------------------------------------------------------------------

def main():
    # Read the input file and show stats
    input_data = read_unsigned_byte_array(INPUT_FILE_PATH)
    print(f"PPM3, read {len(input_data)} bytes from {INPUT_FILE_PATH}")

    # Start the encoding and who time it took, plus compression ratio
    start_time = time.perf_counter()
    encoded_data = ppm_word_encode(input_data)
    end_time = time.perf_counter()
    elapsed_time = end_time - start_time
    compression_ratio = len(encoded_data) / len(input_data) if input_data else 0
    print(f"PPM3 encoding took {elapsed_time:.2f} seconds")
    print(f"Compression ratio: {compression_ratio:.2%}, with encoded data size at {len(encoded_data)/1024:.2f} KB")

    # Decode the encoded data and write to the output file, compare with the original
    output_data = ppm_word_decode(encoded_data)
    write_unsigned_byte_array(DECODED_FILE_PATH, output_data)
    if input_data == output_data:
        print("Decoding successful, output matches the original input.")
    else:
        print("Decoding failed, output does not match the original input.")

if __name__ == "__main__":
    main()