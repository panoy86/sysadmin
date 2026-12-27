# Adaptive order-N (0 to 255, default 5) rANS compressor
# Best compression rate so far

from array import array
import time
import helper_functions as hf # pyright: ignore[reportMissingImports]


INPUT_FILE = "testdata2.txt"    # 2878 KB - txt
#INPUT_FILE = "testdata2.bwt"   # 4133 KB - txt+bwt 64kb-bwt
                                # 3954 KB - txt+bwt 128kb-bwt
                                # 3771 KB - txt+bwt 256kb-bwt
INPUT_FILE = "testdata2.mtf"    # 3776 KB - txt+bwt+mtf
                                # 3429 KB - txt+bwt+mtf 256kb-bwt
#INPUT_FILE = "testdata2.mtf"   # 4056 KB - txt+bwt+rle+mtf
INPUT_FILE = "testdata2.rle"    # 3984 KB - txt+bwt+rle 256kb-bwt
ENCODED_FILE = "testdata2.an2"
DECODED_FILE = "testdata2.out"

# Number of previous bytes each byte's probability is conditioned on (0 = order-0).
# The model is adaptive: encoder and decoder both start empty and learn the same
# statistics as they go, so no frequency tables are stored in the file. The order is
# stored in the file (one byte), so decoding does not depend on this setting.
ORDER = 5

# Adaptive rANS (Asymmetric Numeral Systems) codec with an order-N context model.
#
# Model, identical on both sides:
#   * Every context (the previous ORDER bytes) keeps counts for the bytes seen after
#     it, plus an ESCAPE symbol whose count is the number of distinct bytes seen.
#   * A byte seen in its context is coded from that context's counts.
#   * Otherwise (or if the context is new) the byte is coded from an adaptive order-0
#     model over all 256 bytes; for a known context an ESCAPE is coded first.
#   * After each byte the counts are increased by _INCREMENT (a larger value adapts
#     faster to the most recent statistics).
#
# rANS decodes in the opposite order to encoding, but the adaptive model must be
# updated in file order. So the encoder first runs the model forwards to record each
# coded event as (cumulative, frequency), then feeds them to rANS in reverse.
_SCALE_BITS = 15                # every distribution is scaled to sum to 2**15
_SCALE = 1 << _SCALE_BITS
_RANS_L = 1 << 23               # lower bound of the normalised state interval
_MAX_ORDER = 255                # the order is stored in one header byte
_INCREMENT = 2                  # count added each time a byte is seen
_MAX_COUNT = 1 << 13            # halve a table's counts when one exceeds this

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

def _print_progress(label: str, done: int, total: int) -> None:
    percent = done * 100 // total if total else 100
    filled = percent // 2
    print(f"\r{label}: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)

def _scaled(counts):
    '''
    Scales a list of counts so the frequencies sum to exactly _SCALE, each at least 1.
    Deterministic, so the encoder and decoder derive identical frequencies.
    '''
    spare = _SCALE - len(counts)
    total = sum(counts)
    freqs = [1 + c * spare // total for c in counts]
    freqs[counts.index(max(counts))] += _SCALE - sum(freqs)   # rounding leftover
    return freqs

class _Model:
    '''Adaptive order-N model shared by the encoder and the decoder.'''

    def __init__(self, order):
        self.mask = (1 << (8 * order)) - 1
        self.ctx = 0                  # previous `order` bytes (zeros before the start)
        self.contexts = {}            # ctx -> {byte: count}
        self.order0 = [1] * 256       # fallback counts, every byte starts codable

    def context_dist(self):
        '''(bytes, frequencies) for the current context, the last frequency being the
        escape; (None, None) if this context has not occurred yet.'''
        seen = self.contexts.get(self.ctx)
        if seen is None:
            return None, None
        counts = list(seen.values())
        counts.append(len(seen))      # escape count
        return list(seen), _scaled(counts)

    def order0_dist(self):
        return _scaled(self.order0)

    def update(self, symbol):
        seen = self.contexts.get(self.ctx)
        if seen is None:
            seen = self.contexts[self.ctx] = {}
        seen[symbol] = seen.get(symbol, 0) + _INCREMENT
        if seen[symbol] > _MAX_COUNT:
            for key in seen:
                seen[key] = (seen[key] + 1) >> 1
        self.order0[symbol] += _INCREMENT
        if self.order0[symbol] > _MAX_COUNT:
            self.order0 = [(c + 1) >> 1 for c in self.order0]
        self.ctx = ((self.ctx << 8) | symbol) & self.mask

def _write_varint(value: int) -> bytes:
    out = bytearray()
    while value >= 0x80:
        out.append((value & 0x7F) | 0x80)
        value >>= 7
    out.append(value)
    return bytes(out)

def _read_varint(data: bytes, pos: int):
    value = shift = 0
    while True:
        byte = data[pos]
        pos += 1
        value |= (byte & 0x7F) << shift
        if not byte & 0x80:
            return value, pos
        shift += 7
        if shift > 63:
            raise ValueError("invalid length")

def ans_encode(data, order=None):
    """Encode a bytes-like stream. The output starts with only the order and length."""
    if not isinstance(data, (bytes, bytearray, memoryview)):
        raise TypeError("data must be bytes-like")
    data = bytes(data)
    if order is None:
        order = ORDER
    if not 0 <= order <= _MAX_ORDER:
        raise ValueError(f"order must be between 0 and {_MAX_ORDER}")

    # Pass 1: run the model forwards, recording each coded event as (cumulative, frequency)
    total_length = len(data)
    model = _Model(order)
    cumulatives, frequencies = array("H"), array("H")
    step = max(1, total_length // 100)
    for i, symbol in enumerate(data):
        if i % step == 0:
            _print_progress("Modelling", i, total_length)
        keys, freqs = model.context_dist()
        coded = False
        if keys is not None:
            if symbol in keys:
                k = keys.index(symbol)
                cumulatives.append(sum(freqs[:k]))
                frequencies.append(freqs[k])
                coded = True
            else:                                          # escape to order-0
                cumulatives.append(_SCALE - freqs[-1])
                frequencies.append(freqs[-1])
        if not coded:
            freqs = model.order0_dist()
            cumulatives.append(sum(freqs[:symbol]))
            frequencies.append(freqs[symbol])
        model.update(symbol)
    if total_length:
        _print_progress("Modelling", total_length, total_length)
        print()

    # Pass 2: rANS-encode the events in reverse so the decoder reads them in order.
    # Bytes are emitted in reverse order too and flipped at the end.
    state = _RANS_L
    emitted = bytearray()
    x_max_base = (_RANS_L >> _SCALE_BITS) << 8
    for j in range(len(frequencies) - 1, -1, -1):
        frequency, cumulative = frequencies[j], cumulatives[j]
        threshold = x_max_base * frequency
        while state >= threshold:
            emitted.append(state & 0xFF)
            state >>= 8
        state = ((state // frequency) << _SCALE_BITS) + state % frequency + cumulative

    header = bytes([order]) + _write_varint(total_length)
    return header + state.to_bytes(4, "little") + bytes(reversed(emitted))

def ans_decode(encoded):
    """Decode an ``ans_encode`` result. Raises ValueError for invalid/truncated input."""
    if not isinstance(encoded, (bytes, bytearray, memoryview)):
        raise TypeError("encoded data must be bytes-like")
    encoded = bytes(encoded)
    try:
        order = encoded[0]
        length, offset = _read_varint(encoded, 1)
    except IndexError as error:
        raise ValueError("invalid or truncated ANS data") from error
    if offset + 4 > len(encoded):
        raise ValueError("invalid or truncated ANS data")
    state = int.from_bytes(encoded[offset:offset + 4], "little")
    offset += 4
    if state < _RANS_L:
        raise ValueError("invalid ANS state")

    def decode_step(freqs):
        '''Decodes one event against `freqs`; returns its index.'''
        nonlocal state, offset
        slot = state & (_SCALE - 1)
        cumulative = 0
        for k, frequency in enumerate(freqs):
            if slot < cumulative + frequency:
                break
            cumulative += frequency
        state = frequency * (state >> _SCALE_BITS) + slot - cumulative
        while state < _RANS_L:
            state = (state << 8) | encoded[offset]
            offset += 1
        return k

    model = _Model(order)
    output = bytearray()
    step = max(1, length // 100)
    try:
        for i in range(length):
            if i % step == 0:
                _print_progress("Decoding", i, length)
            keys, freqs = model.context_dist()
            symbol = None
            if keys is not None:
                k = decode_step(freqs)
                if k < len(keys):
                    symbol = keys[k]                       # otherwise: escape to order-0
            if symbol is None:
                symbol = decode_step(model.order0_dist())
            output.append(symbol)
            model.update(symbol)
    except IndexError as error:
        raise ValueError("truncated ANS data") from error
    if length:
        _print_progress("Decoding", length, length)
        print()

    if offset != len(encoded) or state != _RANS_L:
        raise ValueError("invalid ANS data")
    return bytes(output)

def main():
    # Read the input text file
    input_data = read_unsigned_byte_array(INPUT_FILE)
    print(f"Adaptive ANS (order {ORDER}), read {len(input_data) // (1024 * 1024)} MB from {INPUT_FILE}")

    # Encode the data
    start_time = time.perf_counter()
    encoded_data = ans_encode(input_data)
    print(f"Encoding time: {time.perf_counter() - start_time:.2f} seconds")
    print(f"Compression ratio: {len(encoded_data) / len(input_data):.2%}, size {len(encoded_data) // 1024} KB")
    write_unsigned_byte_array(ENCODED_FILE, encoded_data)

    # Decode the data back
    start_time = time.perf_counter()
    decoded_data = ans_decode(encoded_data)
    end_time = time.perf_counter()
    print(f"Decoding time: {end_time - start_time:.2f} seconds")
    write_unsigned_byte_array(DECODED_FILE, decoded_data)

    # Verify that the original and decoded data are the same
    if (input_data == decoded_data):
        print("Verification passed: decoded data matches the original.")
    else:
        print("Verification failed: decoded data does not match the original.")

if __name__ == "__main__":
    main()
