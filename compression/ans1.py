from bisect import bisect_right
import time

INPUT_FILE = "testdata2.txt"
ENCODED_FILE = "testdata2.an1"
DECODED_FILE = "testdata2.out"

# Number of previous bytes each byte's probability is conditioned on.
# 0 = a single global table (classic order-0 ANS); higher values build one
# frequency table per distinct context, which models the data better but makes
# the header larger. The value is stored in the file, so decoding does not
# depend on this setting.
ORDER = 4

# Byte-oriented rANS (Asymmetric Numeral Systems) codec with an order-N context model.
_MAGIC = b"ANSN"
_SCALE_BITS = 12
_SCALE = 1 << _SCALE_BITS
_RANS_L = 1 << 23
_SYMBOLS = 256
_MAX_ORDER = 255                # the order is stored in one header byte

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

def _normalize(counts):
    '''
    Scales a {symbol: count} dict so the frequencies sum to exactly _SCALE.
    Every symbol present keeps a frequency of at least 1.
    '''
    total = sum(counts.values())
    remaining = _SCALE - len(counts)
    frequencies = {}
    remainders = []
    for symbol, count in counts.items():
        share, remainder = divmod(count * remaining, total)
        frequencies[symbol] = share + 1
        remainders.append((remainder, symbol))
    # Hand the rounding leftovers to the symbols with the largest remainders
    for _, symbol in sorted(remainders, reverse=True)[:_SCALE - sum(frequencies.values())]:
        frequencies[symbol] += 1
    return frequencies

def _build_models(data, order):
    '''
    Returns {context: {symbol: frequency}} for every context that occurs. A context is
    the previous `order` bytes as a big-endian integer; missing history at the start of
    the data counts as zero bytes.
    '''
    mask = (1 << (8 * order)) - 1
    per_context = {}
    context = 0
    for symbol in data:
        counts = per_context.get(context)
        if counts is None:
            counts = per_context[context] = {}
        counts[symbol] = counts.get(symbol, 0) + 1
        context = ((context << 8) | symbol) & mask
    return {ctx: _normalize(counts) for ctx, counts in per_context.items()}

def _pack_header(length, order, models):
    '''
    Header layout: magic, original length (uint64), order (uint8), number of contexts
    (uint32), then for each context in ascending order: the context (`order` bytes),
    symbol count (uint16), and (uint8 symbol, uint16 frequency) pairs.
    '''
    header = bytearray(_MAGIC)
    header += length.to_bytes(8, "big")
    header += bytes([order])
    header += len(models).to_bytes(4, "big")
    for ctx in sorted(models):
        model = models[ctx]
        header += ctx.to_bytes(order, "big")
        header += len(model).to_bytes(2, "big")
        for symbol in sorted(model):
            header += bytes([symbol]) + model[symbol].to_bytes(2, "big")
    return header

def _unpack_header(encoded):
    '''Returns (original length, order, models, offset of the first byte after the header).'''
    try:
        if encoded[:4] != _MAGIC:
            raise ValueError("invalid or truncated ANS data")
        length = int.from_bytes(encoded[4:12], "big")
        order = encoded[12]
        context_count = int.from_bytes(encoded[13:17], "big")
        pos = 17
        models = {}
        for _ in range(context_count):
            if pos + order + 2 > len(encoded):
                raise ValueError("invalid or truncated ANS data")
            ctx = int.from_bytes(encoded[pos:pos + order], "big")
            pos += order
            n = int.from_bytes(encoded[pos:pos + 2], "big")
            pos += 2
            if n == 0 or n > _SYMBOLS or pos + 3 * n > len(encoded):
                raise ValueError("invalid frequency table")
            model = {}
            for _ in range(n):
                model[encoded[pos]] = int.from_bytes(encoded[pos + 1:pos + 3], "big")
                pos += 3
            if sum(model.values()) != _SCALE:
                raise ValueError("invalid frequency table")
            models[ctx] = model
    except IndexError as error:
        raise ValueError("invalid or truncated ANS data") from error
    return length, order, models, pos

def ans_encode(data, order=None):
    """Encode a bytes-like stream; the returned bytes include its model and length."""
    if not isinstance(data, (bytes, bytearray, memoryview)):
        raise TypeError("data must be bytes-like")
    data = bytes(data)
    if len(data) >= 1 << 64:
        raise ValueError("input is too large")
    if order is None:
        order = ORDER
    if not 0 <= order <= _MAX_ORDER:
        raise ValueError(f"order must be between 0 and {_MAX_ORDER}")

    total_length = len(data)
    models = _build_models(data, order)
    header = _pack_header(total_length, order, models)

    # Debug: print the size of the models and header
    symbol_count = sum(len(m) for m in models.values())
    print(f"Order: {order}, contexts: {len(models)}, header size: {len(header) / 1024:.2f} KB")
    print(f"Total model size: {symbol_count} symbols")

    # table[ctx][symbol] = (frequency, cumulative frequency of the symbols below symbol)
    table = {}
    for ctx, model in models.items():
        running, entries = 0, {}
        for symbol in sorted(model):
            entries[symbol] = (model[symbol], running)
            running += model[symbol]
        table[ctx] = entries

    # rANS encodes in reverse so that the decoder produces symbols in order.
    # Bytes are emitted in reverse order too and flipped at the end.
    state = _RANS_L
    emitted = bytearray()
    x_max_base = (_RANS_L >> _SCALE_BITS) << 8
    progress_step = max(1, total_length // 100)  # redraw roughly once per percent
    next_update = 0

    for done, i in enumerate(range(total_length - 1, -1, -1)):
        if done >= next_update:
            next_update = done + progress_step
            percent = done * 100 // total_length
            filled = percent // 2
            print(f"\rEncoding: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)

        symbol = data[i]
        # Context = up to `order` preceding bytes; a shorter slice at the start of the
        # data equals the zero-padded context used when the models were built.
        ctx = int.from_bytes(data[max(0, i - order):i], "big")
        frequency, cumulative = table[ctx][symbol]
        threshold = x_max_base * frequency
        while state >= threshold:
            emitted.append(state & 0xFF)
            state >>= 8
        state = ((state // frequency) << _SCALE_BITS) + state % frequency + cumulative

    if total_length > 0:
        print(f"\rEncoding: [{'#' * 50}] 100%")

    return bytes(header) + state.to_bytes(4, "little") + bytes(reversed(emitted))

def ans_decode(encoded):
    """Decode an ``encode`` result. Raises ValueError for invalid/truncated input."""
    if not isinstance(encoded, (bytes, bytearray, memoryview)):
        raise TypeError("encoded data must be bytes-like")
    encoded = bytes(encoded)
    length, order, models, offset = _unpack_header(encoded)
    if (length == 0) != (len(models) == 0):
        raise ValueError("invalid frequency table")

    # Per-context tables: symbols (ascending), the cumulative start of each symbol's
    # slot range, and its frequency. A slot is mapped back to a symbol with bisect,
    # which keeps memory small even when many contexts occur.
    tables = {}
    for ctx, model in models.items():
        symbols = sorted(model)
        starts, running = [], 0
        for symbol in symbols:
            starts.append(running)
            running += model[symbol]
        tables[ctx] = (symbols, starts, [model[symbol] for symbol in symbols])

    if offset + 4 > len(encoded):
        raise ValueError("invalid or truncated ANS data")
    state = int.from_bytes(encoded[offset:offset + 4], "little")
    offset += 4
    if state < _RANS_L:
        raise ValueError("invalid ANS state")

    mask = (1 << (8 * order)) - 1
    ctx = 0
    output = bytearray()
    progress_step = max(1, length // 100)
    next_update = 0
    try:
        for i in range(length):
            if i >= next_update:
                next_update = i + progress_step
                percent = i * 100 // length
                filled = percent // 2
                print(f"\rDecoding: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)

            slot = state & (_SCALE - 1)
            symbols, starts, frequencies = tables[ctx]
            k = bisect_right(starts, slot) - 1
            symbol = symbols[k]
            state = frequencies[k] * (state >> _SCALE_BITS) + slot - starts[k]
            while state < _RANS_L:
                state = (state << 8) | encoded[offset]
                offset += 1
            output.append(symbol)
            ctx = ((ctx << 8) | symbol) & mask
    except (IndexError, KeyError) as error:
        raise ValueError("truncated or corrupt ANS data") from error

    if length > 0:
        print(f"\rDecoding: [{'#' * 50}] 100%")

    if offset != len(encoded) or state != _RANS_L:
        raise ValueError("invalid ANS data")
    return bytes(output)

def main():
    # Read the input text file
    input_data = read_unsigned_byte_array(INPUT_FILE)
    print(f"ANS1, read {len(input_data) // (1024 * 1024)} MB from {INPUT_FILE}")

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
