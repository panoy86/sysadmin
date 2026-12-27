
import time

# Global constants and variables
INPUT_FILE_PATH = "testdata2.mtf"
ENCODED_FILE_PATH = "testdata2.dmc1"
DECODED_FILE_PATH = "testdata2.out"

#------------------------------------------------------------------------------
# Utility functions for reading and writing unsigned byte arrays
# Provides functions to read and write byte arrays from/to files safely.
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
    filled = percent // 2
    print(f"\r{label}: [{'#' * filled}{'-' * (50 - filled)}] {percent}%", end="", flush=True)
    return percent

#------------------------------------------------------------------------------
# DMC (Dynamic Markov Compression), byte level, with a range coder.
#
# The model is a finite-state machine that is grown while the data is coded. Each state
# stands for a context and holds the counts of the bytes seen from it, with the state each
# byte leads to. The machine starts as an order-1 model (one state per previous byte).
# When a transition is used often and its target state is also reached from many other
# places, the target is cloned, so the clone only sees the traffic of this path. That makes
# the contexts longer exactly where the data rewards it.
#
# Sparse transition tables: a state stores only the bytes that have followed it, in a
# small dict {byte: [count, next_state]}, not a 256-entry row.
#
# Adaptive and headerless: the encoder and decoder both start from the same empty machine
# and apply the same updates, so nothing is stored in front of the data (no order, length
# or frequency tables). The end of the data is marked by an end-of-data symbol (256) coded
# like any other symbol.
#
# Coding a byte: if its state has seen it, it is coded from the state's counts. Otherwise
# an escape is coded (PPMC style: escape count = number of distinct bytes in the state) and
# the byte is coded from an adaptive order-0 model over all 257 symbols, excluding the bytes
# the state already ruled out.
#------------------------------------------------------------------------------

CLONE_MIN_COUNT = 8              # a transition must have been used this often to clone its target
CLONE_MIN_OTHER = 8              # and the target must have been entered this often from elsewhere
MAX_STATE_TOTAL = 1 << 12        # halve a state's counts above this (keeps totals small, adapts)
MAX_ORDER0_TOTAL = 1 << 13       # same for the order-0 fallback model
MAX_STATES = 1 << 19             # when the machine grows past this it is reset (bounds memory)

EOF_SYMBOL = 256                 # end-of-data marker, the 257th symbol of the alphabet

# Range coder (carry propagation as in LZMA): 32-bit range, 64-bit low
_TOP = 1 << 24
_MASK32 = 0xFFFFFFFF


class _RangeEncoder:
    def __init__(self) -> None:
        self.low = 0
        self.range = _MASK32
        self.cache = 0
        self.cache_size = 1
        self.out = bytearray()

    def _shift_low(self) -> None:
        low = self.low
        if low < 0xFF000000 or low > _MASK32:
            carry = low >> 32
            out = self.out
            out.append((self.cache + carry) & 0xFF)
            for _ in range(self.cache_size - 1):
                out.append((0xFF + carry) & 0xFF)
            self.cache_size = 0
            self.cache = (low >> 24) & 0xFF
        self.cache_size += 1
        self.low = (low & 0x00FFFFFF) << 8

    def encode(self, cum: int, freq: int, total: int) -> None:
        '''Narrows the range to the slice [cum, cum + freq) out of total (total < 2**16).'''
        r = self.range // total
        self.low += r * cum
        self.range = r * freq
        while self.range < _TOP:
            self.range = (self.range << 8) & _MASK32
            self._shift_low()

    def finish(self) -> bytearray:
        for _ in range(5):
            self._shift_low()
        # The first byte is always 0 (the initial cache); the decoder knows that, so drop it
        return self.out[1:]


class _RangeDecoder:
    def __init__(self, data: bytes) -> None:
        self.data = data
        self.pos = 0
        self.range = _MASK32
        self.code = 0
        for _ in range(4):
            self.code = (self.code << 8) | self._next()
        self.r = 1

    def _next(self) -> int:
        pos = self.pos
        self.pos = pos + 1
        if pos >= len(self.data):
            raise ValueError("truncated DMC data")
        return self.data[pos]

    def get_freq(self, total: int) -> int:
        '''Returns the cumulative count the next symbol falls on, out of total.'''
        self.r = self.range // total
        value = self.code // self.r
        return value if value < total else total - 1

    def consume(self, cum: int, freq: int) -> None:
        '''Removes the decoded slice [cum, cum + freq) (call after get_freq).'''
        self.code -= self.r * cum
        self.range = self.r * freq
        while self.range < _TOP:
            self.code = ((self.code << 8) | self._next()) & _MASK32
            self.range = (self.range << 8) & _MASK32


class _Model:
    '''The adaptive DMC machine plus the order-0 fallback, shared by encoder and decoder.'''

    def __init__(self) -> None:
        self.order0 = [1] * (EOF_SYMBOL + 1)
        self.order0_total = EOF_SYMBOL + 1
        self.reset_states(0)

    def reset_states(self, current: int) -> None:
        # State i (0..255) is the order-1 state "previous byte was i"; each is [total, {byte: [count, next]}]
        self.states = [[0, {}] for _ in range(256)]
        self.current = current

    def update(self, symbol: int) -> None:
        '''Records that symbol was seen in the current state, clones if worthwhile, and moves on.'''
        states = self.states
        node = states[self.current]
        transitions = node[1]
        entry = transitions.get(symbol)
        if entry is None:
            entry = transitions[symbol] = [1, symbol]    # new transitions go to the order-1 state
        else:
            entry[0] += 1
        node[0] += 1
        if node[0] > MAX_STATE_TOTAL:
            total = 0
            for entry2 in transitions.values():
                entry2[0] = (entry2[0] + 1) >> 1
                total += entry2[0]
            node[0] = total

        target = entry[1]
        used = entry[0]
        target_node = states[target]
        target_total = target_node[0]
        if (used >= CLONE_MIN_COUNT and target_total - used >= CLONE_MIN_OTHER
                and target != self.current):
            # Split the target's counts in proportion to how much of its traffic comes from here
            clone_trans = {}
            moved_total = 0
            target_trans = target_node[1]
            for sym2, entry2 in list(target_trans.items()):
                moved = entry2[0] * used // target_total
                if moved:
                    clone_trans[sym2] = [moved, entry2[1]]
                    moved_total += moved
                    if entry2[0] > moved:
                        entry2[0] -= moved
                    else:
                        del target_trans[sym2]
            if clone_trans:
                target_node[0] -= moved_total
                states.append([moved_total, clone_trans])
                target = len(states) - 1
                entry[1] = target

        self.current = target
        if len(states) > MAX_STATES:
            self.reset_states(symbol)

    def update_order0(self, symbol: int) -> None:
        order0 = self.order0
        order0[symbol] += 1
        self.order0_total += 1
        if self.order0_total > MAX_ORDER0_TOTAL:
            for i in range(len(order0)):
                order0[i] = (order0[i] + 1) >> 1
            self.order0_total = sum(order0)


def _encode_symbol(encoder: _RangeEncoder, model: _Model, symbol: int) -> None:
    total, transitions = model.states[model.current]
    excluded = None
    if transitions:
        distinct = len(transitions)
        grand = total + distinct
        entry = transitions.get(symbol)
        if entry is not None:
            cum = 0
            for sym2, entry2 in transitions.items():
                if sym2 == symbol:
                    break
                cum += entry2[0]
            encoder.encode(cum, entry[0], grand)
            return
        encoder.encode(total, distinct, grand)               # escape
        excluded = transitions
    order0 = model.order0
    total0 = model.order0_total
    cum = sum(order0[:symbol])
    if excluded:
        for sym2 in excluded:
            count = order0[sym2]
            total0 -= count
            if sym2 < symbol:
                cum -= count
    encoder.encode(cum, order0[symbol], total0)


def _decode_symbol(decoder: _RangeDecoder, model: _Model) -> int:
    total, transitions = model.states[model.current]
    excluded = None
    if transitions:
        distinct = len(transitions)
        grand = total + distinct
        target = decoder.get_freq(grand)
        if target >= total:
            decoder.consume(total, distinct)                 # escape
            excluded = transitions
        else:
            cum = 0
            for sym2, entry2 in transitions.items():
                if target < cum + entry2[0]:
                    decoder.consume(cum, entry2[0])
                    return sym2
                cum += entry2[0]
    order0 = model.order0
    total0 = model.order0_total
    if excluded:
        for sym2 in excluded:
            total0 -= order0[sym2]
    target = decoder.get_freq(total0)
    cum = 0
    for sym2 in range(EOF_SYMBOL + 1):
        if excluded and sym2 in excluded:
            continue
        count = order0[sym2]
        if target < cum + count:
            decoder.consume(cum, count)
            return sym2
        cum += count
    raise ValueError("corrupt DMC data")


def dmc_encode(data: bytes) -> bytearray:
    '''
    Compresses a byte stream with byte-level DMC and a range coder and returns the
    compressed bytes. The stream has no header: it is only the range coder output, ending
    with an end-of-data symbol.
    '''
    data = bytes(data)
    encoder = _RangeEncoder()
    model = _Model()
    total_bytes = len(data)
    next_report = 0

    for i, symbol in enumerate(data):
        if i >= next_report:
            percent = print_progress("Encoding", i, total_bytes)
            next_report = -(-(percent + 1) * total_bytes // 100)
        _encode_symbol(encoder, model, symbol)
        model.update(symbol)
        model.update_order0(symbol)

    _encode_symbol(encoder, model, EOF_SYMBOL)
    print_progress("Encoding", total_bytes, total_bytes)
    print()
    return encoder.finish()


def dmc_decode(data: bytes) -> bytearray:
    '''
    Decompresses a stream produced by dmc_encode and returns the original bytes.
    Raises ValueError if the stream is truncated or corrupt.
    '''
    data = bytes(data)
    decoder = _RangeDecoder(data)
    model = _Model()
    out = bytearray()
    total_bytes = len(data)
    next_report = 0

    while True:
        if decoder.pos >= next_report:
            percent = print_progress("Decoding", decoder.pos, total_bytes)
            next_report = -(-(percent + 1) * total_bytes // 100)
        symbol = _decode_symbol(decoder, model)
        if symbol == EOF_SYMBOL:
            break
        out.append(symbol)
        model.update(symbol)
        model.update_order0(symbol)

    print_progress("Decoding", total_bytes, total_bytes)
    print()
    return out


#------------------------------------------------------------------------------
# Main
#------------------------------------------------------------------------------

def main():
    input_data = read_unsigned_byte_array(INPUT_FILE_PATH)
    print(f"DMC1, read {len(input_data)/1024/1024:.2f} MB from {INPUT_FILE_PATH}")

    start_time = time.perf_counter()
    encoded_data = dmc_encode(input_data)
    elapsed_time = time.perf_counter() - start_time
    compression_ratio = len(encoded_data) / len(input_data) if input_data else 0
    print(f"DMC1 encoding took {elapsed_time:.2f} seconds")
    print(f"Compression ratio: {compression_ratio:.2%}, with encoded data size at {len(encoded_data)/1024:.2f} KB")
    write_unsigned_byte_array(ENCODED_FILE_PATH, encoded_data)

    start_time = time.perf_counter()
    output_data = dmc_decode(encoded_data)
    print(f"DMC1 decoding took {time.perf_counter() - start_time:.2f} seconds")
    write_unsigned_byte_array(DECODED_FILE_PATH, output_data)
    if input_data == output_data:
        print("Decoding successful, output matches the original input.")
    else:
        print("Decoding failed, output does not match the original input.")

if __name__ == "__main__":
    main()

'''
Results for testdata2:
txt: 20.69, 33.87%
rle: 15.71, 35.33%
bwt: 18.88, 36.15%
mtf: 16.31, 32.76%
'''