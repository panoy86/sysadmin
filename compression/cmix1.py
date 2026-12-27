import time
import math
from array import array
from operator import mul
import helper_functions as hf # pyright: ignore[reportMissingImports]


INPUT_FILE = "testdata2.txt"    # 2878 KB - txt
ENCODED_FILE = "testdata2.cmx"
DECODED_FILE = "testdata2.out"

#------------------------------------------------------------------------------
# A scaled-down cmix / PAQ-style compressor.
#
# The data is coded one BIT at a time. For every bit a set of models each gives a
# probability that the bit is 1, a two-layer neural mixer combines them, a chain of
# SSE/APM stages refines the result, and a binary arithmetic coder codes the bit.
#
#   Models (each one's output is stretch(p) = ln(p / (1 - p)) fed to the mixer):
#     * order 0, 1, 2, 3, 4 and 6 context models. A context is the previous k bytes plus the
#       bits of the current byte seen so far. It selects an adaptive probability counter whose
#       learning rate starts fast and slows down as it gains evidence (a hashed table with
#       a 16-bit check, so a collision resets the slot instead of polluting it).
#     * two word models: the current word, and the current word plus the previous word.
#     * a match model: finds the last place the previous 6 bytes occurred, predicts that the
#       next byte repeats, and learns how reliable that is for each match length.
#   Mixing:
#     * layer 1 has three mixers whose weight sets are chosen by (a) the partial byte,
#       (b) the previous byte and (c) the match state. Their weights are trained online by
#       gradient descent on coding cost.
#     * layer 2 mixes those three outputs with one more small mixer.
#   Refinement:
#     * two APM (adaptive probability map) stages, on the partial byte and on the previous byte,
#       are averaged with the mixer output.
#
# Not included, compared with the real cmix: the LSTM models, the hundreds of extra PAQ8
# models, the text dictionary preprocessing, and bit-history state machines. All arithmetic
# is integer, so the encoder and decoder stay in step.
#------------------------------------------------------------------------------
TABLE_BITS = 22                  # each hashed context table has 2**22 slots (32 MB each)
MIXER_LR = 6                     # layer 1 learning rate
MIXER2_LR = 2                    # layer 2 learning rate
APM_RATE = 7
MATCH_MIN = 6                    # bytes that must match before the match model predicts
MATCH_BITS = 22                  # match model hash table size
# Counter adaptation limits (higher = slower, more stationary): order 0, then the hashed models
LIMIT_ORDER0 = 1023
LIMITS = (255, 255, 127, 127, 127, 255, 255)

M64 = (1 << 64) - 1
SHIFT = 64 - TABLE_BITS
INIT = 1 << 31                   # counter: probability 0.5, count 0 (p in bits 10..31, n in bits 0..9)
CHECK_MASK = 0xFFFF << 48        # the slot check lives in the top 16 bits

# Logistic helper tables: stretch(p) = ln(p/(1-p)) and its inverse squash, 12-bit probabilities,
# stretch domain scaled by 256 and clipped to +-2047
SQUASH = []
for _i in range(4096):
    SQUASH.append(min(4095, max(1, int(4096 / (1 + math.exp(-(_i - 2048) / 256.0))))))
STRETCH = []
for _p in range(4096):
    STRETCH.append(max(-2047, min(2047, round(256 * math.log((_p + 0.5) / (4095.5 - _p))))))
# Counter learning rate: 1 / (n + 1.6) in 16-bit fixed point
RATE = [int(65536 / (_n + 1.6)) for _n in range(1024)]


def _mix(value: int, salt: int) -> int:
    '''Scrambles a context (an integer) into a 64-bit hash.'''
    h = ((value + 1) * 0x9E3779B97F4A7C15 + salt * 0xC2B2AE3D27D4EB4F) & M64
    h ^= h >> 29
    h = (h * 0xBF58476D1CE4E5B9) & M64
    h ^= h >> 32
    return h


def _counter_update(v: int, y: int, limit: int) -> int:
    '''Moves a packed counter toward the bit y; its rate falls as the count n grows.'''
    n = v & 1023
    p = (v >> 10) & 0x3FFFFF
    p += (((y << 22) - p) * RATE[n]) >> 16
    return (v & CHECK_MASK) | (p << 10) | (n + 1 if n < limit else n)


class _APM:
    '''Adaptive probability map (SSE): refines a probability given a small context.'''

    def __init__(self, contexts: int) -> None:
        row = [SQUASH[min(4095, (j - 16) * 128 + 2048)] * 16 for j in range(33)]
        self.t = row * contexts
        self.idx = 0

    def refine(self, pr: int, context: int) -> int:
        s = STRETCH[pr] + 2048
        weight = s & 127
        idx = (s >> 7) + context * 33
        self.idx = idx
        t = self.t
        return (t[idx] * (128 - weight) + t[idx + 1] * weight) >> 11

    def update(self, y: int) -> None:
        g = (y << 16) + (y << APM_RATE) - y - y
        t = self.t
        idx = self.idx
        t[idx] += (g - t[idx]) >> APM_RATE
        t[idx + 1] += (g - t[idx + 1]) >> APM_RATE


class _Predictor:
    '''Predicts the next bit. predict() gives P(bit = 1) in 1..4095, update(bit) learns it.'''

    NUM_HASHED = 7                              # o1 o2 o3 o4 o6 word word+previous-word
    NUM_INPUTS = 1 + NUM_HASHED + 2 + 1         # order 0, hashed models, match (2), bias

    def __init__(self) -> None:
        size = 1 << TABLE_BITS
        self.tables = [array('Q', [INIT]) * size for _ in range(self.NUM_HASHED)]
        self.order0 = [INIT] * 256
        self.hashes = [0] * self.NUM_HASHED

        # Match model
        self.match_table = array('I', [0]) * (1 << MATCH_BITS)
        self.match_counters = [INIT] * 64
        self.match_length = 0
        self.match_ptr = 0
        self.predicted_byte = 0
        self.match_counter_index = -1

        # Mixers: three layer-1 weight banks and one layer-2 bank
        n_in = self.NUM_INPUTS
        self.w1 = [[[1 << 14] * n_in for _ in range(256)],
                   [[1 << 14] * n_in for _ in range(256)],
                   [[1 << 14] * n_in for _ in range(136)]]
        self.w2 = [[65536 // 3] * 3 for _ in range(256)]
        self.apm1 = _APM(256)
        self.apm2 = _APM(65536)

        # Byte / bit state
        self.buf = bytearray()
        self.c0 = 1                              # bits of the current byte so far, with a leading 1
        self.bitpos = 0
        self.c8 = 0                              # the last 8 bytes as one integer
        self.word = 0
        self.prev_word = 0

        # Per-bit scratch, shared between predict() and update()
        self.x = [0] * n_in
        self.x[-1] = 256                         # bias input
        self.slots = [0] * self.NUM_HASHED
        self.values = [0] * self.NUM_HASHED
        self.sels = (0, 0, 0)
        self.st1 = [0, 0, 0]
        self.pr1 = [0, 0, 0]
        self.p2 = 2048
        self._set_contexts()

    def _set_contexts(self) -> None:
        '''Recomputes the per-byte context hashes after a byte was completed.'''
        c8 = self.c8
        word = self.word
        h = self.hashes
        h[0] = _mix(c8 & 0xFF, 1)
        h[1] = _mix(c8 & 0xFFFF, 2)
        h[2] = _mix(c8 & 0xFFFFFF, 3)
        h[3] = _mix(c8 & 0xFFFFFFFF, 4)
        h[4] = _mix(c8 & 0xFFFFFFFFFFFF, 5)
        h[5] = _mix((word << 8) | (0 if word else c8 & 0xFF), 6)
        h[6] = _mix((word << 32) | self.prev_word, 7)

    def _end_byte(self, c: int) -> None:
        buf = self.buf
        buf.append(c)
        self.c8 = ((self.c8 << 8) | c) & M64

        # Word state: letters extend the current word, anything else ends it
        if 65 <= c <= 90 or 97 <= c <= 122:
            self.word = ((self.word + (c | 32) + 1) * 0x3D4D51CB) & 0xFFFFFFFF
        elif self.word:
            self.prev_word = self.word
            self.word = 0
        self._set_contexts()

        # Match model: extend the current match or look for a new one
        length = len(buf)
        if self.match_length and buf[self.match_ptr] == c:
            if self.match_length < 65535:
                self.match_length += 1
            self.match_ptr += 1
        else:
            self.match_length = 0
        if length >= MATCH_MIN:
            key = ((self.c8 & 0xFFFFFFFFFFFF) * 0x9E3779B97F4A7C15 & M64) >> (64 - MATCH_BITS)
            if not self.match_length:
                candidate = self.match_table[key]
                if candidate:
                    n = 0
                    while n < 32 and candidate - 1 - n >= 0 and buf[candidate - 1 - n] == buf[length - 1 - n]:
                        n += 1
                    if n >= MATCH_MIN:
                        self.match_length = n
                        self.match_ptr = candidate
            self.match_table[key] = length
        self.predicted_byte = buf[self.match_ptr] if self.match_length else 0

    def predict(self) -> int:
        c0 = self.c0
        bitpos = self.bitpos
        x = self.x
        offset = c0 * 0x9E3779B97F4A7C15

        # Order 0
        x[0] = STRETCH[(self.order0[c0] >> 20) & 0xFFF]

        # Hashed context models
        i = 1
        slot_index = 0
        for table, h in zip(self.tables, self.hashes):
            hh = (h + offset) & M64
            idx = hh >> SHIFT
            check = hh & 0xFFFF
            v = table[idx]
            if (v >> 48) != check:
                v = (check << 48) | INIT            # a different context owns this slot: start over
            self.slots[slot_index] = idx
            self.values[slot_index] = v
            x[i] = STRETCH[(v >> 20) & 0xFFF] if v & 1023 else 0
            i += 1
            slot_index += 1

        # Match model
        length = self.match_length
        if length and ((self.predicted_byte | 256) >> (8 - bitpos)) == c0:
            expected = (self.predicted_byte >> (7 - bitpos)) & 1
            bucket = length if length < 16 else 16 + min((length - 16) >> 3, 15)
            mi = bucket * 2 + expected
            self.match_counter_index = mi
            x[8] = STRETCH[(self.match_counters[mi] >> 20) & 0xFFF]
            x[9] = (expected * 2 - 1) * min(length, 32) * 32
            match_state = 1 + min(length, 15)
        else:
            self.match_counter_index = -1
            x[8] = x[9] = 0
            match_state = 0

        # Layer 1: three mixers, each with a weight set chosen by its own context
        sels = (c0, self.c8 & 0xFF, match_state * 8 + bitpos)
        self.sels = sels
        st1 = self.st1
        pr1 = self.pr1
        for k in range(3):
            d = sum(map(mul, self.w1[k][sels[k]], x)) >> 16
            d = 2047 if d > 2047 else -2047 if d < -2047 else d
            st1[k] = d
            pr1[k] = SQUASH[d + 2048]

        # Layer 2
        d = sum(map(mul, self.w2[c0], st1)) >> 16
        d = 2047 if d > 2047 else -2047 if d < -2047 else d
        p2 = SQUASH[d + 2048]
        self.p2 = p2

        # APM refinement
        a1 = self.apm1.refine(p2, c0)
        a2 = self.apm2.refine(p2, c0 | ((self.c8 & 0xFF) << 8))
        p = (p2 + a1 + 2 * a2 + 2) >> 2
        return 1 if p < 1 else 4095 if p > 4095 else p

    def update(self, y: int) -> None:
        c0 = self.c0

        # Counters
        order0 = self.order0
        order0[c0] = _counter_update(order0[c0], y, LIMIT_ORDER0)
        for table, idx, v, limit in zip(self.tables, self.slots, self.values, LIMITS):
            table[idx] = _counter_update(v, y, limit)
        mi = self.match_counter_index
        if mi >= 0:
            self.match_counters[mi] = _counter_update(self.match_counters[mi], y, 255)

        # Mixers: gradient step on the coding cost
        x = self.x
        target = y << 12
        st1 = self.st1
        for k in range(3):
            bank = self.w1[k]
            sel = self.sels[k]
            err = (target - self.pr1[k]) * MIXER_LR
            bank[sel] = [w + ((xi * err + 0x8000) >> 16) for w, xi in zip(bank[sel], x)]
        err = (target - self.p2) * MIXER2_LR
        self.w2[c0] = [w + ((si * err + 0x8000) >> 16) for w, si in zip(self.w2[c0], st1)]
        self.apm1.update(y)
        self.apm2.update(y)

        # Advance to the next bit, or to the next byte
        self.c0 = (c0 << 1) | y
        self.bitpos += 1
        if self.bitpos == 8:
            self._end_byte(self.c0 & 0xFF)
            self.c0 = 1
            self.bitpos = 0


class _BinaryEncoder:
    '''Carry-less binary arithmetic coder; probabilities are 12 bit.'''

    def __init__(self) -> None:
        self.x1 = 0
        self.x2 = 0xFFFFFFFF
        self.out = bytearray()

    def encode(self, bit: int, p1: int) -> None:
        xmid = self.x1 + ((self.x2 - self.x1) >> 12) * p1
        if bit:
            self.x2 = xmid
        else:
            self.x1 = xmid + 1
        while ((self.x1 ^ self.x2) & 0xFF000000) == 0:
            self.out.append(self.x2 >> 24)
            self.x1 = (self.x1 << 8) & 0xFFFFFFFF
            self.x2 = ((self.x2 << 8) & 0xFFFFFFFF) | 255

    def finish(self) -> bytearray:
        self.out.extend(self.x1.to_bytes(4, "big"))
        return self.out


class _BinaryDecoder:
    def __init__(self, data: bytes, pos: int) -> None:
        self.data = data
        self.pos = pos
        self.x1 = 0
        self.x2 = 0xFFFFFFFF
        self.x = 0
        for _ in range(4):
            self.x = (self.x << 8) | self._next()

    def _next(self) -> int:
        byte = self.data[self.pos] if self.pos < len(self.data) else 0
        self.pos += 1
        return byte

    def decode(self, p1: int) -> int:
        xmid = self.x1 + ((self.x2 - self.x1) >> 12) * p1
        if self.x <= xmid:
            bit = 1
            self.x2 = xmid
        else:
            bit = 0
            self.x1 = xmid + 1
        while ((self.x1 ^ self.x2) & 0xFF000000) == 0:
            self.x1 = (self.x1 << 8) & 0xFFFFFFFF
            self.x2 = ((self.x2 << 8) & 0xFFFFFFFF) | 255
            self.x = ((self.x << 8) & 0xFFFFFFFF) | self._next()
        return bit


def _write_varint(value: int) -> bytearray:
    out = bytearray()
    while value >= 0x80:
        out.append((value & 0x7F) | 0x80)
        value >>= 7
    out.append(value)
    return out


def cmix_encode(data: bytes) -> bytearray:
    '''
    Compresses a byte stream. Stream layout: the input length as a varint, then the
    arithmetic coded bits.
    '''
    data = bytes(data)
    out = _write_varint(len(data))
    if not data:
        return out

    encoder = _BinaryEncoder()
    predictor = _Predictor()
    total = len(data)
    next_report = 0
    for i, byte in enumerate(data):
        if i >= next_report:
            hf.print_progress("Encoding", i, total)
            next_report = i + max(1, total // 100)
        for shift in range(7, -1, -1):
            bit = (byte >> shift) & 1
            encoder.encode(bit, predictor.predict())
            predictor.update(bit)
    hf.print_progress("Encoding", total, total)
    out += encoder.finish()
    return out


def cmix_decode(data: bytes) -> bytearray:
    '''
    Decompresses a stream produced by cmix_encode.
    Raises ValueError if the header is invalid.
    '''
    data = bytes(data)
    pos = 0
    length = 0
    shift = 0
    while True:
        if pos >= len(data):
            raise ValueError("truncated header")
        byte = data[pos]
        pos += 1
        length |= (byte & 0x7F) << shift
        shift += 7
        if not byte & 0x80:
            break

    out = bytearray()
    if length == 0:
        return out

    decoder = _BinaryDecoder(data, pos)
    predictor = _Predictor()
    next_report = 0
    for i in range(length):
        if i >= next_report:
            hf.print_progress("Decoding", i, length)
            next_report = i + max(1, length // 100)
        byte = 0
        for _ in range(8):
            bit = decoder.decode(predictor.predict())
            predictor.update(bit)
            byte = (byte << 1) | bit
        out.append(byte)
    hf.print_progress("Decoding", length, length)
    return out


#------------------------------------------------------------------------------
# Main
#------------------------------------------------------------------------------
def main():
    input_data = hf.read_unsigned_byte_array(INPUT_FILE)
    print(f"CMIX1, read {len(input_data)/1024:.0f} KB from the input file {INPUT_FILE}")

    start_time = time.perf_counter()
    encoded_data = cmix_encode(input_data)
    elapsed = time.perf_counter() - start_time
    print(f"Encoding took {elapsed:.2f} seconds ({len(input_data) / 1024 / max(elapsed, 1e-9):.1f} KB/s)")
    print(f"Compression ratio: {len(encoded_data) / max(1, len(input_data)):.2%} with size {len(encoded_data) / 1024:.2f} KB")
    hf.write_unsigned_byte_array(ENCODED_FILE, encoded_data)

    start_time = time.perf_counter()
    decoded_data = cmix_decode(encoded_data)
    print(f"Decoding took {time.perf_counter() - start_time:.2f} seconds")
    hf.write_unsigned_byte_array(DECODED_FILE, decoded_data)
    print("Round trip OK" if decoded_data == input_data else "Round trip FAILED")

if __name__ == "__main__":
    main()
