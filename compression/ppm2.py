
import helper_functions as hf # pyright: ignore[reportMissingImports]
import time

# Global constants and variables
INPUT_FILE_PATH = "testdata2.txt"
ENCODED_FILE_PATH = "testdata2.ppm2"
DECODED_FILE_PATH = "testdata2.out"

#------------------------------------------------------------------------------
# PPM (Prediction by Partial Matching) with PPMC escapes and symbol exclusion,
# driven by rANS (range Asymmetric Numeral Systems) instead of an arithmetic coder.
#------------------------------------------------------------------------------
from array import array

DEFAULT_MAX_ORDER = 6            # default context order (variable: 0..MAX_ORDER_LIMIT)
MAX_ORDER_LIMIT = 16

# When the counts in one context add up to more than this they are halved, which keeps
# totals small and lets the model adapt when the data changes style.
MAX_CONTEXT_TOTAL = 1 << 13

# rANS parameters. Every coded event is mapped onto a slot range out of 2**SCALE_BITS.
# The state lives in [RANS_L, 256 * RANS_L) and whole bytes are shifted in and out.
SCALE_BITS = 15
SCALE = 1 << SCALE_BITS
RANS_L = 1 << 23


def _write_varint(value: int) -> bytearray:
    out = bytearray()
    while value >= 0x80:
        out.append((value & 0x7F) | 0x80)
        value >>= 7
    out.append(value)
    return out


def _update(table: dict, history: bytes, symbol: int, lowest_order: int, top_order: int) -> None:
    '''
    Adds one occurrence of symbol to the contexts of orders lowest_order..top_order
    (update exclusion: orders below the one that predicted the symbol are left alone).
    Each context is a [total, {symbol: count}] pair and is created on first use.
    '''
    n = len(history)
    for k in range(lowest_order, top_order + 1):
        ctx = history[n - k:] if k else b""
        node = table.get(ctx)
        if node is None:
            table[ctx] = [1, {symbol: 1}]
            continue
        counts = node[1]
        counts[symbol] = counts.get(symbol, 0) + 1
        node[0] += 1
        if node[0] > MAX_CONTEXT_TOTAL:
            # Halve every count (never below 1, so symbols are not forgotten)
            total = 0
            for sym in counts:
                counts[sym] = (counts[sym] + 1) >> 1
                total += counts[sym]
            node[0] = total


def ppm_encode(data: bytes, max_order: int = DEFAULT_MAX_ORDER) -> bytearray:
    '''
    Compresses a byte stream with PPM + rANS and returns the compressed bytes.

    Pass 1 runs the PPM model forwards. For each byte it tries the longest context
    (up to max_order previous bytes) seen before and codes the byte from that context's
    counts; if the byte has not followed it, an escape is coded and the next shorter
    context is tried, excluding symbols already ruled out, down to order 0 and finally
    a flat 256-symbol alphabet. Escapes use PPMC (escape count = distinct symbols seen).
    Each coded event is recorded as (start slot, width) out of SCALE.

    Pass 2 feeds the recorded events to rANS in reverse, because rANS decodes in the
    opposite order to the one it encodes in, while the adaptive model has to be updated
    in file order.

    Stream layout: 1 byte max_order, the input length as a varint, the 4-byte final
    rANS state (little endian), then the rANS bytes.
    '''
    if not 0 <= max_order <= MAX_ORDER_LIMIT:
        raise ValueError(f"max_order must be between 0 and {MAX_ORDER_LIMIT}, got {max_order}")

    data = bytes(data)
    header = bytearray([max_order]) + _write_varint(len(data))
    if not data:
        return header

    total_bytes = len(data)
    table = {}                           # context bytes -> [total, {symbol: count}]
    starts = array("H")                  # slot where each coded event begins
    widths = array("H")                  # number of slots it covers
    next_report = 0

    # Pass 1: model forwards, record events
    for i, symbol in enumerate(data):
        if i >= next_report:
            hf.print_progress("Modelling", i, total_bytes)
            percent = i * 100 // total_bytes
            next_report = -(-(percent + 1) * total_bytes // 100)
        history = data[max(0, i - max_order):i]
        top = min(max_order, i)
        excluded = set()
        found = -1                       # order that predicted the symbol (-1: none)

        for k in range(top, -1, -1):
            node = table.get(history[len(history) - k:] if k else b"")
            if node is None:
                continue
            counts = node[1]
            if excluded:
                total = 0
                distinct = 0
                for sym, c in counts.items():
                    if sym not in excluded:
                        total += c
                        distinct += 1
            else:
                total = node[0]
                distinct = len(counts)
            if distinct == 0:
                continue                 # every symbol here is excluded: escape is certain

            # Counts (plus the escape) are mapped onto SCALE slots, giving each entry at
            # least one slot: entry j with cumulative count c starts at c*spare//T + j.
            grand = total + distinct
            spare = SCALE - (distinct + 1)
            if symbol in counts and symbol not in excluded:
                cum = 0
                j = 0
                for sym, c in counts.items():
                    if sym == symbol:
                        break
                    if sym not in excluded:
                        cum += c
                        j += 1
                start = cum * spare // grand + j
                end = (cum + counts[symbol]) * spare // grand + j + 1
                starts.append(start)
                widths.append(end - start)
                found = k
                break
            start = total * spare // grand + distinct          # escape is the last entry
            starts.append(start)
            widths.append(SCALE - start)
            excluded.update(counts)

        if found < 0:
            # Order -1: flat distribution over the symbols not yet excluded
            alive = 256 - len(excluded)
            j = symbol - sum(1 for e in excluded if e < symbol)
            start = j * SCALE // alive
            starts.append(start)
            widths.append((j + 1) * SCALE // alive - start)

        _update(table, history, symbol, max(found, 0), top)

    hf.print_progress("Modelling", total_bytes, total_bytes)   # prints its own newline when done
    del table

    # Pass 2: rANS-encode the events in reverse. Bytes come out in reverse order too.
    state = RANS_L
    emitted = bytearray()
    x_max_base = (RANS_L >> SCALE_BITS) << 8
    events = len(widths)
    next_report = events - 1
    for j in range(events - 1, -1, -1):
        if j <= next_report:
            hf.print_progress("Encoding ", events - 1 - j, events)
            percent = (events - 1 - j) * 100 // events
            next_report = events - 1 - (-(-(percent + 1) * events // 100))
        width = widths[j]
        threshold = x_max_base * width
        while state >= threshold:
            emitted.append(state & 0xFF)
            state >>= 8
        state = ((state // width) << SCALE_BITS) + state % width + starts[j]
    hf.print_progress("Encoding ", events, events)

    emitted.reverse()
    return header + state.to_bytes(4, "little") + emitted


def ppm_decode(data: bytes) -> bytearray:
    '''
    Decompresses a stream produced by ppm_encode and returns the original bytes.
    Raises ValueError if the stream is invalid or truncated.
    '''
    data = bytes(data)
    if not data:
        raise ValueError("empty input: missing PPM header")
    max_order = data[0]
    if max_order > MAX_ORDER_LIMIT:
        raise ValueError(f"invalid PPM header: max_order={max_order}")

    # Read the length varint
    pos = 1
    length = 0
    shift = 0
    while True:
        if pos >= len(data):
            raise ValueError("truncated PPM header")
        byte = data[pos]
        pos += 1
        length |= (byte & 0x7F) << shift
        shift += 7
        if not byte & 0x80:
            break

    out = bytearray()
    if length == 0:
        return out
    if pos + 4 > len(data):
        raise ValueError("truncated PPM data")
    state = int.from_bytes(data[pos:pos + 4], "little")
    pos += 4
    if state < RANS_L:
        raise ValueError("invalid rANS state")

    table = {}
    next_report = 0
    mask = SCALE - 1

    try:
        for i in range(length):
            if i >= next_report:
                hf.print_progress("Decoding ", i, length)
                percent = i * 100 // length
                next_report = -(-(percent + 1) * length // 100)
            history = bytes(out[max(0, i - max_order):])
            top = min(max_order, i)
            excluded = set()
            symbol = -1
            found = -1

            for k in range(top, -1, -1):
                node = table.get(history[len(history) - k:] if k else b"")
                if node is None:
                    continue
                counts = node[1]
                if excluded:
                    total = 0
                    distinct = 0
                    for sym, c in counts.items():
                        if sym not in excluded:
                            total += c
                            distinct += 1
                else:
                    total = node[0]
                    distinct = len(counts)
                if distinct == 0:
                    continue

                grand = total + distinct
                spare = SCALE - (distinct + 1)
                slot = state & mask
                esc_start = total * spare // grand + distinct
                if slot >= esc_start:
                    start, width = esc_start, SCALE - esc_start      # escape
                    excluded.update(counts)
                else:
                    cum = 0
                    j = 0
                    for sym, c in counts.items():
                        if sym in excluded:
                            continue
                        end = (cum + c) * spare // grand + j + 1
                        if slot < end:
                            start = cum * spare // grand + j
                            width = end - start
                            symbol = sym
                            break
                        cum += c
                        j += 1
                    found = k
                # Advance the rANS state past the decoded event
                state = width * (state >> SCALE_BITS) + slot - start
                while state < RANS_L:
                    state = (state << 8) | data[pos]
                    pos += 1
                if found >= 0:
                    break

            if symbol < 0:
                # Order -1: pick the j-th symbol that is not excluded
                alive = 256 - len(excluded)
                slot = state & mask
                j = ((slot + 1) * alive - 1) // SCALE
                start = j * SCALE // alive
                width = (j + 1) * SCALE // alive - start
                state = width * (state >> SCALE_BITS) + slot - start
                while state < RANS_L:
                    state = (state << 8) | data[pos]
                    pos += 1
                seen = 0
                for sym in range(256):
                    if sym in excluded:
                        continue
                    if seen == j:
                        symbol = sym
                        break
                    seen += 1

            out.append(symbol)
            _update(table, history, symbol, max(found, 0), top)
    except IndexError as error:
        raise ValueError("truncated PPM data") from error

    hf.print_progress("Decoding ", length, length)
    if pos != len(data) or state != RANS_L:
        raise ValueError("invalid PPM data")
    return out


#------------------------------------------------------------------------------
# Main
#------------------------------------------------------------------------------

def main():
    input_data = hf.read_unsigned_byte_array(INPUT_FILE_PATH)
    print(f"PPM2 (PPM + rANS, order {DEFAULT_MAX_ORDER}), read {len(input_data) / (1024 * 1024):.2f} MB from {INPUT_FILE_PATH}")

    start_time = time.perf_counter()
    encoded_data = ppm_encode(input_data)
    elapsed_time = time.perf_counter() - start_time
    compression_ratio = len(encoded_data) / len(input_data) if input_data else 0
    print(f"PPM2 encoding took {elapsed_time:.2f} seconds")
    print(f"Compression ratio: {compression_ratio:.2%}, with encoded data size at {len(encoded_data)/1024:.2f} KB")
    hf.write_unsigned_byte_array(ENCODED_FILE_PATH, encoded_data)

    start_time = time.perf_counter()
    output_data = ppm_decode(encoded_data)
    print(f"PPM2 decoding took {time.perf_counter() - start_time:.2f} seconds")
    hf.write_unsigned_byte_array(DECODED_FILE_PATH, output_data)
    if input_data == output_data:
        print("Decoding successful, output matches the original input.")
    else:
        print("Decoding failed, output does not match the original input.")

if __name__ == "__main__":
    main()

'''
Results for testdata2.txt:
order-5: 29.23, 25.44%
order-6: 31.96, 25.16%
'''