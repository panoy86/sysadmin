BLOCK_LENGTH = 10000 #10k
INPUT_FILE = "testdata1.txt"
OUTPUT_FILE = "testdata1.bwt"
DECODED_FILE = "testdata1.out" # Use for comparing original input file to ensure correctness after decoding


def bwt_encode(text):
    """Encode a text block (1..BLOCK_LENGTH chars) as (last_column, original_row)."""
    n = len(text)
    if not 0 < n <= BLOCK_LENGTH:
        raise ValueError(f"text must be between 1 and {BLOCK_LENGTH} characters long")

    order = sorted(range(n), key=lambda i: text[i:] + text[:i])
    last_column = "".join(text[(i - 1) % n] for i in order)
    return last_column, order.index(0)

def bwt_decode(last_column, original_row):
	"""Decode a block produced by bwt_encode()."""
	n = len(last_column)
	if not 0 < n <= BLOCK_LENGTH:
		raise ValueError(f"last_column must be between 1 and {BLOCK_LENGTH} characters long")
	if not isinstance(original_row, int) or not 0 <= original_row < n:
		raise ValueError("original_row must be an integer within the block")

	counts = {}
	occurrence = []
	for char in last_column:
		occurrence.append(counts.get(char, 0))
		counts[char] = counts.get(char, 0) + 1

	first_row = {}
	offset = 0
	for char in sorted(counts):
		first_row[char] = offset
		offset += counts[char]

	row = original_row
	result = []
	for _ in range(n):
		char = last_column[row]
		result.append(char)
		row = first_row[char] + occurrence[row]
	return "".join(reversed(result))

def print_progress(done, total, width=40):
    """Draw a one-line progress bar showing `done` of `total` blocks finished."""
    filled = width * done // total if total else width
    bar = "#" * filled + "-" * (width - filled)
    pct = 100 * done // total if total else 100
    print(f"\r[{bar}] {done}/{total} blocks ({pct}%)", end="", flush=True)

def main():
    # latin-1 maps 1 byte <-> 1 char, so any file round-trips safely
    with open(INPUT_FILE, "r", encoding="latin-1", newline="") as f:
        text = f.read()

    blocks = [text[i:i + BLOCK_LENGTH] for i in range(0, len(text), BLOCK_LENGTH)]
    print(f"Input size: {len(text)}, blocks: {len(blocks)}")

    results = []  # (original_row, last_column) per block
    for n, block in enumerate(blocks):
        print_progress(n, len(blocks))
        last_column, original_row = bwt_encode(block)
        results.append((original_row, last_column))
    print_progress(len(blocks), len(blocks))
    print()

    # Per block: 4-byte original_row, 4-byte block length, then the last column
    with open(OUTPUT_FILE, "wb") as f:
        for original_row, last_column in results:
            data = last_column.encode("latin-1")
            f.write(original_row.to_bytes(4, "little"))
            f.write(len(data).to_bytes(4, "little"))
            f.write(data)
    print(f"Wrote {OUTPUT_FILE}")

    # Decode the file to verify correctness
    with open(OUTPUT_FILE, "rb") as f:
        decoded_blocks = []
        while True:
            original_row_bytes = f.read(4)
            if not original_row_bytes:
                break
            original_row = int.from_bytes(original_row_bytes, "little")
            block_length = int.from_bytes(f.read(4), "little")
            last_column = f.read(block_length).decode("latin-1")
            decoded_blocks.append(bwt_decode(last_column, original_row))

    with open(DECODED_FILE, "w", encoding="latin-1", newline="") as f:
        f.write("".join(decoded_blocks))
    print(f"Wrote {DECODED_FILE}")
    print(f"Manually compare {INPUT_FILE} and {DECODED_FILE}")

if __name__ == "__main__":
    main()
