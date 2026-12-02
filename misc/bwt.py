BLOCK_LENGTH = 1024


def bwt_encode(text):
    """Encode a fixed-size text block as (last_column, original_row)."""
    if len(text) != BLOCK_LENGTH:
        raise ValueError(f"text must be exactly {BLOCK_LENGTH} characters long")

    order = sorted(range(BLOCK_LENGTH), key=lambda i: text[i:] + text[:i])
    last_column = "".join(text[(i - 1) % BLOCK_LENGTH] for i in order)
    return last_column, order.index(0)

def bwt_decode(last_column, original_row):
	"""Decode a block produced by bwt_encode()."""
	if len(last_column) != BLOCK_LENGTH:
		raise ValueError(f"last_column must be exactly {BLOCK_LENGTH} characters long")
	if not isinstance(original_row, int) or not 0 <= original_row < BLOCK_LENGTH:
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
	for _ in range(BLOCK_LENGTH):
		char = last_column[row]
		result.append(char)
		row = first_row[char] + occurrence[row]
	return "".join(reversed(result))

def main():
    # Example usage
    text = "bagtnana" * (BLOCK_LENGTH // 8)  # Create a block of length BLOCK_LENGTH
    print(f"Text size: {len(text)}")
    last_column, original_row = bwt_encode(text)
    print(f"Encoded: {last_column}, Original Row: {original_row}")

    decoded_text = bwt_decode(last_column, original_row)
    print(f"Decoded: {decoded_text}")

if __name__ == "__main__":
    main()
