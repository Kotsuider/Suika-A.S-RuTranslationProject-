"""Apply day-month order to the Suika A.S+ date displays after script insertion."""

import argparse
import re
import struct
from pathlib import Path

from bgi_tool import extract_strings


DSC_MAGIC = b"DSC FORMAT 1.00\0"
PROGRAM_NAME = b"iconmngr._bp"
# The pause renderer loads the month (0xe4) before the day (0xe8).
PAUSE_DATE_READS = bytes.fromhex(
    "04 2c 00 02 14 fb 00 00 01 e4 00 20 08 02 09 02"
    " 04 28 00 02 14 fb 00 00 01 e8 00 20 08 02 09 02"
)
PAUSE_DAY_FIRST = bytes.fromhex(
    "04 2c 00 02 14 fb 00 00 01 e8 00 20 08 02 09 02"
    " 04 28 00 02 14 fb 00 00 01 e4 00 20 08 02 09 02"
)


def unpack_dsc(data: bytes) -> bytes:
    """Decode the canonical Huffman stream and expand its LZ references."""
    if not data.startswith(DSC_MAGIC):
        return data
    if len(data) < 0x220:
        raise ValueError("Incomplete DSC header or Huffman table")
    key, size, symbol_count = struct.unpack_from("<III", data, 16)
    lengths = []
    for symbol, encoded in enumerate(data[0x20:0x220]):
        key = (key * 22695477) & 0xFFFFFFFF
        length = (encoded - (key >> 16)) & 0xFF
        key = (key + 1) & 0xFFFFFFFF
        if length:
            lengths.append((length, symbol))

    codes = {}
    code = previous_length = 0
    for length, symbol in sorted(lengths):
        code <<= length - previous_length
        if code >= 1 << length:
            raise ValueError("Invalid DSC Huffman table")
        codes[length, code] = symbol
        code += 1
        previous_length = length

    bits = ((byte >> shift) & 1 for byte in data[0x220:] for shift in range(7, -1, -1))
    output = bytearray()
    try:
        for _ in range(symbol_count):
            code = 0
            for length in range(1, previous_length + 1):
                code = code * 2 + next(bits)
                if (length, code) in codes:
                    symbol = codes[length, code]
                    break
            else:
                raise ValueError("Invalid DSC symbol")
            if symbol < 256:
                output.append(symbol)
                continue

            distance = 0
            for _ in range(12):
                distance = distance * 2 + next(bits)
            distance += 2
            if distance > len(output):
                raise ValueError("Invalid DSC back reference")
            for _ in range(symbol - 256 + 2):
                output.append(output[-distance])
    except StopIteration as error:
        raise ValueError("Truncated DSC bit stream") from error
    if len(output) != size:
        raise ValueError(f"Invalid DSC size: expected {size}, got {len(output)}")
    return bytes(output)


def read_pause_program(archive: bytes) -> bytes:
    signature, count = struct.unpack_from("<12sI", archive)
    if signature != b"PackFile    ":
        raise ValueError("Expected a PackFile sysprg.arc")
    content_start = 16 + count * 32
    for index in range(count):
        name, offset, size = struct.unpack_from("<16sII", archive, 16 + index * 32)
        if name.rstrip(b"\0") == PROGRAM_NAME:
            offset += content_start
            if offset + size > len(archive):
                raise ValueError("Truncated iconmngr._bp in sysprg.arc")
            return unpack_dsc(archive[offset:offset + size])
    raise ValueError("iconmngr._bp is missing from sysprg.arc")


def patch_pause_date(program: bytes) -> bytes:
    if program.count(PAUSE_DATE_READS) == 1 and PAUSE_DAY_FIRST not in program:
        return program.replace(PAUSE_DATE_READS, PAUSE_DAY_FIRST, 1)
    if program.count(PAUSE_DAY_FIRST) == 1 and PAUSE_DATE_READS not in program:
        return program
    raise ValueError("Cannot locate the pause date renderer in iconmngr._bp")


def patch_eyecatch(data: bytes) -> tuple[bytes, int]:
    strings, _, _, fmt = extract_strings(data)
    if fmt != "v1_noheader":
        raise ValueError("Unexpected eyecatch script format")

    updated = bytearray(data)
    date_sprites = {}
    dates = 0
    for ref in sorted(strings, key=lambda item: item.operand_offset):
        name = data[ref.text_offset:data.index(0, ref.text_offset)]
        if not re.fullmatch(rb"eye_(?:[0-9.]|[a-z]+day)", name):
            continue

        operand = ref.operand_offset
        push, slot, string, _, zero_push, zero, x_push, x = struct.unpack_from("<8i", data, operand - 12)
        if (push, string, zero_push, zero, x_push) != (0, 3, 0, 0, 0) or slot in date_sprites:
            raise ValueError(f"Unexpected eyecatch sprite at 0x{operand:X}")
        sign = -1 if struct.unpack_from("<3i", data, operand + 20) == (0, -1, 0x22) else 1
        y_offset = operand + 20 + (12 if sign == -1 else 0)
        y_push, y = struct.unpack_from("<2i", data, y_offset)
        # The Y argument remains encoded as a positive literal times -1.
        expected_y = 108 if slot == 4 else 132
        args = struct.unpack_from("<30i", data, y_offset)
        if (y_push, y) != (0, expected_y) or args[2:5] != (0, -1, 0x22) or args[-3:] != (0x3F, 16, 0x300):
            raise ValueError(f"Unexpected eyecatch coordinates at 0x{operand:X}")
        date_sprites[slot] = (name, operand + 16, x * sign, sign)
        if slot != 4:
            continue

        has_tens = 2 in date_sprites
        expected_slots = [0, 1, 2, 3, 4] if has_tens else [0, 1, 3, 4]
        if list(date_sprites) != expected_slots or date_sprites[1][0] != b"eye_.":
            raise ValueError(f"Unexpected eyecatch date layout at 0x{operand:X}")

        original_x = {0: -160, 1: -64, 2: -40, 3: 32, 4: 136}
        # A two-digit day needs room before the dot. Leave the weekday in place.
        day_first_x = {0: 32, 1: 8 if has_tens else -64, 2: -160, 3: -88 if has_tens else -160, 4: 136}
        current = {slot: coord for slot, (_, _, coord, _) in date_sprites.items()}
        if current not in ({slot: original_x[slot] for slot in expected_slots},
                           {slot: day_first_x[slot] for slot in expected_slots}):
            raise ValueError(f"Unrecognized eyecatch positions at 0x{operand:X}")
        for slot, (_, offset, _, sign) in date_sprites.items():
            struct.pack_into("<i", updated, offset, day_first_x[slot] * sign)
        date_sprites.clear()
        dates += 1

    if dates == 0 or date_sprites:
        raise ValueError("No complete eyecatch date table")
    return bytes(updated), dates


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("patch_dir", type=Path)
    parser.add_argument("sysprg", type=Path)
    args = parser.parse_args()

    try:
        eyecatch_path = args.patch_dir / "eyecatch"
        eyecatch, dates = patch_eyecatch(eyecatch_path.read_bytes())
        pause_program = patch_pause_date(read_pause_program(args.sysprg.read_bytes()))
    except (OSError, ValueError, struct.error) as error:
        parser.exit(1, f"Date patch failed: {error}\n")

    eyecatch_path.write_bytes(eyecatch)
    (args.patch_dir / PROGRAM_NAME.decode("ascii")).write_bytes(pause_program)
    print(f"Applied day-month order to {dates} eyecatches and the pause date.")


if __name__ == "__main__":
    main()
