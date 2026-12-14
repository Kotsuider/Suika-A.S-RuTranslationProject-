"""Apply hand-tuned character transitions in the July 7 scenes."""

import argparse
import struct
from pathlib import Path


# Entrance, exit before black, expression change, and exit before Hiroshi's "Ah...".
HOSTESS_CALLS = {"40707_01": (0xA2C, 0x1204, 0x1434, 0x2104), "40707_02": (0x83C, 0x1014, 0x1244, 0x1F14)}
MIKO_SCENE = "40707_00"
MIKO_CALLS = (0x20EC, 0x2244)
FADE_MS = 160
CROSSFADE_MS = 220


def set_bust_duration(data: bytearray, offset: int, expected_asset: bytes, duration: int) -> None:
    # 16 pushes, then the argument count and grp_280.
    words = struct.unpack_from("<35I", data, offset)
    slot, asset, *settings = words[1:32:2]
    if (words[0:32:2] != (0, 3) + (0,) * 14 or words[32:] != (0x3F, 16, 0x280)
            or slot != 0 or data[asset:asset + len(expected_asset)] != expected_asset
            or settings[:-2] != [0] * 11 + [10] or settings[-1] != 1
            or settings[-2] not in (0, duration)):
        raise ValueError(f"Unexpected sprite command at 0x{offset:X} (expected {expected_asset[:-1]!r})")
    # The penultimate argument is the transition duration in milliseconds.
    struct.pack_into("<I", data, offset + 14 * 8 + 4, duration)


def set_bust_clear_duration(data: bytearray, offset: int) -> None:
    # Duration and wait flag, then grp_28a.
    exit_words = struct.unpack_from("<8I", data, offset)
    if (exit_words[0] != 0 or exit_words[1] not in (0, FADE_MS)
            or exit_words[2:8] != (0, 1, 0x3F, 2, 0x28A, 0x7F)):
        raise ValueError(f"Unexpected bust removal command at 0x{offset:X}")
    struct.pack_into("<I", data, offset + 4, FADE_MS)


def set_dialogue_exit_duration(data: bytearray, offset: int) -> None:
    # grp_28a is followed by line information and a two-string msg call.
    if struct.unpack_from("<3I", data, offset + 80) != (0x3F, 5, 0x140):
        raise ValueError(f"Expected dialogue after bust removal at 0x{offset:X}")
    set_bust_clear_duration(data, offset)


def patch_hostess_fade(
    data: bytes, entry_offset: int, exit_offset: int, expression_offset: int, dialogue_exit_offset: int
) -> bytes:
    # The first removal is followed by the transition to black.
    push_string, next_asset = struct.unpack_from("<2I", data, exit_offset + 40)
    if push_string != 3 or data[next_asset:next_asset + 6] != b"black\0":
        raise ValueError(f"Unexpected hostess removal context at 0x{exit_offset:X}")

    patched = bytearray(data)
    set_bust_duration(patched, entry_offset, b"b11a_01\0", FADE_MS)
    set_bust_duration(patched, expression_offset, b"b11a_02\0", CROSSFADE_MS)
    set_bust_clear_duration(patched, exit_offset)
    set_dialogue_exit_duration(patched, dialogue_exit_offset)
    return bytes(patched)


def patch_miko_fade(data: bytes) -> bytes:
    entry, exit = MIKO_CALLS
    patched = bytearray(data)
    set_bust_duration(patched, entry, b"b01a_01\0", FADE_MS)
    set_dialogue_exit_duration(patched, exit)
    return bytes(patched)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("patch_dir", type=Path)
    args = parser.parse_args()

    scripts = {}
    for scene in (*HOSTESS_CALLS, MIKO_SCENE):
        path = args.patch_dir / scene
        try:
            data = path.read_bytes()
            scripts[path] = patch_miko_fade(data) if scene == MIKO_SCENE else patch_hostess_fade(data, *HOSTESS_CALLS[scene])
        except (OSError, ValueError, struct.error) as error:
            parser.exit(1, f"Fade patch failed for {path}: {error}\n")

    for path, data in scripts.items():
        path.write_bytes(data)
        if path.name == MIKO_SCENE:
            print(f"Applied shrine Miko fades ({FADE_MS} ms) in {path.name}.")
        else:
            print(f"Applied hostess fades ({FADE_MS} ms) and expression crossfade ({CROSSFADE_MS} ms) in {path.name}.")


if __name__ == "__main__":
    main()
