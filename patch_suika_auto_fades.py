"""Preview or apply automatic character transitions in numbered Suika scenes."""

import argparse
from collections import Counter
from pathlib import Path
import re
import struct

from bgi_tool import _V1_WITH_OPS, extract_strings
from patch_suika_fades import CROSSFADE_MS, FADE_MS


SCENE_NAME = re.compile(r"\d{5}_\d+[a-z]?")
BUST_NAME = re.compile(rb"([a-z0-9]+)_\d+[a-z]*([+@]?)")
CONTROL_FLOW = {0x18, 0x19, 0x1A, 0x1B, 0x1C, 0x1E, *range(0xF0, 0xF6)}
BACKGROUND_CHANGE = 0x261
BUST_SHOW = 0x280
BUST_CLEAR = 0x28A
CALL_ARGUMENTS = {BACKGROUND_CHANGE: (3, 3, 0, 0, 0), BUST_SHOW: (0, 3) + (0,) * 14, BUST_CLEAR: (0, 0)}


def scene_instructions(data: bytes) -> list[tuple[int, tuple[int, ...], int]]:
    _, offset, length, fmt = extract_strings(data)
    if fmt != "v1_noheader":
        raise ValueError(f"Unexpected scenario format: {fmt}")
    end = offset + length
    instructions = []
    while offset < end:
        opcode = struct.unpack_from("<I", data, offset)[0]
        count = len(_V1_WITH_OPS.get(opcode, ""))
        operands = struct.unpack_from(f"<{count}i", data, offset + 4)
        instructions.append((opcode, operands, offset))
        offset += 4 * (count + 1)
    return instructions


def automatic_transitions(data: bytes) -> tuple[bytes, Counter]:
    instructions = scene_instructions(data)
    targets = {args[0] for opcode, args, _ in instructions if opcode == 1}
    all_slots_known = False
    active = {}
    after_background = False
    background_slot = None
    background_entrance = None
    updates = {}
    counts = Counter()

    for index, (opcode, _, offset) in enumerate(instructions):
        # A jump, an inherited scene or an untracked graphics command can change the sprite state.
        if offset in targets or opcode in CONTROL_FLOW or (
            0x230 <= opcode < 0x400 and opcode not in (BUST_SHOW, BUST_CLEAR)
        ):
            active.clear()
            all_slots_known = False
            after_background = False
            background_slot = None
            background_entrance = None

        if opcode not in CALL_ARGUMENTS:
            continue
        expected = CALL_ARGUMENTS[opcode]
        argc = len(expected)
        first = index - argc - 1
        args = instructions[max(first, 0):index - 1]
        if (first < 0 or instructions[index - 1][:2] != (0x3F, (argc,))
                or tuple(op for op, _, _ in args) != expected
                or any(arg_offset in targets for _, _, arg_offset in instructions[first + 1:index + 1])):
            active.clear()
            all_slots_known = False
            after_background = False
            background_slot = None
            background_entrance = None
            continue

        if opcode == BACKGROUND_CHANGE:
            after_background = True
            continue
        if args[-1][1] != (1,):
            # A queued change may be applied by a later graphics command.
            active.clear()
            all_slots_known = False
            after_background = False
            background_slot = None
            background_entrance = None
            continue

        _, (duration,), duration_push = args[-2]
        if opcode == BUST_CLEAR:
            next_action = next((op for op, _, _ in instructions[index + 1:]
                                if op in CONTROL_FLOW or 0x140 <= op < 0x180 or 0x230 <= op < 0x400), None)
            if duration == 0 and next_action in (0x140, 0x143):
                if background_slot is not None:
                    # In-place pose changes can belong to the same entrance and exit.
                    if background_entrance is not None:
                        updates[background_entrance] = FADE_MS
                        counts["fade-in"] += 1
                    updates[duration_push + 4] = FADE_MS
                    counts["fade-out"] += 1
                elif all_slots_known and len(active) == 1:
                    updates[duration_push + 4] = FADE_MS
                    counts["fade-out"] += 1
            active.clear()
            all_slots_known = True
            after_background = False
            background_slot = None
            background_entrance = None
            continue

        values = tuple(arg[0] for _, arg, _ in args)
        slot, pointer = values[:2]
        end = data.find(b"\0", pointer) if 0 <= pointer < len(data) else -1
        if end == -1 or not 0 <= slot < 32:
            active.clear()
            all_slots_known = False
            after_background = False
            background_slot = None
            background_entrance = None
            continue
        asset = data[pointer:end]
        settings = values[2:-2]
        previous = active.get(slot)
        match = BUST_NAME.fullmatch(asset)
        series = match.groups() if match else None
        same_character_setup = previous is not None and previous[1] == settings and (
            asset == previous[0] or (series is not None and series == previous[2])
        )
        if after_background:
            background_slot = slot
            background_entrance = duration_push + 4 if duration == 0 else None
            after_background = False
        elif background_slot != slot or not same_character_setup:
            background_slot = None
            background_entrance = None

        if duration == 0:
            if previous is None and all_slots_known:
                updates[duration_push + 4] = FADE_MS
                counts["fade-in"] += 1
            elif same_character_setup and previous[0] != asset:
                updates[duration_push + 4] = CROSSFADE_MS
                counts["crossfade"] += 1
        active[slot] = (asset, settings, series)

    patched = bytearray(data)
    for offset, duration in updates.items():
        struct.pack_into("<I", patched, offset, duration)
    return bytes(patched), counts


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("patch_dir", type=Path)
    parser.add_argument("--apply", action="store_true", help="Write changes after reviewing the preview")
    args = parser.parse_args()

    totals = Counter()
    scripts = {}
    try:
        for path in sorted(args.patch_dir.iterdir()):
            if not path.is_file() or not SCENE_NAME.fullmatch(path.name):
                continue
            data, counts = automatic_transitions(path.read_bytes())
            if counts:
                scripts[path] = data
                totals.update(counts)
    except (OSError, ValueError, struct.error) as error:
        parser.exit(1, f"Automatic fade analysis failed: {error}\n")

    if args.apply:
        for path, data in scripts.items():
            path.write_bytes(data)
    summary = ", ".join(f"{key}: {totals[key]}" for key in ("fade-in", "fade-out", "crossfade"))
    print(f"{'Applied' if args.apply else 'Preview'} in {len(scripts)} scenarios ({summary}).")


if __name__ == "__main__":
    main()
