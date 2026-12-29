"""Exercise Calc's own AVI demuxer, monitor, trim and export without FFmpeg."""

import os
from pathlib import Path
from struct import pack
import sys
from tempfile import TemporaryDirectory
from unittest.mock import patch
import wave

from verify import ROOT, isolated_calc, macro, pixels


def check_input(doc, calls):
    studio = doc.Sheets[0]
    cell = studio.getCellByPosition

    def click(x, y, fail=False):
        assert macro(doc, "ClickCell", cell(x, y))
        assert (cell(0, 72).String == "CHECK") == fail, cell(4, 72).String

    def load(path, fail=False):
        click(306, 60)
        cell(6, 73).String = str(path)
        click(303, 73, fail)

    def place(lane=1, start=0, length=4):
        cell(303, 9).Value = lane
        cell(303, 15).Value = start
        cell(309, 15).Value = length
        cell(303, 21).Value = 100
        click(300, 44)

    def export(name):
        path = Path(name).resolve()
        cell(6, 75).String = str(path)
        click(303, 75)
        return path

    # Produce the seed file entirely in Calc using a WAV and an empty video lane.
    src = Path("stereo.wav").resolve()
    pcm = b"".join(pack("<hh", i * 3, -i * 2) for i in range(8000))
    with wave.open(str(src), "wb") as wav:
        wav.setparams((2, 2, 48000, 8000, "NONE", ""))
        wav.writeframes(pcm)
    load(src)
    place(lane=4)
    seed = export("editor's seed.AVI")
    # Give each picture distinct Y, U and V planes. Keep Calc's header and index.
    frames = []
    with seed.open("r+b") as movie:
        for i in range(4):
            yuv = (
                bytes([40 + i * 45]) * 921600
                + bytes([128 - i * 9]) * 230400
                + bytes([128 + i * 8]) * 230400
            )
            frames.append(yuv)
            movie.seek(332 + i * 1390416)
            movie.write(yuv)

    load(seed)
    place()
    first = pixels(studio)
    assert first[:3] == bytes([28, 28, 28])
    copy = export("round trip.avi")
    assert copy.read_bytes() == seed.read_bytes()

    # Trim a real native export by one frame and check both selected samples.
    load(copy)
    place(start=1, length=2)
    fast = pixels(studio)
    assert fast != first
    click(195, 2)  # Uniform frames look identical at either sampling quality.
    assert pixels(studio) == fast
    result = export("trimmed.avi").read_bytes()
    for i in range(2):
        p = 332 + i * 1390416
        assert result[p : p + 1382400] == frames[i + 1]
        p += 1382408
        assert result[p : p + 8000] == pcm[(i + 1) * 8000 : (i + 2) * 8000]
    assert not calls.exists(), calls.read_text()
    # A foreign header, missing data or bad index must use the normal decoder.
    other = Path("other.avi").resolve()
    for pos in (16, -24, None):
        buf = bytearray(copy.read_bytes())
        if pos is None:
            buf.pop()
        else:
            buf[pos] ^= 1
        other.write_bytes(buf)
        load(other, fail=True)
        assert calls.read_text().strip() == "ffprobe"
        calls.unlink()
    print("Native AVI import, round trip, trim, monitor and fallback passed")


def test_native_input():
    workbook = (ROOT / "dist" if "--dist" in sys.argv else ROOT) / "Kinetic-Cut.ods"
    with TemporaryDirectory() as stub:
        calls = Path(stub, "calls")
        for name in ("ffmpeg", "ffprobe", "ffplay"):
            exe = Path(stub, name)
            exe.write_text(f'#!/bin/sh\necho {name} >> "$KC_TEST_CALLS"\nexit 99\n')
            exe.chmod(0o700)
        env = {
            "PATH": stub + os.pathsep + os.environ["PATH"],
            "KC_TEST_CALLS": str(calls),
        }
        with patch.dict(os.environ, env):
            with isolated_calc() as open_doc:
                doc = open_doc(workbook)
                try:
                    check_input(doc, calls)
                finally:
                    doc.close(True)


if __name__ == "__main__":
    if not __debug__:
        raise SystemExit("Run without -O so assertions are enabled")
    test_native_input()
