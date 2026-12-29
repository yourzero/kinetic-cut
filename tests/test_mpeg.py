"""Exercise the native MPEG path in Calc, with independent decoding outside Calc."""

import base64
from contextlib import ExitStack
import json
import os
from pathlib import Path
import shutil
import subprocess as sp
import sys
from tempfile import TemporaryDirectory
from unittest.mock import patch
import wave

import uno
from verify import ROOT, command, isolated_calc, macro, pixels, pv, url


def codec(doc, name, *args):
    script = doc.getScriptProvider().getScript(
        "vnd.sun.star.script:Standard.Mpeg."
        + name
        + "?language=Basic&location=document"
    )
    value = script.invoke(tuple(args), (), ())[0]
    return None if value is None else value.value


def decode(source):
    return command(
        "-xerror", "-i", source, "-pix_fmt", "yuv420p", "-f", "rawvideo", "-"
    )


def check_codec(doc):
    # A generated moving pattern, a hard edge, noise and a uniform final frame.
    frames = command(
        *"-f lavfi -i testsrc2=s=96x54:r=24,format=yuv444p -frames:v 3 -f rawvideo -".split()
    )
    sources = [frames[i : i + 15552] for i in range(0, len(frames), 15552)]
    sources += [
        bytes([16] * 4 + [235] * 4) * 648 + bytes([128]) * 10368,
        bytes((i * 197 + (i // 97) * 41) % 256 for i in range(15552)),
        bytes([64]) * 5184 + bytes([128]) * 10368,
    ]
    encoded = [
        codec(doc, "mpegPicture", uno.ByteSequence(raw), i, len(sources))
        for i, raw in enumerate(sources)
    ]
    assert len(encoded[0]) < len(sources[0])
    assert len(encoded[-1]) < 256
    assert encoded[-1].endswith(b"\0\0\1\xb7")
    stream = Path("pattern.m1v")
    stream.write_bytes(b"".join(encoded))
    ref = decode(stream)
    assert len(ref) == 7776 * len(encoded)
    for i, packet in enumerate(encoded):
        assert int(packet[32:36], 16) == len(packet)
        yuv = codec(doc, "mpegPixels", uno.ByteSequence(packet))
        planes = ref[i * 7776 : (i + 1) * 7776]
        error = [abs(a - b) for a, b in zip(sources[i][:5184], planes)]
        assert sum(error) / len(error) < 6
        # Compare all three planes including the last, partially visible block.
        expected = bytearray(planes[:5184])
        for start in (5184, 6480):
            for y in range(54):
                for x in range(96):
                    expected.append(planes[start + y // 2 * 48 + x // 2])
        assert len(yuv) == len(expected) == 15552
        assert max(abs(a - b) for a, b in zip(yuv, expected)) <= 1
    assert yuv == sources[-1]
    for corrupt in (encoded[0][:-8], encoded[0][:44] + b"\xff" * 8, encoded[0] + b"X"):
        assert codec(doc, "mpegPixels", uno.ByteSequence(corrupt)) is None
    print("Basic MPEG-1 encoder, inverse transform and invalid pictures passed")


def check_editor(doc, open_doc, tools):
    studio = doc.Sheets[0]
    cell = studio.getCellByPosition
    state = doc.Sheets.getByName("State")
    reels = doc.Sheets.getByName("Reels")
    sample = Path("sample.mpg").resolve()
    sample.write_bytes(
        base64.b64decode(
            "".join(r[0] for r in reels.getCellRangeByName("D1:D64").DataArray)
        )
    )
    assert len(decode(sample)) == 48 * 7776
    sound = command("-i", sample, "-f", "s16le", "-")
    assert len(sound) == 48 * 8000 and any(sound)

    def click(x, y, fail=False):
        assert macro(doc, "ClickCell", cell(x, y))
        assert (cell(0, 72).String == "CHECK") == fail, cell(4, 72).String

    def load(path, fail=False):
        click(306, 60)
        cell(6, 73).String = str(path)
        click(303, 73, fail)

    def place(start, length):
        cell(303, 15).Value = start
        cell(309, 15).Value = length
        cell(303, 21).Value = 100
        click(300, 44)

    def export(name):
        path = Path(name).resolve()
        cell(6, 75).String = str(path)
        click(303, 75)
        return path

    click(306, 60)
    click(4, 43)
    assert state.getCellRangeByName("A52").String == "@3"
    click(4, 43)
    assert state.getCellRangeByName("A53").String == ""
    click(0, 58)
    assert state.getCellRangeByName("A52").String == ""
    click(4, 43)
    place(9, 26)
    preview = pixels(studio)
    assert max(preview) > min(preview)
    doc.storeToURL(url("saved.ods"), (pv("FilterName", "calc8"),))
    saved = open_doc("saved.ods")
    try:
        assert macro(saved, "ClickCell", saved.Sheets[0].getCellByPosition(214, 58))
        assert saved.Sheets[0].getCellByPosition(0, 72).String == "READY"
        assert pixels(saved.Sheets[0]) == preview
    finally:
        saved.close(True)
    movie = export("trim's mix.MPG")
    before = movie.read_bytes()
    click(303, 75, True)
    assert "exists" in cell(4, 72).String and before == movie.read_bytes()
    info = json.loads(
        sp.check_output(
            [
                "ffprobe",
                "-v",
                "error",
                "-show_packets",
                "-show_format",
                "-show_streams",
                "-of",
                "json",
                movie,
            ]
        )
    )
    v, a = info["streams"]
    assert (v["codec_name"], v["width"], v["height"], v["avg_frame_rate"]) == (
        "mpeg1video",
        96,
        54,
        "24/1",
    )
    assert (a["codec_name"], a["channels"], a["sample_rate"]) == ("pcm_dvd", 2, "48000")
    assert abs(float(info["format"]["duration"]) - 26 / 24) < 1 / 90000
    for index in (0, 1):
        packets = [p for p in info["packets"] if p["stream_index"] == index]
        assert len(packets) == 26
        for k, p in enumerate(packets):
            assert p["pts"] == 9000 + 3750 * k and p["duration"] == 3750
    raw = decode(movie)
    assert len(raw) == 26 * 7776
    reference = decode(sample)[9 * 7776 : 35 * 7776]
    for i in range(26):
        start = i * 7776
        error = [
            abs(a - b)
            for a, b in zip(raw[start : start + 7776], reference[start : start + 7776])
        ]
        assert sum(error) / 7776 < 2
    assert command("-i", movie, "-f", "s16le", "-") == sound[9 * 8000 : 35 * 8000]
    load(movie)
    assert cell(309, 15).Value == 26
    place(22, 4)
    click(102, 58)
    with wave.open(str(tools / "played.wav"), "rb") as played:
        assert played.readframes(8000) == sound[31 * 8000 : 35 * 8000]
    wav = export("trim.wav")
    with wave.open(str(wav), "rb") as result:
        assert result.readframes(9000) == sound[31 * 8000 : 35 * 8000]
    silent = export("silent.m1v")
    assert len(decode(silent)) == 4 * 7776
    load(silent)
    assert state.getCellRangeByName("C52:E52").DataArray[0] == (4, 1, 0)
    place(1, 1)
    avi = export("full.avi")
    image = decode(avi)
    assert len(image) == 1382400
    y = decode(silent)[7776 : 7776 + 5184]
    for row in range(54):
        for col in range(96):
            i = ((2 * row + 1) * 720 // 108) * 1280 + (2 * col + 1) * 1280 // 192
            assert abs(image[i] - y[row * 96 + col]) <= 1
    assert not (tools / "calls").exists()
    # A foreign stream and broken packet lengths go to the regular probe.
    bad = Path("bad.mpg").resolve()
    for data in (
        before[:-4],
        before.replace(b"KC01", b"TEST", 1),
        before[:83] + b"FFFF" + before[87:],
    ):
        bad.write_bytes(data)
        load(bad, True)
        assert (tools / "calls").read_text().strip() == "ffprobe"
        (tools / "calls").unlink()
    print(
        "Native sample, saved project, clip trim, MPEG timestamps, PCM, playback, M1V and AVI passed"
    )


def check_foreign(workbook):
    # External encoders can include predicted pictures and inaccurate container
    # durations. A full second at 24 fps must include the very last picture.
    with isolated_calc() as open_doc:
        doc = open_doc(workbook)
        try:
            cell = doc.Sheets[0].getCellByPosition
            program = Path("outside.mpg").resolve()
            raw = Path("outside.m1v").resolve()
            command(
                *"-f lavfi -i testsrc2=s=352x240:r=24:d=1 -c:v mpeg1video -g 12 -bf 2 -f mpeg".split(),
                program,
            )
            command("-i", program, "-c:v", "copy", "-f", "mpeg1video", raw)
            for media in (program, raw):
                assert macro(doc, "ClickCell", cell(306, 60))
                cell(6, 73).String = str(media)
                assert macro(doc, "ClickCell", cell(303, 73))
                assert cell(309, 15).Value == 24, cell(4, 72).String
                cell(303, 15).Value = 23
                cell(309, 15).Value = 1
                assert macro(doc, "ClickCell", cell(300, 44))
                assert cell(0, 72).String == "READY", cell(4, 72).String
                frame = pixels(doc.Sheets[0])
                assert max(frame) > min(frame)
        finally:
            doc.close(True)
    print("Foreign MPEG-1 program and elementary stream timing passed")


def test_mpeg():
    workbook = (ROOT / "dist" if "--dist" in sys.argv else ROOT) / "Kinetic-Cut.ods"
    check_foreign(workbook)
    with TemporaryDirectory() as temp, ExitStack() as stack:
        tools = Path(temp)
        # Give only Calc a restricted PATH. The independent verifier keeps FFmpeg.
        for name in "libreoffice sh env uname dirname basename readlink ls sed grep awk cut tr mktemp cat rm mv touch base64".split():
            target = shutil.which(name)
            if target:
                (tools / name).symlink_to(target)
        for name in ("ffmpeg", "ffprobe", "aplay"):
            executable = tools / name
            command_line = (
                f'cp "$2" "{tools}/played.wav"'
                if name == "aplay"
                else f'echo {name} >> "{tools}/calls"\nexit 99'
            )
            executable.write_text("#!/bin/sh\n" + command_line + "\n")
            executable.chmod(0o700)
        (tools / "cp").symlink_to(shutil.which("cp"))
        with patch.dict(os.environ, {"PATH": str(tools)}):
            open_doc = stack.enter_context(isolated_calc())
        doc = open_doc(workbook)
        try:
            check_codec(doc)
            check_editor(doc, open_doc, tools)
        finally:
            doc.close(True)


if __name__ == "__main__":
    if not __debug__:
        raise SystemExit("Run without -O so assertions are enabled")
    test_mpeg()
