"""Check native PCM mixing before playback or export, in an isolated Calc copy."""

from array import array
from math import sqrt
import os
from pathlib import Path
from struct import pack
import sys
from tempfile import TemporaryDirectory
from unittest.mock import patch
import wave

from verify import ROOT, command, isolated_calc, macro

SAMPLES = 2000  # 48000 stereo sample pairs per second at 24 video frames/s

# Appended to a disposable module so the test can call the private mixer.
HOOK = """
Function CaptureMix(startFrame As Long,frameCount As Long,dest As String) As String
 On Error GoTo failed
 ed.ui=ThisComponent.Sheets.getByName("Studio")
 ed.db=ThisComponent.Sheets.getByName("State")
 readProject
 workspace
 renderAudio startFrame,frameCount
 If FileExists(ed.scratch & "/mix.pcm") Then
  FileCopy ed.scratch & "/mix.pcm",dest
  CaptureMix="OK"
 Else
  CaptureMix="renderAudio did not produce mix.pcm"
 End If
 cleanUp
 Exit Function
failed:
 CaptureMix=ed.failure & " " & Error$ & " at line " & Erl
 cleanUp
End Function
"""


def fixture(name, samples, channels=2):
    path = Path(name).resolve()
    pcm = array("h", samples)
    if sys.byteorder == "big":
        pcm.byteswap()
    with wave.open(str(path), "wb") as file:
        file.setnchannels(channels)
        file.setsampwidth(2)
        file.setframerate(48000)
        file.writeframes(pcm.tobytes())
    frames = (len(pcm) // channels + SAMPLES // 2) // SAMPLES
    return (str(path), name, frames, 0, 1, 0)


def check_mix(doc, source):
    libraries = doc.BasicLibraries
    libraries.loadLibrary("Standard")
    modules = libraries.getByName("Standard")
    code = source or modules.getByName("Studio")
    modules.replaceByName("Studio", code + "\n" + HOOK)
    state = doc.Sheets.getByName("State")
    # The demo contains AAC. Starting a new decoder at a different packet can
    # change the samples even with a long preroll and exact timeline positions.
    whole = Path("from-start.pcm").resolve()
    part = Path("from-middle.pcm").resolve()
    assert macro(doc, "CaptureMix", 0, 125, str(whole)) == "OK"
    assert macro(doc, "CaptureMix", 120, 3, str(part)) == "OK"
    assert part.read_bytes() == whole.read_bytes()[120 * 8000 : 123 * 8000]
    ramp = array("h")
    for i in range(82 * SAMPLES):
        ramp.extend(((11 * i) % 65536 - 32768, 32767 - (31 * i) % 65536))
    partial = ramp[: 2 * (3 * SAMPLES - 517)]
    state.getCellRangeByName("A52:F56").setDataArray(
        (
            fixture("left's test.wav", [24000, -24000] * (8 * SAMPLES)),
            fixture("right.wav", [-18000, 30000] * (8 * SAMPLES)),
            fixture("mono.wav", [16384] * SAMPLES, 1),
            fixture("ramp.wav", ramp),
            fixture("partial.wav", partial),
        )
    )

    def mix(clips, start, n):
        # Each row is source, lane, timeline start, source in, length and gain.
        state.getCellRangeByName("A2:K49").clearContents(23)
        if clips:
            state.getCellRangeByName(f"A2:F{len(clips) + 1}").setDataArray(clips)
        path = Path("capture.pcm").resolve()
        path.unlink(missing_ok=True)
        result = macro(doc, "CaptureMix", start, n, str(path))
        assert result == "OK", result
        pcm = array("h", path.read_bytes())
        if sys.byteorder == "big":
            pcm.byteswap()
        assert len(pcm) == 2 * n * SAMPLES
        return pcm

    assert not any(mix([], 0, 2))
    assert not any(mix([(1, 4, 0, 0, 1, 0)], 0, 1))
    # Signed stereo pass-through with gaps on both sides and a late source in.
    clips = [(4, 4, 1, 79, 3, 100)]
    silence = array("h", [0]) * (2 * SAMPLES)
    expected = silence + ramp[79 * 2 * SAMPLES :] + silence
    assert mix(clips, 0, 5) == expected
    assert mix(clips, 2, 1) == expected[4 * SAMPLES : 6 * SAMPLES]
    # A compressed source goes through FFmpeg's decoder, including seek preroll.
    command("-i", "ramp.wav", "-c:a", "flac", "late.flac")
    state.getCellByPosition(0, 54).String = str(Path("late.flac").resolve())
    assert mix(clips, 0, 5) == expected
    # 5,483 stereo pairs round to three video frames. Pad the tail exactly.
    padded = partial + array("h", [0, 0]) * 517
    assert mix([(5, 4, 0, 0, 3, 100)], 0, 3) == padded
    mono = mix([(3, 5, 0, 0, 1, 100)], 0, 1)
    assert max(abs(x - 16384 / sqrt(2)) for x in mono) <= 1

    # Gain alone saturates both channels. A second lane cancels that overflow
    # when the mixer waits until the complete sum before clipping to 16 bits.
    loud = [(1, 4, 0, 0, 1, 200)]
    assert mix(loud, 0, 1) == array("h", [32767, -32768]) * SAMPLES
    summed = mix(loud + [(2, 5, 0, 0, 1, 100)], 0, 1)
    assert summed == array("h", [30000, -18000]) * SAMPLES

    # All three video lanes contribute sound alongside both audio lanes.
    five = [
        (1, 1, 0, 0, 2, 20),
        (2, 2, 0, 0, 2, 25),
        (4, 3, 0, 0, 2, 50),
        (1, 4, 0, 0, 2, 5),
        (2, 5, 0, 0, 2, 20),
    ]
    samples = mix(five, 0, 2)
    for i, x in enumerate(samples):
        target = ramp[i] / 2 + (-2100 if i % 2 == 0 else 7500)
        assert abs(x - target) <= 0.51

    # First clip occupies [1, 6), second [3, 8). Check all 6000 fade samples.
    clips = [(1, 4, 1, 2, 5, 75), (2, 4, 3, 3, 5, 50)]
    full = mix(clips, 0, 9)
    for i, (left, right) in enumerate(zip(full[::2], full[1::2])):
        w = min(1, max(0, (i - 3 * SAMPLES) / (3 * SAMPLES)))
        want_l, want_r = 18000 - 27000 * w, -18000 + 33000 * w
        if i < SAMPLES or i >= 8 * SAMPLES:
            want_l = want_r = 0
        assert abs(left - want_l) <= 1 and abs(right - want_r) <= 1, (
            i,
            left,
            right,
            want_l,
            want_r,
        )
    assert mix(clips, 4, 3) == full[8 * SAMPLES : 14 * SAMPLES]
    print(
        "Native five-track PCM, silence, trims, padding, mono, clipping and fades passed"
    )


def check_wave(doc):
    """Use the sheet buttons to mix and export while FFmpeg is unavailable."""
    cell = doc.Sheets[0].getCellByPosition

    def click(x, y, error=False):
        assert macro(doc, "ClickCell", cell(x, y))
        assert (cell(0, 72).String == "CHECK") == error, cell(4, 72).String

    click(306, 60)
    left = Path(fixture("clip A.wav", [20000, -20000] * (SAMPLES * 2))[0])
    right = Path(fixture("clip B.wav", [-24000, 12000] * SAMPLES)[0])
    # Odd-sized metadata before the data chunk, with a pad byte.
    data = left.read_bytes()
    extra = b"JUNK" + pack("<I", 3) + b"abc\x00"
    left.write_bytes(
        b"RIFF"
        + pack("<I", len(data) + len(extra) - 8)
        + data[8:36]
        + extra
        + data[36:]
    )
    for src, lane, gain in [(left, 4, 200), (right, 5, 100)]:
        cell(6, 73).String = str(src)
        click(303, 73)
        cell(303, 9).Value = lane
        cell(309, 9).Value = 0
        cell(303, 21).Value = gain
        click(300, 44)
    out = Path("stereo mix's result.WAV").resolve()
    cell(6, 75).String = str(out)
    click(303, 75)
    assert "Clipped 4000 samples" in cell(4, 72).String, cell(4, 72).String
    with wave.open(str(out)) as wav:
        assert wav.getparams()[:4] == (2, 2, 48000, 4000)
        assert wav.readframes(SAMPLES) == pack("<hh", 16000, -28000) * SAMPLES
        assert wav.readframes(SAMPLES) == pack("<hh", 32767, -32768) * SAMPLES
    original = out.read_bytes()
    click(303, 75, error=True)
    assert out.read_bytes() == original and "already exists" in cell(4, 72).String
    print("WAV import, clipping report and exact stereo export passed without FFmpeg")


def test_audio():
    workbook = (ROOT / "dist" if "--dist" in sys.argv else ROOT) / "Kinetic-Cut.ods"
    source = (ROOT / "src/Studio.bas").read_text() if "--source" in sys.argv else None
    with isolated_calc() as open_doc:
        doc = open_doc(workbook)
        try:
            check_mix(doc, source)
        finally:
            doc.close(True)
    with TemporaryDirectory() as stub:
        for name in ("ffmpeg", "ffprobe", "ffplay"):
            exe = Path(stub, name)
            exe.write_text("#!/bin/sh\nexit 99\n")
            exe.chmod(0o700)
        with patch.dict(os.environ, PATH=stub + os.pathsep + os.environ["PATH"]):
            with isolated_calc() as open_doc:
                doc = open_doc(workbook)
                try:
                    check_wave(doc)
                finally:
                    doc.close(True)


if __name__ == "__main__":
    if not __debug__:
        raise SystemExit("Run without -O so assertions are enabled")
    test_audio()
