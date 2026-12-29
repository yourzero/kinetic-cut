"""Export through the Studio cells and verify uncompressed video and stereo PCM."""

from pathlib import Path
from struct import pack
import sys

from verify import ROOT, command, isolated_calc, macro, pixels


def check_avi(doc):
    cell = doc.Sheets[0].getCellByPosition

    def click(x, y, error=""):
        assert macro(doc, "ClickCell", cell(x, y))
        message = cell(4, 72).String
        assert (cell(0, 72).String == "CHECK") == bool(error), message
        assert error in message, message

    source = Path("source.mkv").resolve()
    out = Path("editor's cut.avi").resolve()
    # Six frames with distinguishable left and right samples.
    pcm = b"".join(
        pack("<hh", i * 29 % 65536 - 32768, i * 31 % 65536 - 32768)
        for i in range(12000)
    )
    command(
        *"-f lavfi -i testsrc2=s=1280x720:r=24:d=0.25".split(),
        *"-f s16le -ar 48000 -ac 2 -i - -c:v ffv1 -c:a pcm_s16le".split(),
        source,
        input=pcm,
    )
    click(306, 60)  # New Cut
    cell(6, 73).String = str(source)
    click(303, 73)
    cell(303, 15).Value = 2
    cell(309, 15).Value = 4
    cell(303, 21).Value = 100
    click(300, 44)  # Place the last four frames
    click(195, 2)  # Proof the same raw frame that will be written to AVI.
    proof = pixels(doc.Sheets[0])
    cell(6, 75).String = str(out)
    click(303, 75)

    movie = out.read_bytes()
    assert movie[:4] == b"RIFF" and movie[8:12] == b"AVI "
    assert int.from_bytes(movie[4:8], "little") + 8 == len(movie)
    index = pack("<4sI", b"idx1", 4 * 32)
    for i in range(4):
        offset = 4 + i * 1390416
        index += pack("<4sIII", b"00db", 16, offset, 1382400)
        index += pack("<4sIII", b"01wb", 16, offset + 1382408, 8000)
    assert movie.endswith(index)
    video = ("-map", "0:v", "-pix_fmt", "yuv420p", "-f", "rawvideo", "-")
    original = command("-i", source, *video)
    assert command("-i", out, *video) == original[2 * 1382400 :]
    assert command("-i", out, "-map", "0:a", "-f", "s16le", "-") == pcm[2 * 8000 :]
    # Independent area resampling of the first exported frame. Rounding
    # differences of one YUV level can shift RGB by up to three levels.
    planes = command(
        "-i",
        out,
        "-frames:v",
        "1",
        "-vf",
        "scale=96:54:flags=area",
        "-pix_fmt",
        "yuv444p",
        "-f",
        "rawvideo",
        "-",
    )
    size = 96 * 54
    expected = bytearray()
    for y, u, v in zip(planes, planes[size:], planes[2 * size :]):
        y, u, v = (y - 16) * 255 / 219, u - 128, v - 128
        rgb = (y + 1.596 * v, y - 0.392 * u - 0.813 * v, y + 2.017 * u)
        expected.extend(min(255, max(0, round(c))) for c in rgb)
    assert len(proof) == len(expected) == 3 * size
    assert max(abs(x - y) for x, y in zip(proof, expected)) <= 4
    stamp = out.stat().st_mtime_ns
    click(303, 75, "already exists")
    assert out.stat().st_mtime_ns == stamp and out.read_bytes() == movie

    # Moving this clip to 1541 makes the full timeline 1545 frames.
    cell(309, 9).Value = 1541
    click(306, 44)
    source.unlink()  # Size must be checked before decoding any source.
    too_long = Path("too-long.avi").resolve()
    cell(6, 75).String = str(too_long)
    click(303, 75, "1544")
    assert not too_long.exists()
    print("AVI video, PCM, 720p proof, index, overwrite and duration checks passed")


def test_avi():
    workbook = (ROOT / "dist" if "--dist" in sys.argv else ROOT) / "Kinetic-Cut.ods"
    with isolated_calc() as open_doc:
        doc = open_doc(workbook)
        try:
            check_avi(doc)
        finally:
            doc.close(True)


if __name__ == "__main__":
    if not __debug__:
        raise SystemExit("Run without -O so assertions are enabled")
    test_avi()
