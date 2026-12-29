"""Run the editor in isolated Calc and compare two exported timelines with expected video and audio.

This test executes the workbook's Basic code. Run it only on trusted checkouts.
"""

import array
from contextlib import contextmanager
import json
from math import cos, pi, sin
import os
from pathlib import Path
import subprocess as sp
import sys
from tempfile import TemporaryDirectory
import time
from uuid import uuid4
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import uno
from com.sun.star.beans import PropertyValue
from com.sun.star.connection import NoConnectException

ROOT = Path(__file__).resolve().parents[1]


def pv(name, value):
    return PropertyValue(name, 0, value, 0)


def url(file):
    return Path(file).resolve().as_uri()


def macro(d, name, *args):
    ref = (
        "vnd.sun.star.script:Standard.Studio."
        + name
        + "?language=Basic&location=document"
    )
    return d.getScriptProvider().getScript(ref).invoke(tuple(args), (), ())[0]


@contextmanager
def isolated_calc():
    """Start a private profile, never touching a running editor session."""
    with TemporaryDirectory(prefix="kinetic-") as work:
        old = Path.cwd()
        os.chdir(work)
        endpoint = (
            "pipe,name=kinetic" + uuid4().hex + ";urp;StarOffice.ComponentContext"
        )
        proc = sp.Popen(
            [
                "libreoffice",
                "-env:UserInstallation=" + url("profile"),
                "--headless",
                "--accept=" + endpoint,
                "--norestore",
                "--nofirststartwizard",
                "--nodefault",
            ],
            env={**os.environ, "SAL_USE_VCLPLUGIN": "svp", "SDL_AUDIODRIVER": "dummy"},
        )
        desktop = None
        try:
            ctx = uno.getComponentContext()
            resolver = ctx.ServiceManager.createInstanceWithContext(
                "com.sun.star.bridge.UnoUrlResolver", ctx
            )
            for _ in range(120):
                try:
                    remote = resolver.resolve("uno:" + endpoint)
                    break
                except NoConnectException:
                    time.sleep(0.1)
            else:
                raise RuntimeError("LibreOffice did not start within 12 seconds")
            desktop = remote.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", remote
            )

            def doc(file):
                return desktop.loadComponentFromURL(
                    url(file),
                    "_blank",
                    0,
                    (
                        # The headless process still needs a Calc window for hit testing.
                        pv("Hidden", False),
                        pv("MacroExecutionMode", uno.Any("short", 4)),
                        pv("UpdateDocMode", uno.Any("short", 0)),
                        pv("AsTemplate", True),
                    ),
                )

            yield doc
        finally:
            os.chdir(old)
            if desktop is not None:
                desktop.terminate()
            try:
                proc.wait(timeout=5)
            except sp.TimeoutExpired:
                proc.terminate()
                proc.wait(timeout=5)


def structure(workbook):
    with ZipFile(workbook) as archive:
        assert archive.testzip() is None
        module = ET.fromstring(archive.read("Basic/Standard/Studio.xml")).text
        assert module == (ROOT / "src" / "Studio.bas").read_text(encoding="utf-8")
        codec = ET.fromstring(archive.read("Basic/Standard/Mpeg.xml")).text
        assert codec == (ROOT / "src" / "Mpeg.bas").read_text(encoding="utf-8")
        assert b'library:name="Mpeg"' in archive.read("Basic/Standard/script-lb.xml")
        assert b"Basic/Standard/Mpeg.xml" in archive.read("META-INF/manifest.xml")
        # Both compositing and soundtrack mixing belong to Basic.
        for effect in (
            "alphamerge",
            "overlay=",
            "blend=",
            "xfade=",
            "amix=",
            "afade=",
            "volume=",
            "adelay=",
            "acrossfade=",
        ):
            assert effect not in module, effect
        xml = archive.read("content.xml")
        assert xml.count(b"Standard.Studio.ClickCell?") == 2
        assert b"Standard.Studio.Attach?" in xml
        assert xml.count(b"<calcext:color-scale>") == 3
        for color in ["#ff0000", "#00ff00", "#0000ff"]:
            assert ('calcext:color="' + color + '"').encode() in xml


def check_drop(d):
    """Exercise the actual listener with the same MIME data sent by file managers."""
    import unohelper
    from com.sun.star.datatransfer import XTransferable
    from com.sun.star.datatransfer.dnd import (
        XDropTargetDropContext,
        XDropTargetDragContext,
    )

    class FileDrag(
        unohelper.Base, XTransferable, XDropTargetDropContext, XDropTargetDragContext
    ):
        def __init__(self, paths):
            self.files = uno.ByteSequence(
                ("".join(url(p) + "\r\n" for p in paths)).encode("utf-8")
            )
            self.flavor = uno.createUnoStruct("com.sun.star.datatransfer.DataFlavor")
            self.flavor.MimeType = "text/uri-list"
            self.flavor.DataType = uno.getTypeByName("[]byte")
            self.accepted = False
            self.completed = None
            self.calls = []

        def getTransferDataFlavors(self):
            self.calls.append("flavors")
            return (self.flavor,)

        def isDataFlavorSupported(self, flavor):
            return flavor.MimeType == "text/uri-list"

        def getTransferData(self, flavor):
            self.calls.append("read")
            return self.files

        def acceptDrag(self, op):
            self.accepted = op == 1

        def acceptDrop(self, op):
            self.calls.append("accept")
            self.accepted = op == 1

        def dropComplete(self, ok):
            self.calls.append("finish")
            self.completed = ok

        def rejectDrop(self):
            self.accepted = False

        def rejectDrag(self):
            self.accepted = False

    case = FileDrag(["A's cut.mkv", "Sky blue.mkv", "A's cut.mkv", "missing.mp4"])
    enter = uno.createUnoStruct(
        "com.sun.star.datatransfer.dnd.DropTargetDragEnterEvent"
    )
    enter.Context = case
    enter.SupportedDataFlavors = (case.flavor,)
    drop = uno.createUnoStruct("com.sun.star.datatransfer.dnd.DropTargetDropEvent")
    drop.Context = case
    drop.Transferable = case
    for ev in (enter, drop):
        ev.DropAction = ev.SourceActions = 1
        ev.LocationX = ev.LocationY = 125
    s = d.Sheets[0]
    # A miss must leave the native Qt transfer untouched.
    drop.LocationX = 900
    macro(d, "BinFiles_dragEnter", enter)
    macro(d, "BinFiles_dragOver", enter)
    macro(d, "BinFiles_drop", drop)
    assert case.completed is False and case.calls == ["accept", "finish"], case.calls
    assert "Drop files on MEDIA BIN" in s.getCellByPosition(4, 72).String
    assert d.Sheets[4].getCellRangeByName("A55:A56").DataArray == (("",), ("",))
    case.calls.clear()
    drop.LocationX = 125
    macro(d, "BinFiles_dragEnter", enter)
    macro(d, "BinFiles_drop", drop)
    msg = s.getCellByPosition(4, 72).String
    assert case.accepted and case.completed, msg
    assert case.calls == ["accept", "flavors", "read", "finish"], case.calls
    assert "2 added, 1 already linked, 1 skipped" in msg, msg
    assert macro(d, "ClickCell", s.getCellByPosition(0, 58))
    assert d.Sheets[4].getCellRangeByName("A55:A56").DataArray == (("",), ("",))
    print("Drop rejection, transfer order, batch import and undo passed")


def command(*args, **kwargs):
    return sp.run(
        ["ffmpeg", "-v", "error", "-nostdin", "-threads", "2", *args],
        check=True,
        stdout=sp.PIPE,
        **kwargs,
    ).stdout


def generate():
    # Use a distinct luma value per frame so a mistimed source trim is visible.
    for j, name in enumerate(("A's cut.mkv", "Sky blue.mkv")):

        def yuv(i):
            y, u, v = (60 + i, 90, 180) if not j else (180 - i, 170, 72)
            return bytes([y]) * 57600 + bytes([u]) * 14400 + bytes([v]) * 14400

        command(
            "-y",
            "-f",
            "rawvideo",
            "-video_size",
            "320x180",
            "-pixel_format",
            "yuv420p",
            "-framerate",
            "24",
            "-i",
            "-",
            "-f",
            "lavfi",
            "-i",
            f"sine=f={440 * (1 + j)}:r=48000:d=4",
            "-c:v",
            "ffv1",
            "-c:a",
            "pcm_s16le",
            name,
            input=b"".join(yuv(i) for i in range(96)),
        )
    command(
        "-y",
        "-f",
        "lavfi",
        "-i",
        "sine=f=1200:r=48000:d=2",
        "-c:a",
        "pcm_s16le",
        "room.wav",
    )


def probe(path, n):
    info = json.loads(
        sp.check_output(
            ["ffprobe", "-v", "error", "-show_streams", "-of", "json", path]
        )
    )
    v, a = info["streams"]
    assert (
        v["width"],
        v["height"],
        v["r_frame_rate"],
        v["codec_name"],
        int(v["nb_frames"]),
    ) == (1280, 720, "24/1", "h264", n)
    assert (
        a["codec_name"] == "aac" and a["channels"] == 2 and a["sample_rate"] == "48000"
    )
    assert abs(float(a["duration"]) - n / 24) < 0.002, (n, a["duration"])
    print("MP4 OK", n, "frames", a["duration"], "s", flush=True)


def compare(path, previews, formulas):
    probe(path, 88)
    decoded = command("-i", path, "-pix_fmt", "yuv420p", "-f", "rawvideo", "-")

    def mix(a, b, x):
        return tuple(i * (1 - x) + j * x for i, j in zip(a, b))

    bad = []
    peak = 0
    for t in range(88):
        a = (61 + t, 90, 180)
        b = (180 - (4 + t - 40), 170, 72)
        expect = (
            (16, 128, 128)
            if t < 4
            else a
            if t < 40
            else mix(a, b, (t - 40) / 11)
            if t <= 51
            else b
        )
        if 10 <= t <= 30:
            frac = (t - 10) * 0.08 if t <= 20 else 0.8 - (t - 20) * 0.06
            assert abs(formulas[t - 10] - 100 * frac) < 0.001
            expect = mix(expect, (180 - (12 + t - 10), 170, 72), frac)
        start = t * 1382400
        planes = [
            decoded[start + i : start + j]
            for i, j in ((0, 921600), (921600, 1152000), (1152000, 1382400))
        ]
        got = [(min(c), max(c)) for c in planes]
        error = max(abs(x - y) for x, ab in zip(expect, got) for y in ab)
        peak = max(peak, error)
        if error > 3:
            bad.append((t, expect, got))
    print("all pixels, peak YUV error", peak, "errors over 3", len(bad), bad[:6])
    assert not bad
    rgb = command(
        "-i", path, "-vf", "scale=96:54:flags=area,format=rgb24", "-f", "rawvideo", "-"
    )
    for t, px in previews.items():
        actual = rgb[t * 15552 : (t + 1) * 15552]
        e = sum(abs(x - y) for x, y in zip(px, actual)) / 15552
        print("frame", t, "monitor vs MP4 MAE", round(e, 2))
        assert e < 4
    audio = array.array(
        "f", command("-i", path, "-map", "0:a", "-ac", "1", "-f", "f32le", "-")
    )

    # Measure the three tone amplitudes in exact 1/24 s windows.
    def amp(hz, t):
        r = audio[t * 2000 : (t + 1) * 2000]
        return (
            abs(
                sum(
                    x
                    * complex(
                        cos(i * 2 * pi * hz / 48000), sin(i * 2 * pi * hz / 48000)
                    )
                    for i, x in enumerate(r)
                )
            )
            * 2
            / len(r)
        )

    scale = amp(440, 13)
    print("audio base", scale)
    assert abs(scale - 0.125) < 0.004
    for t in [1, 6, 12, 26, 38, 40, 43, 46, 49, 51, 53, 58, 62, 74, 86]:
        got = [amp(h, t) / scale for h in (440, 880, 1200)]
        r = min(1, max(0, (t - 39.5) / 12))
        expect = [0 if t < 4 else 1 - r, 0.6 * r, 0.4 if 60 <= t < 84 else 0]
        print("mix", t, [round(k, 2) for k in got])
        assert max(abs(x - y) for x, y in zip(got, expect)) < 0.055


def pixels(s):
    return bytes(
        int(c)
        for row in s.getCellRangeByPosition(12, 3, 299, 56).DataArray
        for c in row
    )


def check_compositor(d):
    """Exercise the Basic pixel operation without a decoder or an encoder."""
    bottom = bytes([0, 8, 128, 181, 249, 255])
    top = bytes([255, 68, 0, 255, 81, 2])
    for weight in (0.0, 0.25, 0.72, 1.0):
        got = macro(
            d, "blendSamples", uno.ByteSequence(bottom), uno.ByteSequence(top), weight
        )
        expected = [a * (1 - weight) + b * weight for a, b in zip(bottom, top)]
        actual = bytes(int(x) & 255 for x in got)
        assert len(actual) == len(bottom)
        assert max(abs(x - y) for x, y in zip(actual, expected)) <= 0.51
    print("Standalone Basic sample blending passed", flush=True)


def check_timing(press, load, place, seek, export, s, curves):
    """Check fractional fps, a batch boundary, three layers and silent audio."""
    raw = b"".join(
        bytes([30 + (j * 19) % 180]) * 2304 + bytes([128]) * 1152 for j in range(310)
    )
    command(
        "-f",
        "rawvideo",
        "-video_size",
        "64x36",
        "-pixel_format",
        "yuv420p",
        "-framerate",
        "30000/1001",
        "-i",
        "-",
        "-c:v",
        "libx264",
        "-crf",
        "0",
        "cadence.mp4",
        input=raw,
    )
    ref = command(
        "-i", "cadence.mp4", "-vf", "fps=24:round=near", "-f", "rawvideo", "-"
    )[::3456]
    press(306, 60)
    load("cadence.mp4")
    place(1, 0, 17, 197, 0)
    place(2, 96, 5, 1, 0, 50, 50, 50)
    place(3, 96, 9, 1, 0, 25, 25, 25)
    curves.getCellByPosition(12 + 4, 3).Formula = "=100/4"
    expected = list(ref[17:214])
    expected[4] = round(16 * 0.75 + expected[4] * 0.25)
    expected[96] = round((ref[113] + ref[5]) * 0.375 + ref[9] * 0.25)
    for t in (4, 95, 96, 97, 129, 191, 192, 196):
        seek(t)
        wanted = (expected[t] - 16) * 255 / 219
        assert max(abs(x - wanted) for x in pixels(s)) < 3, (t, pixels(s)[:3], wanted)
    out = export("cadence-out.mp4")
    probe(out, 197)
    got = command(
        "-i",
        out,
        "-vf",
        "scale=64:36:flags=area",
        "-pix_fmt",
        "yuv420p",
        "-f",
        "rawvideo",
        "-",
    )[::3456]
    assert len(got) == len(expected)
    errors = [
        (i, a, b) for i, (a, b) in enumerate(zip(got, expected)) if abs(a - b) > 2
    ]
    assert not errors, errors[:10]
    print("29.97 fps, batch seams, three layers and fade from black passed")


def run(d, doc):
    check_compositor(d)
    s, f, a, _, b = [d.Sheets[i] for i in range(5)]

    def press(x, y, sh=s, fail=False):
        r = macro(d, "ClickCell", sh.getCellByPosition(x, y))
        tag = s.getCellByPosition(0, 72).String
        msg = s.getCellByPosition(4, 72).String
        if fail:
            print("click", sh.Name, x, y, r, tag, msg[:75], flush=True)
        assert r and ((tag == "CHECK") == fail), msg

    def path(x, y, v):
        s.getCellByPosition(x, y).String = str(v)

    def num(x, y, v):
        s.getCellByPosition(x, y).Value = v

    def state(j):
        return b.getCellRangeByPosition(0, j, 10, j).DataArray[0]

    def seek(i):
        num(5, 61, i)
        press(9, 61)
        assert state(0)[2] == i

    def export(name):
        out = Path(name).resolve()
        assert not out.exists()
        path(6, 75, out)
        press(303, 75)
        assert out.exists()
        return str(out)

    def load(name):
        path(6, 73, Path(name).resolve())
        press(303, 73)

    def place(track, start, src, n, gain, h=100, m=100, end=100):
        for x, y, v in [
            (303, 9, track),
            (309, 9, start),
            (303, 15, src),
            (309, 15, n),
            (303, 21, gain),
            (300, 37, h),
            (304, 37, m),
            (308, 37, end),
        ]:
            num(x, y, v)
        press(300, 44)

    def curve(j, n):
        return a.getCellRangeByPosition(12, 2 + j, 11 + n, 2 + j).DataArray[0]

    assert len(set(pixels(s))) > 100 and len(set(pixels(s)[::288])) > 5
    assert (
        s.getCellByPosition(13, 66).Value == 1
        and f.getCellByPosition(115, 6).Value == 2
    )
    assert abs(curve(2, 24)[10] - 1000 / 23) < 0.01
    original = pixels(s)
    press(214, 58)
    assert pixels(s) == original, "Saved demo preview differs from Basic output"
    out = export("demo.mp4")
    probe(out, 240)
    rgb = command(
        "-i", out, "-vf", "scale=96:54:flags=area,format=rgb24", "-f", "rawvideo", "-"
    )

    def comp(t, arr):
        p = rgb[t * 15552 : (t + 1) * 15552]
        e = sum(abs(i - j) for i, j in zip(p, arr)) / len(p)
        print("Demo frame", t, "MAE", round(e, 2))
        assert e < 4

    comp(24, original)
    assert s.getCellByPosition(195, 2).String == "PROOF 720p"
    press(195, 2)
    comp(24, pixels(s))
    for i in [0, 107, 109, 120, 131, 132, 169, 170, 191, 207, 229, 230, 239]:
        seek(i)
        comp(i, pixels(s))
    press(12, 58)
    before = time.monotonic()
    press(102, 58)
    seconds = time.monotonic() - before
    print("play duration", seconds)
    assert seconds > 2.92
    assert state(0)[2] == 71
    comp(71, pixels(s))
    press(260, 58)
    assert state(0)[2] == 239
    press(56, 58)
    assert state(0)[2] == 238
    press(168, 58)
    assert state(0)[2] == 239
    press(245, 60)
    assert state(0)[2] == 288
    press(12, 60)
    assert state(0)[2] == 0
    press(8, 43)
    assert state(0)[3] == 1
    press(0, 43)
    assert state(0)[3] == 0
    press(0, 64)
    assert s.getCellByPosition(303, 9).Value == 2
    press(2, 8)
    assert state(0)[1] == 2
    press(300, 66)
    assert state(0)[0] == 1
    generate()
    # Also exercise the real file-drop callback with an in-process UNO transfer.
    check_drop(d)
    press(306, 60)
    assert state(1)[0] == "" and state(51)[0] == ""
    assert max(pixels(s)) < 3
    press(0, 58)
    assert state(1)[0] == 1 and state(51)[0] == "@0"
    press(306, 60)
    path(6, 73, "/no/such/path.mp4")
    press(303, 73, fail=True)
    load("A's cut.mkv")
    assert state(51)[2:5] == (96, 1, 1), state(51)
    place(1, 0, 1, 65, 100)
    assert state(1)[:6] == (1, 1, 0, 1, 65, 100)
    seek(4)
    press(300, 51)
    assert state(1)[2:5] == (4, 5, 61), state(1)
    seek(51)
    press(306, 51)
    assert state(1)[2:5] == (4, 5, 48), state(1)
    load("Sky blue.mkv")
    place(1, 52, 4, 48, 60)
    num(309, 21, 12)
    press(300, 60)
    assert state(2)[2] == 40
    assert abs(curve(2, 12)[6] - 600 / 11) < 0.01
    d.CurrentController.setActiveSheet(f)
    press(29, 6, f)
    assert d.CurrentController.ActiveSheet.Name == "Studio"
    press(300, 58)
    assert state(1)[4] == 24 and state(3)[2:5] == (28, 29, 24)
    press(12 + 7, 66)
    press(306, 58)
    assert state(3)[2] == 4 and state(2)[2] == 16 and state(1)[0] == "", state(3)
    press(0, 58)
    assert state(1)[4] == 24 and state(3)[2] == 28 and state(2)[2] == 40
    press(2, 8)
    place(2, 10, 12, 21, 0, 0, 50, 20)
    s.getCellByPosition(304, 37).Formula = "=40*2"
    press(306, 44)
    assert state(4)[7] == 80
    expected = curve(4, 21)
    seek(19)
    press(300, 58)
    assert curve(4, 9) + curve(5, 12) == expected
    press(0, 58)
    seek(20)
    original = pixels(s)
    a.getCellByPosition(7, 6).Value = 0
    press(214, 58)
    assert pixels(s) != original
    a.getCellByPosition(7, 6).Value = 80
    press(214, 58)
    assert pixels(s) == original
    num(309, 15, 110)
    press(306, 44, fail=True)
    assert state(4)[4] == 21
    press(12 + 12, 64)
    press(6, 58)
    assert state(4)[0] == ""
    press(0, 58)
    assert state(4)[0] == 2
    load("room.wav")
    assert state(53)[2:5] == (48, 0, 1)
    place(4, 60, 6, 24, 40)
    assert state(5)[:6] == (3, 4, 60, 6, 24, 40)
    press(12 + 18, 64)
    assert state(0)[0] == 4
    previews = {}
    for t in [0, 4, 13, 20, 26, 29, 34, 40, 43, 46, 51, 52, 87]:
        seek(t)
        previews[t] = pixels(s)
    out = export("timeline's mix.mp4")
    old = Path(out).stat().st_mtime_ns
    press(300, 0, fail=True)
    assert old == Path(out).stat().st_mtime_ns
    compare(out, previews, curve(4, 21))
    press(2, 8)
    place(3, 310, 0, 15, 0)
    assert f.getCellByPosition(311, 4).Value > 0
    press(0, 58)
    assert f.getCellByPosition(311, 4).String == ""
    press(2, 13)
    place(5, 11, 2, 16, 0)
    assert f.getCellByPosition(12, 8).Value > 0
    press(0, 58)
    assert f.getCellByPosition(12, 8).String == ""
    seek(19)
    d.storeToURL(url("session.ods"), (pv("FilterName", "calc8"), pv("Overwrite", True)))
    saved = doc("session.ods")
    try:
        assert pixels(saved.Sheets[0]) == pixels(s)
        assert (
            saved.Sheets[4].getCellRangeByName("A2:K8").DataArray
            == b.getCellRangeByName("A2:K8").DataArray
        )
        assert macro(saved, "ClickCell", saved.Sheets[0].getCellByPosition(0, 58))
        assert saved.Sheets[4].getCellRangeByName("A6").String == ""
        print("REOPEN AND UNDO PASSED")
    finally:
        saved.close(True)
    check_timing(press, load, place, seek, export, s, a)
    print("ALL TESTS PASSED", flush=True)


if __name__ == "__main__":
    if not __debug__:
        raise SystemExit("Run without -O so assertions are enabled")
    workbook = (ROOT / "dist" if "--dist" in sys.argv else ROOT) / "Kinetic-Cut.ods"
    structure(workbook)
    with isolated_calc() as open_workbook:
        book = open_workbook(workbook)
        try:
            run(book, open_workbook)
        finally:
            book.close(True)
