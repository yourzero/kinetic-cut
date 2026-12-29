# Kinetic Cut

Edit video in a LibreOffice Calc spreadsheet on Linux. Each track occupies a row. Each frame gets a column. Even the preview monitor is made of cells.

[Basic compositor workbook](Kinetic-Cut.ods) · [Latest stable download](https://github.com/yourzero/kinetic-cut/releases/latest/download/Kinetic-Cut.ods) · [Inspect the Basic source](src/Studio.bas) · [View releases](https://github.com/yourzero/kinetic-cut/releases)

**Experimental Basic compositor.** Calc now blends the video layers for preview and 720p export. The ten-second demo took about four minutes to export on our test machine. Straight cuts render much faster than dissolves.

![Kinetic Cut in Calc with the media bin on the left, RGB cell preview in the center, inspector on the right and five timeline tracks below](docs/studio.png)

## Run the demo

You'll need desktop **LibreOffice Calc** on Linux and **FFmpeg** with the `libx264` and AAC encoders. Calc needs access to `ffmpeg`, `ffprobe`, `ffplay` and standard Linux utilities on its PATH. The workbook includes two video clips and a synthetic wind track.

**Review the macros before enabling them.** The workbook runs local commands to read media, generate previews, play audio and write MP4 files. Only enable macros for a copy you trust.

1. Open `Kinetic-Cut.ods` in Calc. Start on **Studio**.
2. Double-click **HOME**, then **PLAY 3 s**. The preview plays up to three seconds from the current frame.
3. Enter `120` in **Frame** and double-click **GO**. You'll land halfway through the dissolve between Ember Lake and Blue Hour.
4. To render the demo, enter an unused local `.mp4` filename in **OUTPUT PATH** and double-click **EXPORT MP4**. Existing files are left untouched.

If double-clicking **PLAY** edits its label, press **Esc** and check whether Calc blocked document macros. Reopen the file after changing its trust settings. Keep zoom at 100% for even RGB spacing.

**Upgrading from 1.0.0 on KDE Wayland?** Use the latest workbook for drag and drop. Earlier copies carry their own macros and can crash when you drop files. To keep editing an older project, use **SOURCE PATH** and **IMPORT**.

## Make your own cut

Double-click commands and timeline cells. Type values into the amber fields. The **Guide** sheet has a quick reference.

1. Save a working copy as `.ods`. Double-click **NEW CUT** to clear the sequence and bin.
2. Drag one or more local files from your file manager onto **MEDIA BIN**. Kinetic Cut skips duplicate paths and reports how many files it added. You can also paste an absolute path into **SOURCE PATH** and double-click **IMPORT**.
3. Double-click a bin entry. In **INSPECTOR**, set **Lane**, **Start**, **In** and **Length**, then double-click **+ PLACE**.
4. Double-click the clip on the timeline to select it. Change its settings and double-click **APPLY**. Use **Frames** to pick an exact frame.
5. Save the workbook to keep editing. Use **EXPORT MP4** to render the finished sequence.

**Example.** To start at the two-second mark of a source and use the next three seconds, set **In** to `48` and **Length** to `72`. Set **Start** to `0` to put that excerpt at the beginning of the timeline. All three fields use frames at 24 fps.

| Control | What it does |
| --- | --- |
| **Lane** | Video lanes 1–3 carry their source audio. V3 appears above V2 and V1. Lanes 4 and 5 are audio only. |
| **TRIM IN** / **TRIM OUT** | Trim In removes everything before the playhead. Trim Out removes everything after it. Both keep the current frame. |
| **SPLIT** | Start a second clip at the playhead. Both parts keep their original opacity timing. |
| **LIFT** / **RIPPLE** | Remove a clip. Lift leaves a gap. Ripple shifts later clips on that lane to close it. |
| **XFADE** | Select the later of two clips on one lane. Set **Fade f** to the overlap in frames. Use at least two frames and less than either clip's length. |
| **Head**, **Middle**, **Tail** | Set opacity percentages. Double-click **APPLY** to recalculate the curve. |
| **Gain %** | Set clip volume. Zero mutes the clip. Lower the gain if overlapping audio clips distort. |
| **UNDO** | Reverse the last editor action, including **NEW CUT** or a batch import. The workbook retains up to 24 actions. |

**Keep linked files in place.** The workbook stores absolute paths to imported media. Those paths can remain in undo history after **NEW CUT**. To share the editor without revealing past filenames or directory names, distribute the clean release workbook.

## How it works

The [LibreOffice Basic module](src/Studio.bas) records edits as clip positions, source offsets and durations. Splitting a clip creates another reference to the same source. The source file stays untouched.

Calc formulas on **Curves** interpolate the three opacity values for each clip. For each frame, Basic checks the video tracks from V3 down, stops at the first opaque clip and blends the visible layers from the bottom up. For example, at 25% opacity each output sample combines 75% of the underlying picture with 25% of the foreground. An opaque clip passes through without a pixel loop.

**Try it at frame 120.** In a fresh copy of the demo, go to frame 120 and change **Curves.Y5** to `=25`. Return to **Studio** and double-click **VIEW**. Blue Hour now contributes a quarter of that frame. Try `=100` to cover Ember Lake completely. Export reads the same cells. Timeline edits regenerate these formulas.

Basic mixes brightness and color samples in YUV. For the monitor, Basic converts the 96 × 54 picture to RGB and writes 15,552 numeric values into the sheet. Three conditional-formatting color scales turn adjacent red, green and blue cells into the image.

FFmpeg decodes each source separately, normalizes the frame rate, scales and pads the picture, mixes audio, encodes H.264 and AAC, and packages the MP4. Basic hands the encoder finished frames in batches of up to 96. Keep space available in your temporary directory for the current batch, the audio mix and the encoded video.

## Limits

- Up to 32 sources, 48 clips and 7,200 timeline frames (five minutes).
- There is no fixed input file size cap. You can trim a longer source to fit. Seeking far into a large file can take time.
- Three video tracks and two audio tracks. Use separate lanes for nested clips or triple overlaps.
- Preview speed depends on Calc and the source material. The monitor uses narrow RGB stripes.
- MP4 output is 1280 × 720 at 24 fps with H.264 video and 48 kHz stereo AAC audio.

## Development

The workbook in this repository doubles as the layout template. Edit [src/Studio.bas](src/Studio.bas), then run `python3 tools/build.py` to embed it in `dist/Kinetic-Cut.ods`. Run `python3 tools/build.py --check` to compare the checked-in workbook with the source.

The integration test requires Python 3 with LibreOffice’s `uno` module. It runs the workbook macros in a temporary LibreOffice profile. Run it only on a trusted checkout.

```sh
python3 tests/verify.py         # Checked-in workbook
python3 tests/verify.py --dist  # Rebuilt workbook
```

Allow several minutes for the integration tests. They call the Basic blend function directly, generate video and audio, exercise the drop listener and editor controls, and reopen a saved project. They check every pixel of an 88-frame export, measure audio across a crossfade, and check 197 frames from a 29.97 fps source across two batch boundaries. The workbook itself needs no Python.

### Native drop check

The in-process test checks transfer order. Only a real desktop drop exercises the lifetime of Qt’s file list. After changing module-level declarations or drag handlers, check Calc on KDE Wayland and X11.

1. Open a fresh copy. Drag an MP4 from Dolphin onto the preview. The status should direct you to **MEDIA BIN** and the bin should stay unchanged.
2. Drop two MP4s together on **MEDIA BIN**. Expect two new entries. Repeat the drop and expect two already linked files.
3. Double-click **UNDO** once. Both entries should disappear. Save, reopen and drop a single MP4. Check that **+ PLACE** can add it to an empty lane.
