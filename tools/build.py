"""Repack the Calc workbook with the reviewed Basic module from src/."""

from argparse import ArgumentParser
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "Kinetic-Cut.ods"
MODULE = "Basic/Standard/Studio.xml"
SOURCE = ROOT / "src" / "Studio.bas"
OUTPUT = ROOT / "dist" / WORKBOOK.name


def build(check=False):
    source = SOURCE.read_text(encoding="utf-8")
    with ZipFile(WORKBOOK) as template:
        existing = template.read(MODULE)
        if check:
            if ET.fromstring(existing).text != source:
                raise SystemExit("The workbook and src/Studio.bas differ.")
            print("Basic source matches the workbook.")
            return
        prefix, delimiter, _ = existing.partition(b'script:language="StarBasic">')
        if not delimiter:
            raise ValueError("Unexpected Basic module header")
        body = escape(source, {'"': "&quot;", "'": "&apos;"}).encode()
        updated = prefix + delimiter + body + b"</script:module>"
        if ET.fromstring(updated).text != source:
            raise ValueError("Module failed XML round trip")
        OUTPUT.parent.mkdir(exist_ok=True)
        with ZipFile(OUTPUT, "w") as out:
            # Preserve the original order, compression and native Calc extensions.
            for entry in template.infolist():
                data = updated if entry.filename == MODULE else template.read(entry)
                out.writestr(entry, data)
    print(OUTPUT)


if __name__ == "__main__":
    args = ArgumentParser(description=__doc__)
    args.add_argument(
        "--check", action="store_true", help="compare source without writing"
    )
    build(args.parse_args().check)
