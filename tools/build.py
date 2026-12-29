"""Repack the Calc workbook with the reviewed Basic module from src/."""

from argparse import ArgumentParser
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "Kinetic-Cut.ods"
MODULES = ("Studio", "Mpeg")
OUTPUT = ROOT / "dist" / WORKBOOK.name


def build(check=False):
    updated = {}
    with ZipFile(WORKBOOK) as template:
        for name in MODULES:
            filename = f"Basic/Standard/{name}.xml"
            source = (ROOT / "src" / f"{name}.bas").read_text(encoding="utf-8")
            existing = template.read(filename)
            if check:
                if ET.fromstring(existing).text != source:
                    raise SystemExit(f"The workbook and src/{name}.bas differ.")
                continue
            prefix, delimiter, _ = existing.partition(b'script:language="StarBasic">')
            if not delimiter:
                raise ValueError("Unexpected Basic module header")
            body = escape(source, {'"': "&quot;", "'": "&apos;"}).encode()
            updated[filename] = prefix + delimiter + body + b"</script:module>"
            if ET.fromstring(updated[filename]).text != source:
                raise ValueError("Module failed XML round trip")
        if check:
            print("Basic sources match the workbook.")
            return
        OUTPUT.parent.mkdir(exist_ok=True)
        with ZipFile(OUTPUT, "w") as out:
            # Preserve the original order, compression and native Calc extensions.
            for entry in template.infolist():
                data = updated.get(entry.filename)
                out.writestr(entry, template.read(entry) if data is None else data)
    print(OUTPUT)


if __name__ == "__main__":
    args = ArgumentParser(description=__doc__)
    args.add_argument(
        "--check", action="store_true", help="compare source without writing"
    )
    build(args.parse_args().check)
