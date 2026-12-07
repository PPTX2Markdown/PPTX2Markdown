"""Check whether kordoc reads a slide in the order its shapes are stored in the XML.

Run after ``reading_order.py --keep DIR`` with kordoc among the converters. For every
case it compares the text paragraphs of slide 1 in document order (groups opened in
place, as kordoc's ``walkShapes`` does) with the text blocks of kordoc's own result
(``CASE.kordoc.raw.json``), and writes the comparison as JSON.

    python benchmarks/kordoc_xml_order.py DIR --out results/kordoc_xml_order.json
"""

from __future__ import annotations

import argparse
import json
import zipfile
from pathlib import Path

from lxml import etree

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"


def _words(text: str) -> str:
    return " ".join(text.split())


def xml_order(deck: Path) -> list[str]:
    with zipfile.ZipFile(deck) as archive:
        root = etree.fromstring(archive.read("ppt/slides/slide1.xml"))
    tree = root.find(f".//{{{P}}}spTree")
    paragraphs = []
    for shape in tree.iter(f"{{{P}}}sp"):
        for paragraph in shape.iter(f"{{{A}}}p"):
            text = _words("".join(node.text or "" for node in paragraph.iter(f"{{{A}}}t")))
            if text:
                paragraphs.append(text)
    return paragraphs


def kordoc_order(raw: Path) -> list[str]:
    blocks = json.loads(raw.read_text(encoding="utf-8"))["blocks"]
    return [
        _words(block["text"])
        for block in blocks
        if block.get("type") in {"paragraph", "heading", "list"} and block.get("text")
    ]


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("directory", type=Path, help="The --keep directory of reading_order.py")
    parser.add_argument("--out", type=Path, help="Write the comparison here as JSON")
    args = parser.parse_args(argv)

    cases = {}
    for deck in sorted(args.directory.glob("*.pptx")):
        raw = args.directory / f"{deck.stem}.kordoc.raw.json"
        if not raw.exists():
            continue
        stored, read = xml_order(deck), kordoc_order(raw)
        cases[deck.stem] = {"identical": stored == read, "xml_order": stored, "kordoc_order": read}
        print(f"{deck.stem:22s} same as XML order: {stored == read}")
    identical = sum(case["identical"] for case in cases.values())
    print(f"{identical}/{len(cases)} cases read in XML order")
    if args.out:
        args.out.write_text(
            json.dumps(
                {"identical": identical, "total": len(cases), "cases": cases},
                indent=2,
                ensure_ascii=False,
            )
            + "\n",
            encoding="utf-8",
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
