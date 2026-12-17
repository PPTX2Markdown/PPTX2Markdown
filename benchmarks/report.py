"""Write one page per benchmark case: the deck, what passes, and every converter's output.

run.py calls `write_case_pages` after a run; the pages go to `results/cases/`.
With `images=True` each deck is also rendered to PNG with LibreOffice
(`soffice`) and `pdftoppm`; without it, images already in `cases/img/` are kept.
"""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path

from decks import CASES, MC, A, Case, M
from lxml import etree

SYMBOL = {"pass": "✅ pass", "fail": "❌ fail", "error": "💥 error"}
EMU_PER_INCH = 914400
NS = {"a": A, "m": M, "mc": MC}
# Export hidden slides too, so the hidden-slide case shows both slides.
PDF_FILTER = 'pdf:impress_pdf_Export:{"ExportHiddenSlides":{"type":"boolean","value":"true"}}'


def write_case_pages(report: dict, work: Path, out: Path, *, images: bool = False) -> None:
    pages = out / "cases"
    (pages / "img").mkdir(parents=True, exist_ok=True)
    for index, case in enumerate(CASES):
        deck = work / f"{case.name}.pptx"
        if images:
            _render(deck, pages / "img", case.name)
        previous = CASES[index - 1] if index else None
        following = CASES[index + 1] if index + 1 < len(CASES) else None
        page = _page(case, report, work, deck, pages, previous, following)
        (pages / f"{case.name}.md").write_text(page, encoding="utf-8")
    (pages / "README.md").write_text(_index(report), encoding="utf-8")


def _index(report: dict) -> str:
    names = list(report["versions"])
    lines = [
        "# Benchmark cases",
        "",
        "One page per row of [the summary](../results.md): the deck, what passes, and each "
        "converter's Markdown.",
        "",
        "| Case | What it checks | " + " | ".join(names) + " |",
        "| --- | --- |" + " :---: |" * len(names),
    ]
    for case in CASES:
        marks = " | ".join(SYMBOL[report["results"][case.name][n]][0] for n in names)
        lines.append(f"| [{case.feature}]({case.name}.md) | {case.passes_when} | {marks} |")
    return "\n".join(lines) + "\n"


def _page(
    case: Case,
    report: dict,
    work: Path,
    deck: Path,
    pages: Path,
    previous: Case | None,
    following: Case | None,
) -> str:
    names = list(report["versions"])
    results = report["results"][case.name]
    reasons = report.get("reasons", {}).get(case.name, {})
    tolerant = (report.get("tolerant_results") or {}).get(case.name, {})
    nav = ["[All cases](README.md)", "[Summary](../results.md)"]
    if previous:
        nav.insert(0, f"← [{previous.feature}]({previous.name}.md)")
    if following:
        nav.append(f"[{following.feature}]({following.name}.md) →")
    lines = [
        f"# {case.feature}",
        "",
        " · ".join(nav),
        "",
        "## What it checks",
        "",
        case.about,
        "",
        f"**Passes when:** {case.passes_when}",
        "",
        "## The deck",
        "",
        f"Built by `build_{_function(case)}` in [`decks.py`](../../decks.py); rebuild it "
        "with `python benchmarks/run.py --keep DIR`.",
        "",
    ]
    shots = sorted((pages / "img").glob(f"{case.name}-*.png"))
    for shot in shots:
        lines.append(f"![{case.name} slide {shot.stem.rsplit('-', 1)[1]}](img/{shot.name})")
    if shots:
        lines.append("")
        lines.append("_Rendered with LibreOffice; PowerPoint may look slightly different._")
        lines.append("")
    lines += ["What is in the file, in stored order:", "", "```text", _describe(deck), "```", ""]
    if case.example:
        lines += [
            "Markdown that would pass (one of many):",
            "",
            *_fenced(case.example),
            "",
        ]

    lines += [
        "## Results",
        "",
        "| Converter | Result | Why |",
        "| --- | --- | --- |",
    ]
    for name in names:
        why = reasons.get(name) or ""
        if results[name] == "error":
            why = _error_line(work / f"{case.name}.{name}.error.txt")
        if tolerant.get(name) and tolerant[name] != results[name]:
            why += f" (format-tolerant view: {SYMBOL[tolerant[name]]})"
        why = why.replace("|", "\\|")
        version = report["versions"][name]
        lines.append(f"| {name} {version} | {SYMBOL[results[name]]} | {why} |")
    lines += ["", "## Outputs", ""]
    for name in names:
        lines += [f"### {name} {report['versions'][name]}: {SYMBOL[results[name]]}", ""]
        if results[name] == "error":
            text = (work / f"{case.name}.{name}.error.txt").read_text(encoding="utf-8")
            lines += ["<details><summary>Traceback</summary>", "", *_fenced(text, "text")]
            lines += ["", "</details>", ""]
            continue
        markdown = (work / f"{case.name}.{name}.md").read_text(encoding="utf-8")
        # Passing outputs start folded; failing ones open, since they are what to read.
        attribute = "" if results[name] == "pass" else " open"
        count = len(markdown.splitlines())
        lines += [f"<details{attribute}><summary>Markdown ({count} lines)</summary>", ""]
        visible = _visible(markdown)
        if visible != markdown:
            lines += ["_Invisible control characters are shown as symbols (␋ is \\v)._", ""]
        lines += _fenced(visible) if markdown.strip() else ["_(empty output)_"]
        lines += ["", "</details>", ""]
    return "\n".join(lines).rstrip() + "\n"


def _visible(text: str) -> str:
    """Control characters (other than newline and tab) as Unicode control pictures."""

    return "".join(
        chr(0x2400 + ord(ch)) if ord(ch) < 32 and ch not in "\n\t" else ch for ch in text
    )


def _function(case: Case) -> str:
    return case.build.__name__.removeprefix("build_")


def _fenced(text: str, language: str = "markdown") -> list[str]:
    longest = max((len(run) for run in text.split("\n") if set(run) == {"`"}), default=0)
    ticks = 3
    while "`" * ticks in text:
        ticks += 1
    fence = "`" * max(ticks, longest + 1, 3)
    return [f"{fence}{language}", text.rstrip("\n"), fence]


def _error_line(path: Path) -> str:
    lines = [line for line in path.read_text(encoding="utf-8").splitlines() if line.strip()]
    return f"raised `{lines[-1].strip()}`" if lines else "raised an error"


def _describe(deck: Path) -> str:
    """Slides, shapes (stored order, position in inches), text and notes."""

    from pptx import Presentation

    try:
        prs = Presentation(deck)
    except Exception as exc:  # e.g. Strict Open XML, which python-pptx cannot open
        return f"(python-pptx cannot read this deck: {type(exc).__name__}; see “What it checks”)"
    if not len(prs.slides):
        return "(no slides)"
    out = []
    for number, slide in enumerate(prs.slides, 1):
        hidden = " (hidden)" if slide._element.get("show") == "0" else ""
        out.append(f"Slide {number}{hidden}, layout “{slide.slide_layout.name}”")
        for shape in slide.shapes:
            out += _shape_lines(shape, "  ")
        # python-pptx skips shapes wrapped in mc:AlternateContent (how equations are stored).
        tree = etree.ElementBase.xpath  # plain lxml, with this module's prefixes
        for alternate in tree(slide.shapes._spTree, "./mc:AlternateContent", namespaces=NS):
            text = "".join(alternate.xpath("./mc:Choice//a:t/text()", namespaces=NS))
            out.append(f"  alternate content (mc:AlternateContent), text {text!r}")
            if alternate.xpath("./mc:Choice//m:oMath", namespaces=NS):
                math = "".join(alternate.xpath("./mc:Choice//m:oMath//m:t/text()", namespaces=NS))
                out.append(
                    f"    choice: a text box with an Office Math equation (m:t text {math!r})"
                )
            out.append("    fallback: the same text box without the equation")
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text
            if notes:
                out.append(f"  notes: {notes!r}")
    return "\n".join(out)


def _shape_lines(shape, indent: str) -> list[str]:
    kind = shape.shape_type
    label = str(kind).split(".")[-1].split(" ")[0].lower() if kind is not None else "shape"
    if shape.is_placeholder:
        label = f"placeholder {shape.placeholder_format.type}".split(" (")[0].lower()
        label = label.replace("pp_placeholder.", "")
    where = ""
    if shape.left is not None and shape.top is not None:
        where = f" at ({shape.left / EMU_PER_INCH:.1f}, {shape.top / EMU_PER_INCH:.1f}) in"
    lines = [f"{indent}{label}{where}"]
    inner = indent + "  "
    if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
        for paragraph in shape.text_frame.paragraphs:
            text = "".join(run.text for run in paragraph.runs) or paragraph.text
            if not text:
                continue
            extra = []
            if paragraph.level:
                extra.append(f"level {paragraph.level}")
            sizes = {run.font.size.pt for run in paragraph.runs if run.font.size}
            if sizes:
                extra.append(f"{max(sizes):g} pt")
            if any(run.font.bold for run in paragraph.runs):
                bold = "".join(run.text for run in paragraph.runs if run.font.bold)
                extra.append(f"bold: {bold!r}")
            if any(run.hyperlink.address for run in paragraph.runs):
                link = next(r.hyperlink.address for r in paragraph.runs if r.hyperlink.address)
                extra.append(f"link: {link}")
            note = f"  [{', '.join(extra)}]" if extra else ""
            lines.append(f"{inner}{text!r}{note}")
        if etree.ElementBase.xpath(shape._element, ".//m:oMath", namespaces=NS):
            lines.append(f"{inner}+ an Office Math equation (with a picture fallback)")
    if getattr(shape, "has_table", False) and shape.has_table:
        for row in shape.table.rows:
            cells = []
            for cell in row.cells:
                if cell.is_spanned:
                    cells.append("(merged)")
                    continue
                span = ""
                if cell.is_merge_origin:
                    span = f" [spans {cell.span_height}×{cell.span_width}]"
                cells.append(repr(cell.text) + span)
            lines.append(f"{inner}| " + " | ".join(cells) + " |")
    if getattr(shape, "has_chart", False) and shape.has_chart:
        chart = shape.chart
        categories = list(chart.plots[0].categories)
        for series in chart.series:
            pairs = ", ".join(f"{c} {v:g}" for c, v in zip(categories, series.values, strict=True))
            lines.append(f"{inner}series {series.name!r}: {pairs}")
    descr = shape._element.xpath("./*[1]/p:cNvPr/@descr")
    if descr:
        lines.append(f"{inner}alt text: {descr[0]!r}")
    if kind is not None and label == "group":
        for child in shape.shapes:
            lines += _shape_lines(child, inner)
    return lines


def _render(deck: Path, folder: Path, stem: str) -> None:
    for old in folder.glob(f"{stem}-*.png"):
        old.unlink()
    if _describe(deck) == "(no slides)":
        return
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice or not shutil.which("pdftoppm"):
        raise SystemExit("--images needs LibreOffice (soffice) and pdftoppm")
    with tempfile.TemporaryDirectory() as tmp:
        result = subprocess.run(
            [soffice, "--headless", "--convert-to", PDF_FILTER, "--outdir", tmp, str(deck)],
            capture_output=True,
            timeout=120,
        )
        pdf = Path(tmp) / f"{deck.stem}.pdf"
        if result.returncode or not pdf.exists():
            return  # e.g. a deck without slides
        subprocess.run(
            ["pdftoppm", "-png", "-r", "48", str(pdf), str(folder / stem)],
            check=True,
            timeout=120,
        )
    _frame(sorted(folder.glob(f"{stem}-*.png")))


def _frame(paths: list[Path]) -> None:
    """A thin grey border, so a white slide stands out on a white page (needs Pillow)."""

    try:
        from PIL import Image, ImageOps
    except ImportError:
        return
    for path in paths:
        with Image.open(path) as image:
            framed = ImageOps.expand(image.convert("RGB"), border=1, fill="#9a9a9a")
        framed.save(path, optimize=True)
