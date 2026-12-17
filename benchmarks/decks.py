"""Build one small PowerPoint deck per feature, with python-pptx.

Each case pairs a deck with a check on the Markdown a converter produced from
it. Decks are generated, not stored, so anyone can rebuild and inspect them.

A check returns None when the Markdown passes, or one line saying why it fails;
`report.py` shows that line next to each converter's output.
"""

from __future__ import annotations

import copy
import io
import re
import struct
import zipfile
import zlib
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"


@dataclass(frozen=True)
class Case:
    name: str
    feature: str
    build: Callable[[Path], None]
    check: Callable[[str], str | None]  # None: passes; otherwise why it fails
    # For the per-case pages (report.py): what is tested and why it matters,
    # what the check accepts, and one Markdown that would pass.
    about: str = ""
    passes_when: str = ""
    example: str = ""


def _png() -> bytes:
    def chunk(kind: bytes, data: bytes) -> bytes:
        body = kind + data
        return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body))

    raw = b"\x00\xff\x00\x00" * 1
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", zlib.compress(raw))
        + chunk(b"IEND", b"")
    )


def _blank(prs: Presentation):
    return prs.slides.add_slide(prs.slide_layouts[6])


def _box(slide, text: str, x: float, y: float, w: float = 4, h: float = 1):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    shape.text_frame.text = text
    return shape


def _lines(markdown: str) -> list[str]:
    return [line.strip() for line in markdown.splitlines() if line.strip()]


def _table_rows(markdown: str) -> list[list[str]]:
    rows = []
    for line in _lines(markdown):
        if line.startswith("|") and not re.fullmatch(r"\|[\s:|-]+\|", line):
            cells = re.split(r"(?<!\\)\|", line.strip("|"))
            rows.append([cell.strip() for cell in cells])
    return rows


# --- cases -----------------------------------------------------------------


def build_slide_boundaries(path: Path) -> None:
    prs = Presentation()
    for word in ("alpha", "beta", "gamma"):
        _box(_blank(prs), f"Topic {word}", 1, 1)
    prs.save(path)


def check_slide_boundaries(markdown: str) -> str | None:
    markers = re.findall(
        r"(?im)^(?:\[Page_\d+\]|<!--\s*slide number:\s*\d+\s*-->|#+\s*slide\s*\d+)", markdown
    )
    if len(markers) < 3:
        return f"{len(markers)} slide markers for 3 slides"
    return None


def build_title(path: Path) -> None:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = "Quarterly Review"
    _box(slide, "Body text", 1, 3)
    prs.save(path)


def check_title(markdown: str) -> str | None:
    if any(re.match(r"^#{1,6}\s+Quarterly Review", line) for line in _lines(markdown)):
        return None
    if "Quarterly Review" in markdown:
        return "the title is there, but as plain text, not a heading"
    return "the title is missing"


def build_two_columns(path: Path) -> None:
    prs = Presentation()
    slide = _blank(prs)
    # Two text columns whose paragraphs are staggered, so no line runs across both
    # columns; drawn out of reading order on purpose.
    _box(slide, "Right first", 5.2, 1.5)
    _box(slide, "Left second", 0.5, 2.6)
    _box(slide, "Left first", 0.5, 1.0)
    _box(slide, "Right second", 5.2, 2.3)
    prs.save(path)


def check_two_columns(markdown: str) -> str | None:
    order = ["Left first", "Left second", "Right first", "Right second"]
    positions = {text: markdown.find(text) for text in order}
    missing = [text for text, p in positions.items() if p < 0]
    if missing:
        return "missing: " + ", ".join(missing)
    found = sorted(order, key=positions.__getitem__)
    if found != order:
        return "read as " + " → ".join(found)
    return None


def build_nested_list(path: Path) -> None:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Plan"
    body = slide.placeholders[1].text_frame
    body.text = "Phase one"
    for text, level in (("Design", 1), ("Build", 1), ("Phase two", 0)):
        paragraph = body.add_paragraph()
        paragraph.text = text
        paragraph.level = level
    prs.save(path)


def check_nested_list(markdown: str) -> str | None:
    raw = markdown.splitlines()
    top = next((line for line in raw if re.match(r"^\s*[-*+]\s+Phase one", line)), None)
    child = next((line for line in raw if re.match(r"^\s*[-*+]\s+Design", line)), None)
    if top is None or child is None:
        return "the items are not Markdown list items"
    indent = lambda line: len(line) - len(line.lstrip())  # noqa: E731
    if indent(child) <= indent(top):
        return "“Design” is not indented under “Phase one”"
    return None


def build_hyperlink(path: Path) -> None:
    prs = Presentation()
    paragraph = _box(_blank(prs), "", 1, 1).text_frame.paragraphs[0]
    run = paragraph.add_run()
    run.text = "documentation"
    run.hyperlink.address = "https://example.com/docs"
    prs.save(path)


def check_hyperlink(markdown: str) -> str | None:
    if "[documentation](https://example.com/docs)" in markdown:
        return None
    if "https://example.com/docs" not in markdown:
        return "the link address is dropped"
    return "the address is there, but not as a Markdown link on “documentation”"


def build_bold(path: Path) -> None:
    prs = Presentation()
    paragraph = _box(_blank(prs), "", 1, 1).text_frame.paragraphs[0]
    plain = paragraph.add_run()
    plain.text = "Revenue grew "
    bold = paragraph.add_run()
    bold.text = "12 percent"
    bold.font.bold = True
    prs.save(path)


def check_bold(markdown: str) -> str | None:
    if re.search(r"(\*\*|__)12 percent\1", markdown):
        return None
    return "“12 percent” is not bold" if "12 percent" in markdown else "the text is missing"


def build_escaping(path: Path) -> None:
    prs = Presentation()
    slide = _blank(prs)
    _box(slide, "# not a heading", 1, 1)
    _box(slide, "<script>alert(1)</script>", 1, 2.5)
    prs.save(path)


def check_escaping(markdown: str) -> str | None:
    if "not a heading" not in markdown or "alert(1)" not in markdown:
        return "the typed text is missing"
    if any(re.match(r"^#\s+not a heading", line) for line in markdown.splitlines()):
        return "the typed “#” became a real heading"
    if re.search(r"(?<!\\)<script>", markdown):
        return "the typed <script> tag is left as live HTML"
    return None


def build_table(path: Path) -> None:
    prs = Presentation()
    slide = _blank(prs)
    table = slide.shapes.add_table(3, 3, Inches(1), Inches(1), Inches(6), Inches(1.5)).table
    values = [["Region", "Q1", "Q2"], ["Seoul", "10", "12"], ["Busan", "7", "a|b"]]
    for r, row in enumerate(values):
        for c, value in enumerate(row):
            table.cell(r, c).text = value
    prs.save(path)


def check_table(markdown: str) -> str | None:
    rows = _table_rows(markdown)
    if not rows:
        return "no pipe table"
    if len(rows) != 3 or any(len(row) != 3 for row in rows):
        return f"pipe table is not 3×3 (row widths {[len(row) for row in rows]})"
    if rows[0] != ["Region", "Q1", "Q2"]:
        return f"header row is {rows[0]}"
    if rows[2][2] not in {r"a\|b", "a|b"}:
        return f"the cell “a|b” reads as {rows[2][2]!r}"
    return None


def build_merged(path: Path) -> None:
    prs = Presentation()
    slide = _blank(prs)
    table = slide.shapes.add_table(4, 3, Inches(1), Inches(1), Inches(6), Inches(2)).table
    values = [
        ["Region", "Sales", ""],
        ["Seoul", "10", "12"],
        ["", "11", "13"],
        ["Busan", "7", "8"],
    ]
    for r, row in enumerate(values):
        for c, value in enumerate(row):
            table.cell(r, c).text = value
    table.cell(0, 1).merge(table.cell(0, 2))
    table.cell(1, 0).merge(table.cell(2, 0))
    prs.save(path)


def check_merged(markdown: str) -> str | None:
    rows = _table_rows(markdown)
    if not rows:
        return "no pipe table" + (" (an HTML table instead)" if "<table" in markdown else "")
    if len(rows) != 4 or any(len(row) != 3 for row in rows):
        return f"pipe table is not 4×3 (row widths {[len(row) for row in rows]})"
    # The second Seoul row must still say which region it belongs to.
    if rows[2][0].strip("*") != "Seoul":
        return f"the second Seoul row starts with {rows[2][0]!r}, so it has lost its region"
    if rows[2][1:] != ["11", "13"]:
        return f"the second Seoul row's values are {rows[2][1:]}"
    return None


def _math_paragraph() -> etree._Element:
    """A paragraph holding the equation E = mc^2, as PowerPoint writes it."""

    paragraph = etree.Element(f"{{{A}}}p", nsmap={"a": A, "a14": A14, "m": M})
    math = etree.SubElement(
        etree.SubElement(etree.SubElement(paragraph, f"{{{A14}}}m"), f"{{{M}}}oMathPara"),
        f"{{{M}}}oMath",
    )
    run = etree.SubElement(math, f"{{{M}}}r")
    etree.SubElement(run, f"{{{M}}}t").text = "E=m"
    power = etree.SubElement(math, f"{{{M}}}sSup")
    for tag, text in (("e", "c"), ("sup", "2")):
        part_run = etree.SubElement(etree.SubElement(power, f"{{{M}}}{tag}"), f"{{{M}}}r")
        etree.SubElement(part_run, f"{{{M}}}t").text = text
    return paragraph


def build_math(path: Path) -> None:
    """PowerPoint wraps a shape with an equation in mc:AlternateContent: the a14
    choice has the equation, the fallback a copy without it (really a picture)."""

    prs = Presentation()
    shape = _box(_blank(prs), "Energy", 1, 1)
    element = shape._element
    fallback = copy.deepcopy(element)
    element.txBody.append(_math_paragraph())
    tree = element.getparent()
    index = tree.index(element)
    alternate = etree.Element(f"{{{MC}}}AlternateContent", nsmap={"mc": MC, "a14": A14})
    etree.SubElement(alternate, f"{{{MC}}}Choice", Requires="a14").append(element)
    etree.SubElement(alternate, f"{{{MC}}}Fallback").append(fallback)
    tree.insert(index, alternate)
    prs.save(path)


def check_math(markdown: str) -> str | None:
    # Equivalent LaTeX spellings ("mc^{2}", "m{c}^{2}", "m c^2") compare equal.
    if "E=mc^2" in re.sub(r"[\s{}]", "", markdown):
        return None
    return "no E = mc² in LaTeX" + (
        "" if "Energy" in markdown else "; the slide text is missing too"
    )


def build_notes(path: Path) -> None:
    prs = Presentation()
    slide = _blank(prs)
    _box(slide, "Visible text", 1, 1)
    slide.notes_slide.notes_text_frame.text = "Remember the Seoul office"
    prs.save(path)


def check_notes(markdown: str) -> str | None:
    return None if "Remember the Seoul office" in markdown else "the speaker notes are dropped"


def build_hidden(path: Path) -> None:
    prs = Presentation()
    _box(_blank(prs), "Shown slide", 1, 1)
    hidden = _blank(prs)
    _box(hidden, "Backup material", 1, 1)
    hidden._element.set("show", "0")
    prs.save(path)


def check_hidden(markdown: str) -> str | None:
    index = markdown.find("Backup material")
    if index < 0:
        return "the hidden slide is dropped"
    window = markdown[max(0, index - 200) : index].casefold()
    if "hidden" not in window:
        return "the hidden slide is shown like any other slide"
    return None


def build_image_alt(path: Path) -> None:
    prs = Presentation()
    picture = _blank(prs).shapes.add_picture(io.BytesIO(_png()), Inches(1), Inches(1))
    picture._element.nvPicPr.cNvPr.set("descr", "Revenue by quarter chart")
    prs.save(path)


def check_image_alt(markdown: str) -> str | None:
    return None if "Revenue by quarter chart" in markdown else "the alt text is dropped"


def build_chart(path: Path) -> None:
    prs = Presentation()
    data = CategoryChartData()
    data.categories = ["North", "South"]
    data.add_series("Units", (14, 23))
    _blank(prs).shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1), Inches(6), Inches(4), data
    )
    prs.save(path)


def check_chart(markdown: str) -> str | None:
    missing = [text for text in ("North", "South", "14", "23") if text not in markdown]
    return "missing: " + ", ".join(missing) if missing else None


def build_group(path: Path) -> None:
    prs = Presentation()
    group = _blank(prs).shapes.add_group_shape()
    box = group.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1))
    box.text_frame.text = "Inside a group"
    prs.save(path)


def check_group(markdown: str) -> str | None:
    return None if "Inside a group" in markdown else "the grouped text is dropped"


def build_empty(path: Path) -> None:
    Presentation().save(path)


def check_empty(markdown: str) -> str | None:
    return None  # converting without an error is the check


def build_font_size_heading(path: Path) -> None:
    prs = Presentation()
    slide = _blank(prs)
    title = _box(slide, "Market Overview", 0.5, 0.3, 8, 1)
    title.text_frame.paragraphs[0].runs[0].font.size = Pt(36)
    body = _box(slide, "Demand rose in every region this year.", 0.5, 2, 8, 1)
    body.text_frame.paragraphs[0].runs[0].font.size = Pt(16)
    prs.save(path)


def check_font_size_heading(markdown: str) -> str | None:
    if any(re.match(r"^#{1,6}\s+Market Overview", line) for line in _lines(markdown)):
        return None
    if "Market Overview" in markdown:
        return "“Market Overview” is plain text, not a heading"
    return "the text is missing"


def build_two_content(path: Path) -> None:
    # The standard master numbers its date placeholder 2, like the layout's second column.
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[3])
    slide.shapes.title.text = "Options"
    slide.placeholders[1].text = "Build in house"
    slide.placeholders[2].text = "Buy a platform"
    prs.save(path)


def check_two_content(markdown: str) -> str | None:
    missing = [text for text in ("Build in house", "Buy a platform") if text not in markdown]
    return "missing: " + ", ".join(missing) if missing else None


def build_stacked_cell(path: Path) -> None:
    # A narrow header typed upright, one character per line ("\v" is a line break).
    prs = Presentation()
    shape = _blank(prs).shapes.add_table(2, 2, Inches(1), Inches(1), Inches(4), Inches(1))
    cells = {(0, 0): "구\v분", (0, 1): "값", (1, 0): "매출", (1, 1): "10"}
    for (row, column), text in cells.items():
        shape.table.cell(row, column).text = text
    prs.save(path)


def check_stacked_cell(markdown: str) -> str | None:
    rows = _table_rows(markdown)
    if any(row and row[0] == "구분" for row in rows):
        return None
    if "\v" in markdown:
        return "the cell keeps a raw line break (\\v), which splits the table row in two"
    if not rows:
        return "no pipe table" + (" (an HTML table instead)" if "<table" in markdown else "")
    return f"the header cell reads as {rows[0][0]!r}, not 구분"


_STRICT = {
    b"http://schemas.openxmlformats.org/" + transitional: b"http://purl.oclc.org/ooxml/" + strict
    for transitional, strict in (
        (b"presentationml/2006/main", b"presentationml/main"),
        (b"drawingml/2006/main", b"drawingml/main"),
        (b"officeDocument/2006/relationships", b"officeDocument/relationships"),
    )
}


def build_strict(path: Path) -> None:
    """The title deck saved with ISO 29500 Strict namespaces ("Strict Open XML")."""

    build_title(path)
    original = path.read_bytes()
    with zipfile.ZipFile(io.BytesIO(original)) as source, zipfile.ZipFile(path, "w") as target:
        for info in source.infolist():
            data = source.read(info)
            if info.filename.endswith((".xml", ".rels")):
                for transitional, strict in _STRICT.items():
                    data = data.replace(transitional, strict)
            target.writestr(info, data)


def check_strict(markdown: str) -> str | None:
    missing = [text for text in ("Quarterly Review", "Body text") if text not in markdown]
    return "missing: " + ", ".join(missing) if missing else None


CASES: tuple[Case, ...] = (
    Case(
        "slide-boundaries",
        "Each slide is delimited",
        build_slide_boundaries,
        check_slide_boundaries,
        about="Three slides, one text box each. A retriever that splits or cites by slide needs to see where one slide ends and the next begins.",
        passes_when="At least three slide markers: `[Page_N]`, `<!-- Slide number: N -->` or a `# Slide N` heading.",
        example="[Page_1]\n\nTopic alpha\n\n[Page_2]\n\nTopic beta\n\n[Page_3]\n\nTopic gamma",
    ),
    Case(
        "title",
        "Title placeholder becomes a heading",
        build_title,
        check_title,
        about="A Title Only slide whose title placeholder says “Quarterly Review”. The title is the slide's topic, so it should become a Markdown heading that chunkers and readers can use.",
        passes_when="A line `#…# Quarterly Review` (heading level 1 to 6).",
        example="# Quarterly Review\n\nBody text",
    ),
    Case(
        "font-size-heading",
        "Large first text box becomes a heading",
        build_font_size_heading,
        check_font_size_heading,
        about="No title placeholder: a 36 pt text box at the top and a 16 pt body box. Many real decks are built from plain text boxes, so the heading has to be inferred from size and position.",
        passes_when="A line `#…# Market Overview`.",
        example="# Market Overview\n\nDemand rose in every region this year.",
    ),
    Case(
        "two-columns",
        "Two-column reading order",
        build_two_columns,
        check_two_columns,
        about="Two columns of text boxes, stored in the file in a shuffled order (right first, then left). A reader goes down the left column, then the right; Markdown that follows the file order mixes them.",
        passes_when="The four texts appear in the order Left first, Left second, Right first, Right second.",
        example="Left first\n\nLeft second\n\nRight first\n\nRight second",
    ),
    Case(
        "nested-list",
        "Nested bullet levels",
        build_nested_list,
        check_nested_list,
        about="A bulleted body with level-1 items (Design, Build) under level-0 items (Phase one, Phase two). Flattening the levels loses which step belongs to which phase.",
        passes_when="“Phase one” and “Design” are Markdown list items, and “Design” is indented more.",
        example="- Phase one\n  - Design\n  - Build\n- Phase two",
    ),
    Case(
        "hyperlink",
        "Hyperlinks",
        build_hyperlink,
        check_hyperlink,
        about="The word “documentation” is a hyperlink to https://example.com/docs.",
        passes_when="`[documentation](https://example.com/docs)` appears.",
        example="[documentation](https://example.com/docs)",
    ),
    Case(
        "bold",
        "Bold runs",
        build_bold,
        check_bold,
        about="One paragraph, “Revenue grew **12 percent**”, where only the number is bold. Emphasis often marks the key figure.",
        passes_when="`**12 percent**` or `__12 percent__`.",
        example="Revenue grew **12 percent**",
    ),
    Case(
        "escaping",
        "Typed Markdown/HTML stays literal",
        build_escaping,
        check_escaping,
        about="Text boxes whose text is literally `# not a heading` and `<script>alert(1)</script>`. Text the author typed must not turn into Markdown structure or live HTML.",
        passes_when="Both texts are kept, no line starts with an unescaped `# not a heading`, and there is no unescaped `<script>`.",
        example="\\# not a heading\n\n\\<script>alert(1)\\</script>",
    ),
    Case(
        "table",
        "Tables (incl. a pipe in a cell)",
        build_table,
        check_table,
        about="A 3×3 table; one cell holds `a|b`. A pipe inside a cell must be escaped, or the Markdown table gains a column.",
        passes_when="A 3×3 pipe table with header Region | Q1 | Q2, and the last cell reads `a\\|b`.",
        example="| Region | Q1 | Q2 |\n| --- | --- | --- |\n| Seoul | 10 | 12 |\n| Busan | 7 | a\\|b |",
    ),
    Case(
        "merged-cells",
        "Merged cells keep row meaning",
        build_merged,
        check_merged,
        about="A 4×3 table: “Sales” spans two columns, “Seoul” spans two rows. In a pipe table, the second Seoul row must still say Seoul, or a chunk with that row no longer says which region 11 and 13 belong to.",
        passes_when="A 4×3 pipe table whose third row is Seoul | 11 | 13. (HTML tables with rowspan fail here; the format-tolerant view on the summary page reads them as pipe rows.)",
        example="| Region | Sales | Sales |\n| --- | --- | --- |\n| Seoul | 10 | 12 |\n| Seoul | 11 | 13 |\n| Busan | 7 | 8 |",
    ),
    Case(
        "math",
        "Equations (OMML) as LaTeX",
        build_math,
        check_math,
        about="A text box “Energy” plus the equation E = mc², stored as PowerPoint stores it: Office Math (OMML), with a fallback for readers without it. LibreOffice, which drew the picture below, shows the fallback, so the equation is not in the picture.",
        passes_when="`E=mc^2` appears once spaces and braces are removed (so `m{c}^{2}` counts).",
        example="Energy\n\n$$\nE=mc^{2}\n$$",
    ),
    Case(
        "notes",
        "Speaker notes",
        build_notes,
        check_notes,
        about="A slide with “Visible text” and the speaker notes “Remember the Seoul office”. Notes often hold the explanation the slide leaves out.",
        passes_when="The notes text appears.",
        example="Visible text\n\nRemember the Seoul office",
    ),
    Case(
        "hidden",
        "Hidden slides are marked",
        build_hidden,
        check_hidden,
        about="Two slides; the second, “Backup material”, is hidden. A reader should be able to tell (and filter) hidden content.",
        passes_when="“Backup material” appears and the word “hidden” is within 200 characters before it.",
        example="[Page_2]\n\n<!-- hidden: true -->\n\nBackup material",
    ),
    Case(
        "image-alt",
        "Image alt text",
        build_image_alt,
        check_image_alt,
        about="A picture whose alt text is “Revenue by quarter chart”. Alt text is often the only text about an image.",
        passes_when="The alt text appears.",
        example="![Revenue by quarter chart](media/image1.png)",
    ),
    Case(
        "chart",
        "Chart data",
        build_chart,
        check_chart,
        about="A column chart: series Units, North 14 and South 23. Native charts keep their numbers in the file; a picture of the chart would not.",
        passes_when="North, South, 14 and 23 all appear.",
        example="| | Units |\n| --- | --- |\n| North | 14 |\n| South | 23 |",
    ),
    Case(
        "group",
        "Text inside grouped shapes",
        build_group,
        check_group,
        about="A text box “Inside a group” inside a group shape.",
        passes_when="The text appears.",
        example="Inside a group",
    ),
    Case(
        "empty",
        "Deck without slides",
        build_empty,
        check_empty,
        about="A valid deck with no slides at all.",
        passes_when="The converter returns without an error (any output passes).",
        example="",
    ),
    Case(
        "two-content",
        "Second column of a Two Content layout",
        build_two_content,
        check_two_content,
        about="A Two Content slide: “Build in house” left, “Buy a platform” right. The default master numbers its date placeholder like the second column, which can hide the right column.",
        passes_when="Both texts appear.",
        example="# Options\n\nBuild in house\n\nBuy a platform",
    ),
    Case(
        "stacked-cell",
        "Header typed one character per line",
        build_stacked_cell,
        check_stacked_cell,
        about="A narrow header cell typed upright, 구 / 분 with a line break between the characters (common in Korean tables). Kept as is, the header becomes “구 분” or “구<br>분” and no longer matches the word 구분.",
        passes_when="A pipe-table row whose first cell is exactly 구분.",
        example="| 구분 | 값 |\n| --- | --- |\n| 매출 | 10 |",
    ),
    Case(
        "strict",
        "Strict Open XML deck",
        build_strict,
        check_strict,
        about="The title deck saved with ISO 29500 Strict namespaces (PowerPoint's “Strict Open XML Presentation”).",
        passes_when="Both “Quarterly Review” and “Body text” appear.",
        example="# Quarterly Review\n\nBody text",
    ),
)


def build_large(path: Path, slides: int = 300) -> None:
    """A deck for timing: text, a table and a chart on every slide."""

    source = Presentation()
    layout = source.slide_layouts[5]
    for index in range(slides):
        slide = source.slides.add_slide(layout)
        slide.shapes.title.text = f"Section {index + 1}"
        _box(slide, f"Notes for section {index + 1}\nSecond line", 0.5, 1.5, 4, 1)
        table = slide.shapes.add_table(3, 3, Inches(5), Inches(1.5), Inches(4), Inches(1)).table
        for r in range(3):
            for c in range(3):
                table.cell(r, c).text = f"{r}-{c}"
    source.save(path)


__all__ = ["CASES", "Case", "build_large"]
