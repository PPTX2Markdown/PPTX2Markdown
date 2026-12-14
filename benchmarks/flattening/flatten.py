"""Table flattenings compared in this experiment.

``blank``, ``header`` and ``fill`` are the production renderer
(``pptx2markdown.tables.rows_markdown``) called unchanged. ``scoped_*`` and
``html`` are experimental renderers that live only here: they read the same
Canonical Document rows (``row_span``/``col_span``/``merged_from``) and never touch
the parser or the production renderer.

Every renderer takes the same ``(rows, header_rows, caption_rows)``, so the only
thing that differs between them is how merged cells are written.
"""

from __future__ import annotations

import html
from collections.abc import Sequence
from dataclasses import dataclass

from pptx2markdown.model import TableCell
from pptx2markdown.tables import rows_markdown

Rows = Sequence[Sequence[TableCell]]

PRODUCTION = ("blank", "header", "fill")
SCOPED = ("scoped_ref", "scoped_ref_compact", "scoped_range", "scoped_inline")
POLICIES = (*PRODUCTION, *SCOPED, "html")
# The four policies of the main comparison (experiment D); the other scoped
# variants are representation alternatives (experiment C) and HTML is a
# separate output format, not a Markdown flattening.
MAIN = ("blank", "header", "fill", "scoped_ref")

UP, LEFT = "↑", "←"


@dataclass(frozen=True)
class Layout:
    """Where caption, header and body rows are, clamped exactly as rows_markdown does."""

    width: int
    caption: int
    header: int

    @property
    def body_start(self) -> int:
        return self.caption + self.header


def layout(rows: Rows, header_rows: int, caption_rows: int) -> Layout:
    width = max((len(row) for row in rows), default=0)
    caption = max(0, min(caption_rows, len(rows)))
    header = max(0, min(header_rows, len(rows) - caption))
    return Layout(width, caption, header)


def origin_of(rows: Rows, row: int, column: int) -> tuple[int, int] | None:
    if column >= len(rows[row]):
        return None
    cell = rows[row][column]
    return cell.merged_from if cell.merged_from is not None else (row, column)


def merges(rows: Rows) -> list[tuple[int, int, int, int]]:
    """``(row, column, row_span, col_span)`` of every merge start covering 2+ positions."""

    found = []
    for r, row in enumerate(rows):
        for c, cell in enumerate(row):
            if cell.merged_from is None and (cell.row_span > 1 or cell.col_span > 1):
                found.append((r, c, cell.row_span, cell.col_span))
    return found


def cell_markdown(text: str) -> str:
    """Same transformation the production renderer applies to a cell."""

    return "<br>".join(line for line in text.split("\n") if line).replace("|", r"\|")


def split_markdown_row(line: str) -> list[str]:
    """Cells of one ``| a | b |`` line; ``\\|`` stays inside a cell."""

    body = line.strip()
    if body.startswith("|"):
        body = body[1:]
    if body.endswith("|") and not body.endswith(r"\|"):
        body = body[:-1]
    cells, current, index = [], [], 0
    while index < len(body):
        char = body[index]
        if char == "\\" and index + 1 < len(body) and body[index + 1] == "|":
            current.append(r"\|")
            index += 2
            continue
        if char == "|":
            cells.append("".join(current).strip())
            current = []
        else:
            current.append(char)
        index += 1
    cells.append("".join(current).strip())
    return cells


def production(rows: Rows, policy: str, header_rows: int, caption_rows: int) -> str:
    return rows_markdown(
        rows, header_rows=header_rows, merged_cells=policy, caption_rows=caption_rows
    )


def header_labels(rows: Rows, header_rows: int, caption_rows: int) -> list[str]:
    """Column names exactly as the production renderer writes them (header policy)."""

    text = production(rows, "header", header_rows, caption_rows)
    line = next(line for line in text.split("\n") if line.startswith("|"))
    return split_markdown_row(line)


@dataclass(frozen=True)
class Context:
    """One body merge written once: ``rows``/``cols`` are 1-based, body-relative rows."""

    id: str
    origin: tuple[int, int]
    row_span: int
    col_span: int
    first_row: int
    first_col: int
    text: str


def body_contexts(rows: Rows, header_rows: int, caption_rows: int) -> list[Context]:
    lay = layout(rows, header_rows, caption_rows)
    contexts = []
    for r, c, row_span, col_span in merges(rows):
        text = rows[r][c].text
        if r < lay.body_start:
            # Header and caption merges keep the production header handling. A merge
            # that starts there and reaches into the body (a header taller than
            # header_rows) is split: its body part becomes a context of its own.
            if r + row_span <= lay.body_start:
                continue
            row_span -= lay.body_start - r
            r = lay.body_start
        contexts.append(
            Context(
                id=f"C{len(contexts) + 1}",
                origin=(r, c),
                row_span=row_span,
                col_span=col_span,
                first_row=r - lay.body_start + 1,
                first_col=c + 1,
                text=text,
            )
        )
    return contexts


def _range(first: int, span: int) -> str:
    return f"{first}" if span == 1 else f"{first}–{first + span - 1}"


def context_line(context: Context, labels: list[str], compact: bool = False) -> str:
    if compact:
        rows = _range(context.first_row, context.row_span)
        cols = _range(context.first_col, context.col_span)
        return f"[{context.id}] r{rows} c{cols}: {cell_markdown(context.text)}"
    first, last = context.first_col - 1, context.first_col + context.col_span - 2
    names = labels[first] if first == last else f"{labels[first]} … {labels[last]}"
    col_word = "col" if context.col_span == 1 else "cols"
    row_word = "row" if context.row_span == 1 else "rows"
    return (
        f"- [{context.id}] {row_word} {_range(context.first_row, context.row_span)}, "
        f"{col_word} {_range(context.first_col, context.col_span)} ({names}): "
        f"{cell_markdown(context.text)}"
    )


def scoped(rows: Rows, variant: str, header_rows: int, caption_rows: int) -> str:
    """Scoped Context: a body merge's text is written once with the range it covers.

    - ``scoped_ref``: every position of the merge shows ``[Cn]``; ``[Cn]`` is defined
      once above the table with its rows, columns and the original text.
    - ``scoped_ref_compact``: the same cells, but each definition is only
      ``[Cn] r1–4 c2: text`` (no column name), to see what the wording costs.
    - ``scoped_range``: only the merge start shows ``[Cn]``; covered positions stay
      empty and the definition's range says they belong to ``Cn``. A position that is
      empty and outside every range is a real empty cell.
    - ``scoped_inline``: no definitions; the merge start keeps its text and covered
      positions point at it with ``↑`` (same as the cell above) or ``←`` (same as
      the cell to the left), like a ditto mark.

    Header and caption rows are written exactly like the production ``header`` policy
    so all variants share the same column names.
    """

    contexts = body_contexts(rows, header_rows, caption_rows)
    if not contexts:
        return production(rows, "header", header_rows, caption_rows)
    labels = header_labels(rows, header_rows, caption_rows)
    grid = [list(row) for row in rows]
    for context in contexts:
        r0, c0 = context.origin
        for r in range(r0, r0 + context.row_span):
            for c in range(c0, c0 + context.col_span):
                if c >= len(grid[r]):
                    continue
                start = (r, c) == (r0, c0)
                if variant in ("scoped_ref", "scoped_ref_compact"):
                    text = f"[{context.id}]"
                elif variant == "scoped_range":
                    text = f"[{context.id}]" if start else ""
                elif variant == "scoped_inline":
                    text = context.text if start else (LEFT if r == r0 else UP)
                else:
                    raise ValueError(variant)
                grid[r][c] = TableCell(text=text)
    flat = tuple(tuple(row) for row in grid)
    table = production(flat, "header", header_rows, caption_rows)
    if variant == "scoped_inline":
        return table
    compact = variant == "scoped_ref_compact"
    definitions = "\n".join(context_line(context, labels, compact) for context in contexts)
    lines = table.split("\n")
    # Keep the caption line (if any) first, then the definitions, then the table.
    split = next(index for index, line in enumerate(lines) if line.startswith("|"))
    head, rest = lines[:split], lines[split:]
    return "\n".join([*head, definitions, "", *rest])


def html_table(rows: Rows, header_rows: int, caption_rows: int) -> str:
    """The merge structure itself, with ``rowspan``/``colspan`` (a separate format)."""

    lay = layout(rows, header_rows, caption_rows)
    if not rows:
        return ""

    def text(value: str) -> str:
        return "<br>".join(html.escape(line, quote=False) for line in value.split("\n") if line)

    parts = ["<table>"]
    captions: list[str] = []
    for r in range(lay.caption):
        for c in range(len(rows[r])):
            origin = origin_of(rows, r, c)
            value = " ".join(rows[origin[0]][origin[1]].text.split("\n")).strip()
            if value and value not in captions:
                captions.append(value)
    if captions:
        parts.append("<caption>" + text(" ".join(captions)) + "</caption>")
    sections = [
        ("thead", "th", lay.caption, lay.body_start),
        ("tbody", "td", lay.body_start, len(rows)),
    ]
    for tag, cell_tag, start, end in sections:
        if start >= end:
            continue
        parts.append(f"<{tag}>")
        for r in range(start, end):
            cells = []
            for c, cell in enumerate(rows[r]):
                if cell.merged_from is not None:
                    origin = rows[cell.merged_from[0]][cell.merged_from[1]]
                    crosses = (
                        r == start and cell.merged_from[0] < start and c == cell.merged_from[1]
                    )
                    if not crosses:
                        continue
                    # A span may not cross from thead into tbody: the part below the
                    # header restarts here as its own cell with the same text.
                    cell = origin.model_copy(
                        update={"row_span": origin.row_span - (start - cell.merged_from[0])}
                    )
                attrs = ""
                row_span = min(cell.row_span, end - r)
                if row_span > 1:
                    attrs += f' rowspan="{row_span}"'
                if cell.col_span > 1:
                    attrs += f' colspan="{cell.col_span}"'
                cells.append(f"<{cell_tag}{attrs}>{text(cell.text)}</{cell_tag}>")
            parts.append("<tr>" + "".join(cells) + "</tr>")
        parts.append(f"</{tag}>")
    parts.append("</table>")
    return "\n".join(parts)


def render(rows: Rows, policy: str, header_rows: int, caption_rows: int) -> str:
    if policy in PRODUCTION:
        return production(rows, policy, header_rows, caption_rows)
    if policy in SCOPED:
        return scoped(rows, policy, header_rows, caption_rows)
    if policy == "html":
        return html_table(rows, header_rows, caption_rows)
    raise ValueError(policy)
