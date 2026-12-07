"""Format-tolerant view of a converter's Markdown, for a second, supplementary score.

The checks in decks.py read tables as GFM pipe rows. Some converters write a table
with merged cells as an HTML ``<table>`` instead, where ``rowspan``/``colspan`` keep
exactly the information a pipe table repeats in every covered cell. Scoring such
output only on pipe rows would count kept information as lost.

``tolerant_markdown`` rewrites every HTML table as the pipe rows it stands for:
each cell's text in every grid position it covers. Nothing else changes, and the
same rewriting applies to every converter. The official score (results) uses the
Markdown as returned; this view is reported separately (tolerant_results).
"""

from __future__ import annotations

import html
import re
from html.parser import HTMLParser

_TABLE = re.compile(r"<table\b.*?</table>", re.IGNORECASE | re.DOTALL)


class _TableParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.rows: list[list[tuple[str, int, int]]] = []
        self._cell: list[str] | None = None
        self._span = (1, 1)
        self._depth = 0

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag == "table":
            self._depth += 1
        if self._depth != 1:
            return
        if tag == "tr":
            self.rows.append([])
        elif tag in {"td", "th"} and self.rows:
            values = dict(attrs)
            self._cell = []
            self._span = (_int(values.get("rowspan")), _int(values.get("colspan")))
        elif tag == "br" and self._cell is not None:
            self._cell.append("<br>")

    def handle_endtag(self, tag: str) -> None:
        if tag in {"td", "th"} and self._cell is not None and self._depth == 1:
            text = " ".join("".join(self._cell).split())
            self.rows[-1].append((text, *self._span))
            self._cell = None
        if tag == "table":
            self._depth -= 1

    def handle_data(self, data: str) -> None:
        if self._cell is not None and self._depth == 1:
            self._cell.append(data)


def _int(value: str | None) -> int:
    try:
        return max(1, int(value or 1))
    except ValueError:
        return 1


def _grid(rows: list[list[tuple[str, int, int]]]) -> list[list[str]]:
    grid: dict[tuple[int, int], str] = {}
    for r, row in enumerate(rows):
        column = 0
        for text, row_span, col_span in row:
            while (r, column) in grid:
                column += 1
            for dr in range(row_span):
                for dc in range(col_span):
                    grid[(r + dr, column + dc)] = text
            column += col_span
    if not grid:
        return []
    height = max(r for r, _ in grid) + 1
    width = max(c for _, c in grid) + 1
    return [[grid.get((r, c), "") for c in range(width)] for r in range(height)]


def _pipe_table(match: re.Match[str]) -> str:
    parser = _TableParser()
    parser.feed(match.group(0))
    grid = _grid(parser.rows)
    if not grid:
        return match.group(0)
    cell = lambda text: html.unescape(text).replace("|", r"\|")  # noqa: E731
    lines = ["| " + " | ".join(cell(text) for text in grid[0]) + " |"]
    lines.append("| " + " | ".join("---" for _ in grid[0]) + " |")
    lines.extend("| " + " | ".join(cell(text) for text in row) + " |" for row in grid[1:])
    return "\n".join(lines)


def tolerant_markdown(markdown: str) -> str:
    """The Markdown with every HTML table rewritten as GFM pipe rows (spans expanded)."""

    return _TABLE.sub(_pipe_table, markdown)


__all__ = ["tolerant_markdown"]
