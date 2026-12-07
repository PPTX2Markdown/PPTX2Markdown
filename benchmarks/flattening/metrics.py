"""Structure and relation metrics, computed by decoding each output back.

Each output is decoded with only the rules its own format states (a Markdown table
is just cells; a ``[Cn]`` points at its definition; ``↑``/``←`` point at a
neighbour; HTML spans cover the positions they span). The decoded body is compared
with the reference rows: the ground truth for the synthetic set, the parsed
Canonical Document for the real corpus.

Definitions (body = rows after caption and header rows; a *position* is one grid
slot, so a 4-row merge is 4 positions; *value* of a position = text of the cell
whose merge covers it):

- ``text_preserved``  non-empty merge-start cells whose full text appears verbatim
  in the output / non-empty merge-start cells (all rows).
- ``header_path``  columns whose header label lists every header cell above them,
  top to bottom / columns with a non-empty header path.
- ``merge_origin``  covered body positions whose decoded merge start equals the
  real one / covered body positions. A repeated value is not a merge link.
- ``empty_distinct``  body positions (covered or truly empty) whose "is it really
  empty" answer is right / covered + truly empty body positions.
- ``row_literal``  body positions with a non-empty value where that output row
  shows the value itself / body positions with a non-empty value.
- ``row_local``  as ``row_literal``, but a reference that sits in the row and is
  resolved by a definition outside the table also counts (``[Cn]``); pointers to
  other rows (``↑``, ``rowspan``) do not.
- ``table_value``  body positions whose decoded value (using the whole output and
  the format's rules) equals the value / body positions with a non-empty value.
- ``indirect``  body positions with a non-empty value whose value needs a reference
  or span to be resolved / body positions with a non-empty value (lower = more
  explicit; not a quality score on its own).

Fill and blank also get the best a reader could do by guessing merges: repeated
adjacent values (fill) or empty cells under a value (blank) taken as merges,
reported as precision/recall against the real covered positions.
"""

from __future__ import annotations

import html as html_lib
import re
from dataclasses import dataclass, field
from html.parser import HTMLParser

from flatten import LEFT, UP, Rows, layout, origin_of, split_markdown_row

_CONTEXT = re.compile(
    r"^-? ?\[(C\d+)\] (?:rows?|r)\s?(\d+)(?:–(\d+))?,? (?:cols? |c)(\d+)(?:–(\d+))?.*?: (.*)$"
)


def norm(text: str) -> str:
    """Compare texts across formats: line breaks, escaping and spacing do not count."""

    text = text.replace("<br>", " ").replace(r"\|", "|").replace("\n", " ")
    return " ".join(text.split())


@dataclass
class Decoded:
    header: list[list[str]]  # per column, the header path as written
    literal: list[list[str]]  # body cells exactly as shown in their own row
    value: list[list[str | None]]  # decoded value per body position
    origin: list[list[tuple[int, int] | None]]  # decoded merge start (body coords)
    empty: list[list[bool]]  # decoded as a real empty cell
    via: list[list[str]] = field(default_factory=list)  # "", "ref", "pointer", "span"


def _markdown_tables(text: str) -> tuple[list[str], list[list[str]], list[str]]:
    lines = text.split("\n")
    table = [line for line in lines if line.startswith("|")]
    other = [line for line in lines if not line.startswith("|")]
    header = split_markdown_row(table[0])
    body = [split_markdown_row(line) for line in table[2:]]
    return header, body, other


def decode_markdown(text: str, width: int, policy: str) -> Decoded:
    header_cells, body, other = _markdown_tables(text)
    header = [
        [] if re.fullmatch(r"col_\d+", label) else [part for part in label.split(" / ")]
        for label in header_cells
    ]
    contexts: dict[str, tuple[int, int, int, int, str]] = {}
    for line in other:
        match = _CONTEXT.match(line)
        if match:
            cid, r0, r1, c0, c1, value = match.groups()
            r0, c0 = int(r0) - 1, int(c0) - 1
            r1 = int(r1) - 1 if r1 else r0
            c1 = int(c1) - 1 if c1 else c0
            # The full style names the columns: "(label): text". A label may itself
            # hold ": ", so strip the label the header row actually shows.
            names = header_cells[c0] if c0 == c1 else f"{header_cells[c0]} … {header_cells[c1]}"
            marker = f" ({names}): "
            if marker in line:
                value = line.split(marker, 1)[1]
            contexts[cid] = (r0, r1, c0, c1, value)
    rows = len(body)
    literal = [[row[c] if c < len(row) else "" for c in range(width)] for row in body]
    value = [[None] * width for _ in range(rows)]
    origin = [[None] * width for _ in range(rows)]
    empty = [[False] * width for _ in range(rows)]
    via = [[""] * width for _ in range(rows)]

    def in_range(r: int, c: int):
        for cid, (r0, r1, c0, c1, v) in contexts.items():
            if r0 <= r <= r1 and c0 <= c <= c1:
                return cid, (r0, c0), v
        return None

    for r in range(rows):
        for c in range(width):
            cell = literal[r][c]
            ref = re.fullmatch(r"\[(C\d+)\]", cell)
            if ref and ref.group(1) in contexts:
                r0, _, c0, _, v = contexts[ref.group(1)]
                value[r][c], origin[r][c], via[r][c] = v, (r0, c0), "ref"
            elif cell == "" and policy == "scoped_range" and in_range(r, c):
                _, start, v = in_range(r, c)
                value[r][c], origin[r][c], via[r][c] = v, start, "range"
            elif policy == "scoped_inline" and cell in (UP, LEFT):
                rr, cc = r, c
                while literal[rr][cc] in (UP, LEFT):
                    rr, cc = (rr - 1, cc) if literal[rr][cc] == UP else (rr, cc - 1)
                value[r][c], origin[r][c], via[r][c] = literal[rr][cc], (rr, cc), "pointer"
            elif cell == "":
                empty[r][c] = True
                value[r][c] = ""
            else:
                value[r][c] = cell
    return Decoded(header, literal, value, origin, empty, via)


class _HTMLGrid(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.section = None
        self.rows: dict[str, list[list[tuple[str, int, int]]]] = {"thead": [], "tbody": []}
        self.cell: list[str] | None = None
        self.span = (1, 1)

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        if tag in ("thead", "tbody"):
            self.section = tag
        elif tag == "tr" and self.section:
            self.rows[self.section].append([])
        elif tag in ("td", "th"):
            self.cell = []
            self.span = (int(attrs.get("rowspan", 1)), int(attrs.get("colspan", 1)))
        elif tag == "br" and self.cell is not None:
            self.cell.append("<br>")

    def handle_endtag(self, tag):
        if tag in ("td", "th") and self.cell is not None:
            self.rows[self.section][-1].append(("".join(self.cell), *self.span))
            self.cell = None

    def handle_data(self, data):
        if self.cell is not None:
            self.cell.append(data)


def _place(rows: list[list[tuple[str, int, int]]], width: int):
    grid: list[list[tuple[str, tuple[int, int]] | None]] = [[None] * width for _ in rows]
    for r, cells in enumerate(rows):
        c = 0
        for text, rs, cs in cells:
            while c < width and grid[r][c] is not None:
                c += 1
            for rr in range(r, min(r + rs, len(rows))):
                for cc in range(c, min(c + cs, width)):
                    grid[rr][cc] = (text, (r, c))
            c += cs
    return grid


def decode_html(text: str, width: int) -> Decoded:
    parser = _HTMLGrid()
    parser.feed(text)
    head = _place(parser.rows["thead"], width)
    header = []
    for c in range(width):
        parts: list[str] = []
        for row in head:
            slot = row[c]
            if slot and slot[0] and (not parts or parts[-1] != slot[0]):
                parts.append(slot[0])
        header.append(parts)
    body = _place(parser.rows["tbody"], width)
    rows = len(body)
    literal = [[""] * width for _ in range(rows)]
    value = [[None] * width for _ in range(rows)]
    origin = [[None] * width for _ in range(rows)]
    empty = [[False] * width for _ in range(rows)]
    via = [[""] * width for _ in range(rows)]
    for r in range(rows):
        for c in range(width):
            slot = body[r][c]
            if slot is None:
                continue
            cell, start = slot
            value[r][c], origin[r][c] = cell, start
            if start == (r, c):
                literal[r][c] = cell
                empty[r][c] = cell == ""
            else:
                via[r][c] = "span"
    return Decoded(header, literal, value, origin, empty, via)


def decode(text: str, policy: str, width: int) -> Decoded:
    if policy == "html":
        return decode_html(text, width)
    return decode_markdown(text, width, policy)


def _header_paths(rows: Rows, header_rows: int, caption_rows: int) -> list[list[str]]:
    lay = layout(rows, header_rows, caption_rows)
    paths = []
    for c in range(lay.width):
        parts: list[str] = []
        for r in range(lay.caption, lay.body_start):
            start = origin_of(rows, r, c)
            text = norm(rows[start[0]][start[1]].text) if start else ""
            if text and (not parts or parts[-1] != text):
                parts.append(text)
        paths.append(parts)
    return paths


@dataclass
class Score:
    num: int = 0
    den: int = 0

    def add(self, ok: bool) -> None:
        self.num += int(ok)
        self.den += 1

    @property
    def ratio(self) -> float | None:
        return self.num / self.den if self.den else None


METRICS = (
    "text_preserved",
    "header_path",
    "merge_origin",
    "empty_distinct",
    "row_literal",
    "row_local",
    "table_value",
    "indirect",
)


def evaluate(rows: Rows, output: str, policy: str, header_rows: int, caption_rows: int) -> dict:
    lay = layout(rows, header_rows, caption_rows)
    width = lay.width
    scores = {name: Score() for name in METRICS}
    flat = norm(html_lib.unescape(output) if policy == "html" else output)
    for r, row in enumerate(rows):
        for c, cell in enumerate(row):
            if cell.merged_from is None and cell.text.strip():
                scores["text_preserved"].add(norm(cell.text) in flat)

    decoded = decode(output, policy, width)
    for c, path in enumerate(_header_paths(rows, header_rows, caption_rows)):
        if path:
            got = [norm(part) for part in decoded.header[c]] if c < len(decoded.header) else []
            scores["header_path"].add(got == path)

    body = range(lay.body_start, len(rows))
    if len(decoded.literal) != len(body):
        raise ValueError(
            f"{policy}: decoded {len(decoded.literal)} body rows, expected {len(body)}"
        )
    real_covered: set[tuple[int, int]] = set()
    fill_guess: set[tuple[int, int]] = set()
    blank_guess: set[tuple[int, int]] = set()
    for i, r in enumerate(body):
        for c in range(width):
            start = origin_of(rows, r, c)
            if start is None:
                continue
            covered = start != (r, c)
            truth = norm(rows[start[0]][start[1]].text)
            got_value = decoded.value[i][c]
            literal = decoded.literal[i][c]
            if covered:
                real_covered.add((i, c))
                expect = (start[0] - lay.body_start, start[1])
                scores["merge_origin"].add(
                    decoded.origin[i][c] == expect and start[0] >= lay.body_start
                )
            really_empty = not covered and truth == ""
            if covered or really_empty:
                scores["empty_distinct"].add(decoded.empty[i][c] == really_empty)
            if truth:
                scores["row_literal"].add(norm(literal) == truth)
                scores["row_local"].add(
                    norm(literal) == truth
                    or (decoded.via[i][c] == "ref" and norm(got_value or "") == truth)
                )
                scores["table_value"].add(norm(got_value or "") == truth)
                scores["indirect"].add(decoded.via[i][c] != "")
            # What a reader could guess without merge markers.
            above = decoded.literal[i - 1][c] if i > 0 else None
            left = decoded.literal[i][c - 1] if c > 0 else None
            if literal and literal in (above, left):
                fill_guess.add((i, c))
            if not literal and any(decoded.literal[k][c] for k in range(i)):
                blank_guess.add((i, c))

    result = {name: {"num": s.num, "den": s.den, "ratio": s.ratio} for name, s in scores.items()}

    def pr(guess: set) -> dict:
        hit = len(guess & real_covered)
        return {"guessed": len(guess), "correct": hit, "covered": len(real_covered)}

    if policy == "fill":
        result["guess_merges"] = pr(fill_guess)
    elif policy in ("blank", "header"):
        result["guess_merges"] = pr(blank_guess)
    return result
