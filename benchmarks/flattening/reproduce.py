"""Anonymized reproductions of real tables for figures.

A real table's merge structure is kept and every cell text is replaced by synthetic
text of the same token length (primary tokenizer), so a figure shows the same
shape and cost without any of the document's content.
"""

from __future__ import annotations

import random

from env import PRIMARY, count
from flatten import cell_markdown, merges
from synth import _CONDITION, TableSpec, phrase


def reproduce(table_id: str, rows, header_rows: int, caption_rows: int) -> TableSpec:
    rng = random.Random(table_id)
    width = max(len(row) for row in rows)
    spec = TableSpec(
        f"R-{table_id}",
        "reproduction",
        "실제 표 구조의 합성 재현",
        rows=len(rows),
        cols=width,
        header_rows=header_rows,
        caption_rows=caption_rows,
    )
    spans = {(r, c): (rs, cs) for r, c, rs, cs in merges(rows)}
    for r, row in enumerate(rows):
        for c, cell in enumerate(row):
            if cell.merged_from is not None:
                continue
            tokens = count(cell_markdown(cell.text), PRIMARY)
            text = (
                ""
                if not cell.text.strip()
                else (
                    f"{rng.uniform(0, 99):.0f}" if tokens <= 1 else phrase(tokens, rng, _CONDITION)
                )
            )
            if (r, c) in spans:
                spec.merge(r, c, *spans[(r, c)], text)
            else:
                spec.cells[(r, c)] = text
    return spec
