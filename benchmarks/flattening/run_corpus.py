"""Experiment A (and the corpus half of D): merged cells in real decks.

    python benchmarks/flattening/run_corpus.py DECK_DIR \
        [--out benchmarks/flattening/results] [--private benchmarks/flattening/private]

Each deck is parsed once with ``decide="keep"``; the parser's own header and caption
rows are used for every policy. Two kinds of output:

- ``--out``/corpus: anonymized. Documents are ``D01``…; no cell text, only lengths,
  token counts and structure. Safe to commit.
- ``--private``: the document map, cell texts and the worst cases with their
  outputs. Ignored by git; never publish it.
"""

from __future__ import annotations

import argparse
import hashlib
from pathlib import Path

from common import flat_row, measure, parse_tables, write_csv, write_json
from env import HERE, TOKENIZERS, count, environment
from flatten import POLICIES, cell_markdown, layout, merges, render

# Decks written to exercise converters (merged-cell test sheets, LibreOffice and
# stress test files) are kept apart so they do not pass for real documents.
FIXTURE_HINTS = ("tables_merged", "libre_office", "stress")


def deck_group(path: Path) -> str:
    name = path.name.casefold()
    if any(hint in name for hint in FIXTURE_HINTS):
        return "fixture"
    return "ko_public" if "korean" in path.parts else "other_real"


def region(row: int, lay) -> str:
    if row < lay.caption:
        return "caption"
    if row < lay.body_start:
        return "header"
    return "body"


def fill_repeats(rows, r0, c0, rs, cs, lay) -> int:
    """How many extra times ``fill`` writes this merge's text (beyond ``blank``).

    Mirrors ``rows_markdown``: captions are written once; in the header a covered
    position adds the text to its column label unless the row above in the same
    column already gave it (labels drop a repeated part); in the body every covered
    position repeats it unless the merge spans the full width.
    """

    if not rows[r0][c0].text.strip():
        return 0
    repeats = 0
    for r in range(r0, r0 + rs):
        for c in range(c0, c0 + cs):
            if (r, c) == (r0, c0) or r >= len(rows) or c >= len(rows[r]):
                continue
            kind = region(r, lay)
            if kind == "caption":
                continue
            if kind == "header":
                above_same = r > r0 and r - 1 >= lay.caption
                repeats += 0 if above_same else 1
            elif cs < lay.width:
                repeats += 1
    return repeats


def extended_header(rows, block) -> int:
    """Header rows grown until no merge starting in the header reaches the body."""

    header = block.header_rows
    changed = True
    while changed:
        changed = False
        end = block.caption_rows + header
        for r, _, rs, _ in merges(rows):
            if block.caption_rows <= r < end and r + rs > end and r + rs < len(rows):
                header = r + rs - block.caption_rows
                changed = True
                break
    return header


def without_merge(rows, target):
    """The rows with one merge dissolved: its covered positions become empty cells."""

    from pptx2markdown.model import TableCell

    r0, c0, rs, cs = target
    grid = [list(row) for row in rows]
    for r in range(r0, r0 + rs):
        for c in range(c0, c0 + cs):
            if c < len(grid[r]):
                grid[r][c] = (
                    TableCell(text=rows[r0][c0].text) if (r, c) == (r0, c0) else TableCell()
                )
    return tuple(tuple(row) for row in grid)


def overlaps(target, others) -> tuple[bool, bool]:
    """(row ranges overlap, cross) with another vertical merge in other columns."""

    r0, c0, rs, cs = target
    if rs < 2:
        return False, False
    overlap = cross = False
    for other in others:
        if other == target:
            continue
        o_r, o_c, o_rs, o_cs = other
        if o_rs < 2 or not (o_c + o_cs <= c0 or c0 + cs <= o_c):
            continue  # not vertical, or shares a column
        a, b = (r0, r0 + rs - 1), (o_r, o_r + o_rs - 1)
        if a[0] <= b[1] and b[0] <= a[1]:
            overlap = True
            nested = (a[0] <= b[0] and b[1] <= a[1]) or (b[0] <= a[0] and a[1] <= b[1])
            cross = cross or not nested
    return overlap, cross


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("decks", type=Path)
    parser.add_argument("--out", type=Path, default=HERE / "results")
    parser.add_argument("--private", type=Path, default=HERE / "private")
    parser.add_argument(
        "--header",
        choices=("parser", "extend"),
        default="parser",
        help="parser: the parser's header_rows (decide=keep). extend (sensitivity only): grow the "
        "header to cover header merges that reach into the body; written to corpus_header_extended",
    )
    parser.add_argument(
        "--name", default="corpus", help="results subfolder (and private subfolder)"
    )
    parser.add_argument(
        "--group", default=None, help="put every deck in this group instead of guessing"
    )
    args = parser.parse_args()
    if args.name != "corpus":
        args.private = args.private / args.name
    paths = sorted(
        p
        for p in args.decks.rglob("*")
        if p.suffix.lower() in (".pptx", ".ppt") and not p.name.startswith("~$")
    )
    doc_map, cells, tables, policy_rows, failures, private_tables = [], [], [], [], [], []
    for index, path in enumerate(paths, 1):
        doc = f"D{index:02d}"
        group = args.group or deck_group(path)
        digest = hashlib.sha256(path.read_bytes()).hexdigest()
        doc_map.append(
            {
                "doc": doc,
                "group": group,
                "file": str(path.relative_to(args.decks)),
                "sha256": digest,
            }
        )
        extra = {"ppt_converter": "libreoffice"} if path.suffix.lower() == ".ppt" else {}
        try:
            document, found, recipe = parse_tables(path, **extra)
        except Exception as error:  # a deck the parser rejects is reported, not hidden
            failures.append({"doc": doc, "error": f"{type(error).__name__}: {error}"})
            continue
        assert recipe is None, "decide=keep must not apply a recipe"
        for t_index, (page, block) in enumerate(found, 1):
            rows = block.rows
            if args.header == "extend":
                block = block.model_copy(update={"header_rows": extended_header(rows, block)})
            lay = layout(rows, block.header_rows, block.caption_rows)
            table_id = f"{doc}-S{page:03d}-T{t_index}"
            merged = merges(rows)
            results = measure(rows, block.header_rows, block.caption_rows)
            base = {
                "table": table_id,
                "doc": doc,
                "group": group,
                "slide": page,
                "n_rows": len(rows),
                "n_cols": lay.width,
                "header_rows": block.header_rows,
                "caption_rows": block.caption_rows,
                "n_merges": len(merged),
            }
            fill_t = results["fill"]["tokens"]
            blank_t = results["blank"]["tokens"]
            table_row = {**base}
            for name in TOKENIZERS:
                table_row[f"fill_{name}"] = fill_t[name]
                table_row[f"blank_{name}"] = blank_t[name]
                table_row[f"fill_increase_{name}"] = (
                    round((fill_t[name] - blank_t[name]) / blank_t[name], 6)
                    if blank_t[name]
                    else None
                )
            estimate = 0
            for target in merged:
                r0, c0, rs, cs = target
                text = rows[r0][c0].text
                shown = cell_markdown(text)
                repeats = fill_repeats(rows, r0, c0, rs, cs, lay)
                overlap, cross = overlaps(target, merged)
                cell = {
                    "table": table_id,
                    "doc": doc,
                    "group": group,
                    "slide": page,
                    "row": r0,
                    "col": c0,
                    "row_span": rs,
                    "col_span": cs,
                    "positions": rs * cs,
                    "region": region(r0, lay),
                    "full_width": cs >= lay.width,
                    "empty_text": not text.strip(),
                    "chars": len(shown),
                    "fill_repeats": repeats,
                    "added_chars": repeats * len(shown),
                    "row_overlap": overlap,
                    "row_cross": cross,
                }
                for name in TOKENIZERS:
                    cell[f"tokens_{name}"] = count(shown, name)
                    cell[f"added_tokens_{name}"] = repeats * count(shown, name)
                # Exact marginal cost: fill with and without this one merge's repeats.
                alone = render(
                    without_merge(rows, target), "fill", block.header_rows, block.caption_rows
                )
                for name in TOKENIZERS:
                    cell[f"marginal_tokens_{name}"] = fill_t[name] - count(alone, name)
                estimate += cell["added_tokens_o200k_base"]
                cells.append(cell)
            table_row["has_merge"] = bool(merged)
            table_row["fill_added_estimate_o200k_base"] = estimate
            tables.append(table_row)
            for policy in POLICIES:
                policy_rows.append(flat_row(base, policy, results[policy], results))
            private_tables.append(
                {
                    "table": table_id,
                    "file": str(path.relative_to(args.decks)),
                    "block_id": block.id,
                    "header_rows": block.header_rows,
                    "caption_rows": block.caption_rows,
                    "rows": [[cell.model_dump(mode="json") for cell in row] for row in rows],
                    "outputs": {p: results[p]["output"] for p in POLICIES},
                    "texts": {f"{r},{c}": rows[r][c].text for r, c, _, _ in merged},
                }
            )

    out = args.out / (args.name if args.header == "parser" else f"{args.name}_header_extended")
    write_csv(out / "merged_cells.csv", cells)
    write_csv(out / "tables.csv", tables)
    write_csv(out / "policy_results.csv", policy_rows)
    write_json(
        out / "config.json",
        {
            "environment": environment(),
            "parse_options": {
                "decide": "keep",
                "include_assets": False,
                "merged_cells": "fill",
                "ppt_converter": "libreoffice for .ppt only",
            },
            "header_and_caption": "parser's own (decide=keep), identical for every policy"
            if args.header == "parser"
            else "SENSITIVITY: header grown over header merges reaching the body; same for every policy",
            "documents": [{k: d[k] for k in ("doc", "group")} for d in doc_map],
            "failures": failures,
            "note": "Anonymized: no cell text, file names or hashes. The map is in the private folder.",
        },
    )
    if args.header == "parser":
        write_json(args.private / "document_map.json", doc_map)
        write_json(args.private / "tables.json", private_tables)
    print(
        f"{len(paths)} decks, {len(tables)} tables, {len(cells)} merges, failures: {failures or 'none'}"
    )


if __name__ == "__main__":
    main()
