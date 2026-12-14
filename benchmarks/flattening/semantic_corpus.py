"""How often would the experiment-F rules ask about a real merge?

    python benchmarks/flattening/semantic_corpus.py --private benchmarks/flattening/private

Applies the pre-registered features and rules of semantic.py to every body merge
(not full width) of the real corpus and the open-source test-file corpus. There is
no ground truth for the role of a real merge, so this only counts how many merges
each signal would flag: an estimate of the Review load. Only anonymized ids,
positions and flags are written; no cell text leaves the private folder.
"""

from __future__ import annotations

import argparse
import json
import re
from collections import Counter
from pathlib import Path

import semantic as S
from common import write_csv, write_json
from env import HERE, PRIMARY, count
from flatten import cell_markdown, header_labels, layout, merges

from pptx2markdown.model import TableCell

GROUPS = {"corpus": ("ko_public", "other_real"), "corpus_oss": ("oss_test",)}


def merge_features(rows, header_rows: int, caption_rows: int, merge) -> dict:
    """semantic.features generalised to any body merge of any table."""

    r0, c0, rs, cs = merge
    lay = layout(rows, header_rows, caption_rows)
    labels = header_labels(rows, header_rows, caption_rows)
    text = rows[r0][c0].text
    vertical = rs > 1 and cs == 1
    horizontal = cs > 1 and rs == 1
    row_label = rows[r0][0].text if c0 > 0 and rows[r0][0].merged_from is None else ""
    label = labels[c0] if c0 < len(labels) else ""
    if horizontal:
        label = f"{label} {row_label}"
    value = S.number(text)
    series = []
    if vertical:
        for c in range(lay.width):
            if c != c0:
                nums = [
                    S.number(rows[r][c].text) if c < len(rows[r]) else None
                    for r in range(r0, r0 + rs)
                ]
                if all(n is not None for n in nums):
                    series.append(nums)
    elif horizontal:
        for r in range(lay.body_start, len(rows)):
            if r != r0:
                nums = [
                    S.number(rows[r][c].text) if c < len(rows[r]) else None
                    for c in range(c0, c0 + cs)
                ]
                if all(n is not None for n in nums):
                    series.append(nums)
    arith = None
    if value is not None:
        arith = next((m for s in series if (m := S._matches(value, s))), None)
    span = rs * cs
    length = count(cell_markdown(text), PRIMARY)
    return {
        "orientation": "vertical" if vertical else "horizontal" if horizontal else "area",
        "span": span,
        "tokens": length,
        "cost_favours_scoped": (span - 1) * (length - 1) > S.COST_A + S.COST_B * span,
        "numeric": value is not None,
        "has_digit": bool(re.search(r"\d", text)),
        "numeric_neighbours": bool(series),
        "keyword_text": bool(S._KEYWORD.search(text)),
        "keyword_label": bool(S._KEYWORD.search(label)),
        "arith": arith or "",
        "empty_text": not text.strip(),
    }


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--private", type=Path, default=HERE / "private")
    parser.add_argument("--out", type=Path, default=HERE / "results")
    args = parser.parse_args()
    rows_out, summary = [], {}
    for name, groups in GROUPS.items():
        folder = args.private if name == "corpus" else args.private / name
        group_of = {
            d["doc"]: d["group"] for d in json.loads((folder / "document_map.json").read_text())
        }
        found = []
        for table in json.loads((folder / "tables.json").read_text()):
            doc = table["table"].split("-")[0]
            if group_of.get(doc) not in groups:
                continue
            rows = tuple(tuple(TableCell(**cell) for cell in row) for row in table["rows"])
            lay = layout(rows, table["header_rows"], table["caption_rows"])
            for merge in merges(rows):
                r0, c0, rs, cs = merge
                if r0 < lay.body_start or cs >= lay.width:
                    continue  # header/caption merges and full-width rows are out of scope
                f = merge_features(rows, table["header_rows"], table["caption_rows"], merge)
                entry = {
                    "corpus": name,
                    "table": table["table"],
                    "row": r0,
                    "col": c0,
                    "row_span": rs,
                    "col_span": cs,
                    **f,
                    **{f"rule_{k}": rule(f) for k, rule in S.RULES.items()},
                    "review_flagged": S.review_trigger(f),
                }
                found.append(entry)
        rows_out += found
        c = Counter()
        for e in found:
            c["merges"] += 1
            c["flagged"] += e["review_flagged"]
            c["keyword"] += e["keyword_text"] or e["keyword_label"]
            c["numeric_span"] += e["numeric"] and e["numeric_neighbours"]
            c["arith"] += bool(e["arith"])
            c["cost"] += e["cost_favours_scoped"]
            c["combined_whole"] += e["rule_combined"] == "whole"
            c["empty_text"] += e["empty_text"]
        summary[name] = {
            **dict(c),
            "tables_with_flag": len({e["table"] for e in found if e["review_flagged"]}),
            "flagged_tables": sorted({e["table"] for e in found if e["review_flagged"]}),
        }
    labels_path = args.out / "semantic" / "corpus_labels.json"
    if labels_path.exists():
        labels = {
            (x["table"], x["row"], x["col"]): x
            for x in json.loads(labels_path.read_text())["labels"]
        }
        for e in rows_out:
            x = labels.get((e["table"], e["row"], e["col"])) if e["corpus"] == "corpus" else None
            e["label_role"] = x["role"] if x else ""
            e["label_relation"] = x["relation"] if x else ""
        labelled = [e for e in rows_out if e["label_relation"]]
        assert len(labelled) == len(labels), "every label must match a merge"
        by = {}
        for rel in ("each", "whole", "ambiguous", "layout"):
            chosen = [e for e in labelled if e["label_relation"] == rel]
            by[rel] = {
                "merges": len(chosen),
                "review_flagged": sum(e["review_flagged"] for e in chosen),
                "combined_whole": sum(e["rule_combined"] == "whole" for e in chosen),
                "keyword": sum(bool(e["keyword_text"] or e["keyword_label"]) for e in chosen),
                "numeric_span": sum(
                    bool(e["numeric"] and e["numeric_neighbours"]) for e in chosen
                ),
                "arith": sum(bool(e["arith"]) for e in chosen),
                "tables": sorted({e["table"] for e in chosen}),
            }
        summary["corpus"]["manual_labels"] = by
    write_csv(args.out / "semantic" / "corpus_flags.csv", rows_out)
    write_json(args.out / "semantic" / "corpus_flags_summary.json", summary)
    print(json.dumps(summary, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
