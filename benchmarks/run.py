"""Run PPTX-to-Markdown converters over feature decks and report what each preserves.

    python benchmarks/run.py                  # all converters that are installed
    python benchmarks/run.py --large 300      # also time a 300-slide deck
    python benchmarks/run.py --keep out/      # keep decks and outputs for inspection
    python benchmarks/run.py --large 300 --repeat 5   # also time it 5 more times
    python benchmarks/run.py --images         # also render each deck for results/cases/

See benchmarks/README.md for setup.
"""

from __future__ import annotations

import argparse
import json
import platform
import statistics
import sys
import tempfile
import time
import traceback
from collections.abc import Callable
from importlib import metadata
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from decks import CASES, build_large  # noqa: E402
from environment import environment  # noqa: E402
from kordoc_adapter import RAG_OPTIONS, KordocConverter, installed_version  # noqa: E402
from normalize import tolerant_markdown  # noqa: E402
from report import write_case_pages  # noqa: E402

Converter = Callable[[Path], str]


def _pptx2markdown() -> Converter:
    import pptx2markdown

    def convert(path: Path) -> str:
        with pptx2markdown.parse(path) as presentation:
            return presentation.render_markdown(asset_url=lambda asset_id: f"media/{asset_id}")

    return convert


def _markitdown() -> Converter:
    from markitdown import MarkItDown

    converter = MarkItDown()
    return lambda path: converter.convert(str(path)).text_content


def _anydoc() -> Converter:
    import anydoc

    return lambda path: anydoc.to_markdown(path)


CONVERTERS: dict[str, tuple[str, Callable[[], Converter]]] = {
    "pptx2markdown": ("pptx2markdown", _pptx2markdown),
    "markitdown": ("markitdown", _markitdown),
    "anydoc": ("firecrawl-anydoc", _anydoc),
    "kordoc": ("npm:kordoc", lambda: KordocConverter()),
    "kordoc-rag": ("npm:kordoc", lambda: KordocConverter(RAG_OPTIONS)),
}

# How each converter is called, recorded with the results.
OPTIONS: dict[str, str] = {
    "pptx2markdown": "pptx2markdown.parse(path).render_markdown(asset_url=...): defaults",
    "markitdown": "MarkItDown().convert(path).text_content: defaults",
    "anydoc": "anydoc.to_markdown(path): defaults",
    "kordoc": "kordoc parse(bytes, {}): defaults (benchmarks/kordoc/worker.mjs)",
    "kordoc-rag": f"kordoc parse(bytes, {RAG_OPTIONS}): kordoc's documented options for "
    "retrieval (chart values as tables, every table as GFM pipe rows)",
}


def _version(distribution: str) -> str:
    if distribution == "npm:kordoc":
        return installed_version()
    try:
        return metadata.version(distribution)
    except metadata.PackageNotFoundError:
        return "?"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument(
        "--converters", nargs="*", default=list(CONVERTERS), choices=list(CONVERTERS)
    )
    parser.add_argument("--large", type=int, default=0, help="Time a deck with N slides")
    parser.add_argument("--keep", type=Path, help="Directory for decks and outputs")
    parser.add_argument(
        "--repeat",
        type=int,
        default=0,
        help="With --large, time the deck this many more times (reported separately)",
    )
    parser.add_argument(
        "--images",
        action="store_true",
        help="Render each deck to PNG for the case pages (needs LibreOffice and pdftoppm)",
    )
    parser.add_argument(
        "--out",
        type=Path,
        default=Path(__file__).resolve().parent / "results",
        help="Where results.md and results.json go",
    )
    args = parser.parse_args(argv)

    converters: dict[str, Converter] = {}
    versions: dict[str, str] = {}
    for name in args.converters:
        distribution, factory = CONVERTERS[name]
        try:
            converters[name] = factory()
            versions[name] = _version(distribution)
        except ImportError as exc:
            print(f"skipping {name}: {exc}", file=sys.stderr)

    work = args.keep or Path(tempfile.mkdtemp(prefix="pptx-bench-"))
    work.mkdir(parents=True, exist_ok=True)
    results: dict[str, dict[str, str]] = {}
    reasons: dict[str, dict[str, str]] = {}
    tolerant: dict[str, dict[str, str]] = {}
    for case in CASES:
        deck = work / f"{case.name}.pptx"
        case.build(deck)
        results[case.name] = {}
        reasons[case.name] = {}
        tolerant[case.name] = {}
        for name, convert in converters.items():
            try:
                markdown = convert(deck)
            except Exception as exc:  # a converter failing is a result, not a crash
                results[case.name][name] = tolerant[case.name][name] = "error"
                (work / f"{case.name}.{name}.error.txt").write_text(
                    "".join(traceback.format_exception(exc)), encoding="utf-8"
                )
                continue
            (work / f"{case.name}.{name}.md").write_text(markdown, encoding="utf-8")
            _write_raw(convert, work / f"{case.name}.{name}.raw.json")
            reason = case.check(markdown)
            results[case.name][name] = "pass" if reason is None else "fail"
            if reason is not None:
                reasons[case.name][name] = reason
            tolerant[case.name][name] = (
                "pass" if case.check(tolerant_markdown(markdown)) is None else "fail"
            )

    timings: dict[str, float | str] = {}
    repeated: dict[str, dict[str, object]] = {}
    if args.large:
        deck = work / f"large-{args.large}.pptx"
        build_large(deck, args.large)
        for name, convert in converters.items():
            try:
                start = time.perf_counter()
                convert(deck)
                timings[name] = round(time.perf_counter() - start, 3)
            except Exception:
                timings[name] = "error"
        # Extra runs, reported apart from the single timing above: all converters are
        # warm by now, and the median of several runs is less noisy than one.
        for name, convert in converters.items():
            if args.repeat <= 0 or timings[name] == "error":
                continue
            runs, inside = [], []
            for _ in range(args.repeat):
                start = time.perf_counter()
                convert(deck)
                runs.append(round(time.perf_counter() - start, 4))
                if getattr(convert, "last_elapsed_ms", None) is not None:
                    inside.append(round(convert.last_elapsed_ms / 1000, 4))
            repeated[name] = {
                "runs": runs,
                "median": round(statistics.median(runs), 4),
                "min": min(runs),
                "max": max(runs),
                # kordoc only: parse() alone, timed inside Node (no IPC or JSON transfer).
                **({"parse_only_median": round(statistics.median(inside), 4)} if inside else {}),
            }

    args.out.mkdir(parents=True, exist_ok=True)
    report = {
        "python": platform.python_version(),
        "platform": platform.platform(terse=True),
        "versions": versions,
        "cases": {case.name: case.feature for case in CASES},
        "results": results,
        # Why each failing output fails, in the check's words (see the case pages).
        "reasons": reasons,
        "timings": {"slides": args.large, "seconds": timings} if args.large else None,
        # Supplementary: the same checks on Markdown whose HTML tables are rewritten as
        # pipe rows (benchmarks/normalize.py), applied to every converter alike.
        "tolerant_results": tolerant,
        "repeated_timings": (
            {"slides": args.large, "repeat": args.repeat, "seconds": repeated}
            if repeated
            else None
        ),
        "options": {name: OPTIONS[name] for name in converters},
        "environment": environment(),
    }
    (args.out / "results.json").write_text(
        json.dumps(report, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
    )
    (args.out / "results.md").write_text(render(report), encoding="utf-8")
    write_case_pages(report, work, args.out, images=args.images)
    print(render(report))
    print(f"decks and outputs: {work}", file=sys.stderr)
    return 0


def render(report: dict) -> str:
    names = list(report["versions"])
    symbol = {"pass": "✅", "fail": "❌", "error": "💥"}
    header = " | ".join(f"{name} {report['versions'][name]}" for name in names)
    lines = [
        "Each feature links to a page with the deck, what passes, and every converter's "
        "Markdown ([all cases](cases/README.md)).",
        "",
        "| Feature | " + header + " |",
        "| --- |" + " :---: |" * len(names),
    ]
    totals = dict.fromkeys(names, 0)
    for case, feature in report["cases"].items():
        row = report["results"][case]
        for name in names:
            totals[name] += row[name] == "pass"
        feature = f"[{feature}](cases/{case}.md)"
        lines.append(f"| {feature} | " + " | ".join(symbol[row[name]] for name in names) + " |")
    count = len(report["cases"])
    lines.append("| **Passed** | " + " | ".join(f"**{totals[n]}/{count}**" for n in names) + " |")
    tolerant = report.get("tolerant_results") or {}
    changed = [
        case
        for case in report["cases"]
        if any(tolerant.get(case, {}).get(n) != report["results"][case][n] for n in names)
    ]
    if changed:
        lines += [
            "",
            "Format-tolerant view (HTML tables read as pipe rows; supplementary, not the "
            "score above):",
            "",
            "| Feature | " + " | ".join(names) + " |",
            "| --- |" + " :---: |" * len(names),
        ]
        for case in changed:
            cells = " | ".join(symbol[tolerant[case][n]] for n in names)
            lines.append(f"| {report['cases'][case]} | {cells} |")
        passed = " | ".join(
            f"**{sum(tolerant[c][n] == 'pass' for c in report['cases'])}/{count}**" for n in names
        )
        lines.append(f"| **Passed** | {passed} |")
    if report["timings"]:
        seconds = report["timings"]["seconds"]
        lines += [
            "",
            f"Time for a {report['timings']['slides']}-slide deck (text, table per slide), "
            f"Python {report['python']}, {report['platform']}:",
            "",
            "| Converter | Seconds |",
            "| --- | ---: |",
            *(f"| {name} | {seconds.get(name, '-')} |" for name in names),
        ]
    if report.get("repeated_timings"):
        repeat = report["repeated_timings"]
        lines += [
            "",
            f"{repeat['repeat']} more runs of the same deck, after the run above:",
            "",
            "| Converter | Median s | Min s | Max s |",
            "| --- | ---: | ---: | ---: |",
            *(
                f"| {name} | {stats['median']} | {stats['min']} | {stats['max']} |"
                for name, stats in repeat["seconds"].items()
            ),
        ]
    return "\n".join(lines) + "\n"


def _write_raw(convert: Converter, path: Path) -> None:
    """A converter's own structured result, when it keeps one (kordoc's ParseResult)."""

    raw = getattr(convert, "last_raw", None)
    if raw is not None:
        path.write_text(json.dumps(raw, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


if __name__ == "__main__":
    raise SystemExit(main())
