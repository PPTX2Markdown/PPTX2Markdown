"""Command-line interface."""

from __future__ import annotations

import argparse
import json
import logging
import os
import sys
from pathlib import Path
from typing import Sequence

from .api import convert_many, is_lock_file
from .recipe import Recipe, merge_recipes, recipe_json_schema
from .tables import MERGED_CELL_POLICIES


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="pptx2markdown",
        description="Convert PPTX presentations into portable Markdown or JSON bundles.",
    )
    parser.add_argument(
        "inputs", nargs="*", help="Local .pptx files (.ppt with --ppt-converter libreoffice)"
    )
    parser.add_argument(
        "-o",
        "--output-dir",
        default="output",
        help="Bundle root (default: ./output)",
    )
    parser.add_argument(
        "--output-format",
        choices=("markdown", "json", "chunks"),
        help="chunks writes one JSON line per slide chunk for retrieval pipelines",
        default="markdown",
    )
    parser.add_argument(
        "--max-chunk-chars",
        type=int,
        help="With --output-format chunks, split slides longer than this at block boundaries",
    )
    parser.add_argument(
        "--jobs",
        "-j",
        type=int,
        default=1,
        help="Convert this many decks at once in worker processes (0: one per CPU)",
    )
    parser.add_argument(
        "--no-assets",
        action="store_true",
        help="Do not materialize embedded images or attachments",
    )
    parser.add_argument(
        "--overwrite",
        choices=("error", "replace"),
        default="error",
    )
    parser.add_argument(
        "--merged-cells",
        choices=MERGED_CELL_POLICIES,
        default="fill",
        help=(
            "What table cells covered by a merge show: fill repeats the merged value "
            "(default), header repeats it only in the header row, blank leaves them empty"
        ),
    )
    parser.add_argument(
        "--headings",
        choices=("auto", "strict"),
        default="auto",
        help="strict keeps only headings from title placeholders (recipe headings=placeholder)",
    )
    parser.add_argument(
        "--recipe",
        type=Path,
        help="JSON recipe applied after parsing (see --recipe-schema)",
    )
    parser.add_argument(
        "--decide",
        choices=("keep", "suggested", "ask"),
        default="keep",
        help="How the decisions --review lists are settled. keep (default) leaves the "
        "converter's choices and never drops content; suggested takes every suggested "
        "option, which can drop pictures judged decorative; ask asks in the terminal "
        "(high-impact items only unless --ask-all; Enter takes the suggestion). The "
        "applied recipe is saved in each bundle as bundle-recipe.json",
    )
    parser.add_argument(
        "--answers",
        type=Path,
        help="JSON answers to review items: {item id: option id or description} for one "
        "deck, or {deck file name: {item id: ...}}; other items follow --decide",
    )
    parser.add_argument(
        "--ask-all",
        action="store_true",
        help="With --decide ask, also ask the low-impact items",
    )
    parser.add_argument(
        "--review",
        action="store_true",
        help="Print, as JSON, the conversion decisions worth checking with recipe "
        "rules for each answer, instead of writing bundles",
    )
    parser.add_argument(
        "--audit",
        action="store_true",
        help="Print, as JSON, text typed on the slides that the conversion does not "
        "contain, instead of writing bundles; exits with 1 when any is found",
    )
    parser.add_argument(
        "--recipe-schema",
        action="store_true",
        help="Print the JSON Schema of a recipe and exit",
    )
    parser.add_argument(
        "--ppt-converter",
        choices=("none", "libreoffice"),
        default="none",
        help="libreoffice converts legacy .ppt inputs to .pptx with LibreOffice first",
    )
    parser.add_argument(
        "--vector-images",
        choices=("keep", "png"),
        default="keep",
        help="png has LibreOffice draw EMF/WMF images as PNG, which viewers and models can read",
    )
    parser.add_argument(
        "--tolerant",
        action="store_true",
        help="Keep other slides when one slide cannot be parsed",
    )
    parser.add_argument("-v", "--verbose", action="store_true")
    return parser


def _print_review(args: argparse.Namespace, recipe: Recipe | None) -> int:
    from .api import parse
    from .errors import PPTX2MarkdownError
    from .review import REVIEW_SCHEMA_VERSION, review, review_data

    report: list[dict[str, object]] = []
    failed = False
    for value in args.inputs:
        try:
            with parse(
                value,
                include_assets=False,
                strict=not args.tolerant,
                merged_cells=args.merged_cells,
                recipe=recipe,
                ppt_converter=args.ppt_converter,
            ) as presentation:
                report.append(
                    {
                        "source": Path(value).name,
                        "schema_version": REVIEW_SCHEMA_VERSION,
                        "items": review_data(review(presentation.document)),
                    }
                )
        except (PPTX2MarkdownError, OSError, ValueError) as exc:
            failed = True
            report.append({"source": Path(value).name, "error": str(exc)})
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 1 if failed else 0


def _load_answers(path: Path, inputs: Sequence[str]) -> dict[str, dict[str, str]]:
    """Answers per deck file name; a flat mapping is allowed for a single deck."""

    data = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(data, dict):
        raise ValueError("answers must be a JSON object")
    if all(isinstance(value, str) for value in data.values()):
        names = {Path(value).name for value in inputs}
        if len(names) != 1:
            raise ValueError(
                "answers for several decks must be keyed by deck file name: "
                '{"deck.pptx": {"item id": "option id"}}'
            )
        return {names.pop(): data} if data else {}
    for deck, answers in data.items():
        if not isinstance(answers, dict) or not all(
            isinstance(value, str) for value in answers.values()
        ):
            raise ValueError(f"answers for {deck} must map item ids to strings")
    return data


class _Asker:
    """``--decide ask``: settles review items by asking in the terminal."""

    def __init__(self, *, ask_all: bool, stdin=None, stdout=None) -> None:
        self.ask_all = ask_all
        self.stdin = stdin or sys.stdin
        self.stdout = stdout or sys.stderr
        self._deck: str | None = None

    def _say(self, text: str = "") -> None:
        print(text, file=self.stdout, flush=True)

    def __call__(self, item, context) -> str | None:
        if item.impact != "high" and not self.ask_all:
            return None
        if context.source_name != self._deck:
            self._deck = context.source_name
            self._say(f"\n== {context.source_name}")
        self._say(f"\nSlide {item.page} [{item.topic}] {item.question}")
        for option_id, words in item.evidence.get("orders", {}).items():
            self._say(f"    {option_id}: " + " | ".join(words))
        for number, option in enumerate(item.options, start=1):
            mark = " (suggested)" if option.id == item.suggested else ""
            self._say(f"  {number}. {option.label}{mark}")
        hint = ", or type a description" if item.free_text else ""
        while True:
            print(f"Choice [Enter: suggested{hint}]: ", end="", file=self.stdout, flush=True)
            line = self.stdin.readline()
            if not line:
                raise EOFError("no answer: input ended")
            answer = line.strip()
            if not answer:
                return item.suggested
            if answer.isdigit() and 1 <= int(answer) <= len(item.options):
                return item.options[int(answer) - 1].id
            if item.option(answer) is not None:
                return answer
            if item.free_text:
                return answer
            self._say(f"  Pick 1-{len(item.options)} or press Enter.")


def _print_audit(args: argparse.Namespace) -> int:
    from .api import parse
    from .audit import audit
    from .errors import PPTX2MarkdownError
    from .ppt import ppt_to_pptx

    report: list[dict[str, object]] = []
    failed = False
    for value in args.inputs:
        try:
            source: str | bytes = value
            if Path(value).suffix.casefold() == ".ppt" and args.ppt_converter == "libreoffice":
                source = ppt_to_pptx(Path(value))
            # The converter is audited, not a recipe: recipes drop content on purpose.
            with parse(
                source,
                name=f"{Path(value).stem}.pptx",
                include_assets=False,
                strict=not args.tolerant,
                merged_cells=args.merged_cells,
                ppt_converter=args.ppt_converter,
            ) as presentation:
                result = audit(source, presentation.document)
            failed = failed or not result.ok
            report.append({"source": Path(value).name, **result.to_data()})
        except (PPTX2MarkdownError, OSError, ValueError) as exc:
            failed = True
            report.append({"source": Path(value).name, "error": str(exc)})
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 1 if failed else 0


def main(argv: Sequence[str] | None = None) -> int:
    parser = _parser()
    args = parser.parse_args(argv)
    if args.recipe_schema:
        print(json.dumps(recipe_json_schema(), indent=2, ensure_ascii=False))
        return 0
    if not args.inputs:
        parser.error("the following arguments are required: inputs")
    recipe = None
    if args.recipe is not None:
        try:
            recipe = Recipe.model_validate_json(args.recipe.read_text(encoding="utf-8"))
        except (OSError, ValueError) as exc:
            parser.error(f"invalid recipe {args.recipe}: {exc}")
    lock_files = [value for value in args.inputs if is_lock_file(value)]
    for value in lock_files:
        print(
            f"warning: skipping {value}: an Office lock file (the deck is or was open), "
            "not a presentation",
            file=sys.stderr,
        )
    args.inputs = [value for value in args.inputs if not is_lock_file(value)]
    if not args.inputs:
        return 0
    if args.headings == "strict":
        recipe = merge_recipes(recipe or Recipe(), Recipe(headings="placeholder"))
    deciding = args.decide != "keep" or args.answers is not None
    if deciding and (args.review or args.audit):
        parser.error("--decide and --answers write bundles; leave them out with --review/--audit")
    if args.review:
        return _print_review(args, recipe)
    if args.audit:
        return _print_audit(args)
    jobs = args.jobs if args.jobs > 0 else (os.cpu_count() or 1)
    answers = None
    if args.answers is not None:
        try:
            answers = _load_answers(args.answers, args.inputs)
        except (OSError, ValueError) as exc:
            parser.error(f"invalid answers {args.answers}: {exc}")
    decide: object = args.decide
    if args.decide == "ask":
        # Workers cannot prompt, and a prompt nobody sees would hang a pipeline.
        if jobs > 1:
            parser.error("--decide ask needs --jobs 1: worker processes cannot ask")
        if not (sys.stdin.isatty() and sys.stderr.isatty()):
            parser.error(
                "--decide ask needs a terminal; use --decide suggested or --answers instead"
            )
        decide = _Asker(ask_all=args.ask_all)
    elif args.ask_all:
        parser.error("--ask-all only applies to --decide ask")
    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(levelname)s: %(message)s",
    )
    try:
        result = _convert(args, recipe, jobs, answers, decide)
    except ValueError as exc:
        # Answers naming a deck that is not an input; bad item ids fail that deck only.
        parser.error(str(exc))
    except (EOFError, KeyboardInterrupt) as exc:
        print(f"\nstopped: {exc or 'interrupted'}", file=sys.stderr)
        return 130
    for saved in result.succeeded:
        logging.info("wrote %s", saved.document_path)
        if saved.recipe_path is not None:
            logging.info("recipe %s (reuse it with --recipe)", saved.recipe_path)
    for failure in result.failed:
        logging.error("%s: %s", failure.source, failure.error)
    return result.exit_code


def _convert(args: argparse.Namespace, recipe, jobs: int, answers, decide):
    return convert_many(
        [Path(value) for value in args.inputs],
        output_dir=args.output_dir,
        output_format=args.output_format,
        assets="omit" if args.no_assets else "copy",
        overwrite=args.overwrite,
        strict=not args.tolerant,
        merged_cells=args.merged_cells,
        recipe=recipe,
        max_chunk_chars=args.max_chunk_chars,
        ppt_converter=args.ppt_converter,
        vector_images=args.vector_images,
        jobs=jobs,
        answers=answers,
        decide=decide,  # type: ignore[arg-type]
    )
