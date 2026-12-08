"""Settling review items while converting: keep, suggested, answers, a function, ask."""

from __future__ import annotations

import io
import json
import tempfile
import unittest
from contextlib import redirect_stderr
from pathlib import Path
from unittest import mock

import pptx2markdown
from pptx2markdown import cli
from pptx2markdown.recipe import Recipe
from pptx2markdown.review import DecisionContext, decide, recipe_from_answers, review

from .pptx_factory import build_test_pptx
from .test_ordering import build_tracks
from .test_review import _document
from .test_tables import SLIDE as TABLE_SLIDE

ORDER = "reading-order@slide[1]"
ROWS_FIRST = "Alpha step 0\n\nAlpha step 1\n\nAlpha step 2"


class _Terminal(io.StringIO):
    def isatty(self) -> bool:
        return True


class DecideFunctionTests(unittest.TestCase):
    def setUp(self) -> None:
        self.document = _document()
        self.items = review(self.document)
        self.context = DecisionContext(source_name="deck.pptx", document=self.document)

    def test_keep_changes_nothing(self) -> None:
        decisions = decide(self.items, context=self.context)
        self.assertEqual(decisions.recipe, Recipe())
        self.assertEqual(decisions.kept, len(self.items))

    def test_suggested_is_the_suggested_recipe(self) -> None:
        decisions = decide(self.items, context=self.context, unanswered="suggested")
        expected = recipe_from_answers(self.items, {}, unanswered="suggested")
        self.assertEqual(decisions.recipe, expected)
        self.assertEqual(decisions.decided, len(self.items))

    def test_answers_come_first_and_a_function_settles_the_rest(self) -> None:
        first, *rest = self.items
        other = next(option.id for option in first.options if option.id != first.suggested)
        seen: list[str] = []

        def judge(item, context):
            self.assertIs(context.document, self.document)
            seen.append(item.id)
            return None

        decisions = decide(
            self.items, context=self.context, answers={first.id: other}, unanswered=judge
        )
        self.assertEqual(seen, [item.id for item in rest])
        self.assertEqual(decisions.recipe, recipe_from_answers(self.items, {first.id: other}))
        self.assertEqual(
            decisions.to_data(),
            {"items": len(self.items), "answered": 1, "decided": 0, "kept": len(rest)},
        )

    def test_bad_answers_and_modes_are_refused(self) -> None:
        with self.assertRaisesRegex(ValueError, "no review item"):
            decide(self.items, context=self.context, answers={"heading@s9.b1": "keep"})
        with self.assertRaisesRegex(ValueError, "decide must be"):
            decide(self.items, context=self.context, unanswered="all")  # type: ignore[arg-type]


class ConvertTests(unittest.TestCase):
    def setUp(self) -> None:
        self.directory = tempfile.TemporaryDirectory()
        self.root = Path(self.directory.name)
        self.tracks = build_tracks(self.root / "tracks.pptx")

    def tearDown(self) -> None:
        self.directory.cleanup()

    def test_keep_writes_no_recipe(self) -> None:
        result = pptx2markdown.convert(self.tracks, output_dir=self.root / "out")
        self.assertIsNone(result.recipe_path)
        self.assertFalse((result.bundle_dir / "bundle-recipe.json").exists())
        self.assertNotIn("decisions", json.loads(result.manifest_path.read_text()))

    def test_the_saved_recipe_repeats_the_conversion(self) -> None:
        decided = pptx2markdown.convert(
            self.tracks, output_dir=self.root / "a", answers={ORDER: "rows-first"}
        )
        self.assertIn(ROWS_FIRST, decided.document_path.read_text())
        manifest = json.loads(decided.manifest_path.read_text())
        self.assertEqual(manifest["recipe"], "bundle-recipe.json")
        self.assertEqual(manifest["decisions"]["answered"], 1)
        assert decided.recipe_path is not None
        recipe = Recipe.model_validate_json(decided.recipe_path.read_text())
        again = pptx2markdown.convert(self.tracks, output_dir=self.root / "b", recipe=recipe)
        self.assertEqual(again.document_path.read_text(), decided.document_path.read_text())

    def test_merged_cells_are_recorded_in_the_recipe(self) -> None:
        tables = build_test_pptx(self.root / "tables.pptx", TABLE_SLIDE)
        header = pptx2markdown.convert(tables, output_dir=self.root / "a", merged_cells="header")
        assert header.recipe_path is not None
        recipe = Recipe.model_validate_json(header.recipe_path.read_text())
        self.assertEqual(recipe.merged_cells, "header")
        again = pptx2markdown.convert(tables, output_dir=self.root / "b", recipe=recipe)
        self.assertEqual(again.document_path.read_text(), header.document_path.read_text())
        fill = pptx2markdown.convert(tables, output_dir=self.root / "c")
        self.assertNotEqual(fill.document_path.read_text(), header.document_path.read_text())

    def test_a_function_decides_and_can_keep(self) -> None:
        with pptx2markdown.parse(self.tracks, decide=lambda item, context: "rows-first") as deck:
            self.assertIn(ROWS_FIRST, deck.render_markdown(assets="omit"))
            assert deck.decisions is not None
            self.assertEqual(deck.decisions.decided, 1)
        with pptx2markdown.parse(self.tracks, decide=lambda item, context: None) as deck:
            self.assertNotIn(ROWS_FIRST, deck.render_markdown(assets="omit"))
            self.assertIsNone(deck.recipe)

    def test_many_decks_take_answers_by_file_name(self) -> None:
        other = build_tracks(self.root / "other.pptx")
        result = pptx2markdown.convert_many(
            [self.tracks, other],
            output_dir=self.root / "out",
            answers={"other.pptx": {ORDER: "rows-first"}},
            jobs=2,
        )
        texts = {saved.source.name: saved.document_path.read_text() for saved in result.succeeded}
        self.assertNotIn(ROWS_FIRST, texts["tracks.pptx"])
        self.assertIn(ROWS_FIRST, texts["other.pptx"])

    def test_many_decks_refuse_unknown_decks_and_functions_in_workers(self) -> None:
        with self.assertRaisesRegex(ValueError, "not among the inputs"):
            pptx2markdown.convert_many([self.tracks], answers={"missing.pptx": {}})
        with self.assertRaisesRegex(ValueError, "jobs=1"):
            pptx2markdown.convert_many([self.tracks], decide=lambda i, c: None, jobs=2)

    def test_a_bad_answer_fails_only_that_deck(self) -> None:
        other = build_tracks(self.root / "other.pptx")
        result = pptx2markdown.convert_many(
            [self.tracks, other],
            output_dir=self.root / "out",
            answers={"other.pptx": {ORDER: "columns-first"}},
        )
        self.assertEqual([saved.source.name for saved in result.succeeded], ["tracks.pptx"])
        self.assertIn("columns-first", str(result.failed[0].error))


class CliTests(unittest.TestCase):
    def setUp(self) -> None:
        self.directory = tempfile.TemporaryDirectory()
        self.root = Path(self.directory.name)
        self.tracks = build_tracks(self.root / "tracks.pptx")
        self.out = self.root / "out"

    def tearDown(self) -> None:
        self.directory.cleanup()

    def markdown(self) -> str:
        return (self.out / "tracks" / "tracks.md").read_text()

    def run_cli(self, *args: str) -> int:
        with redirect_stderr(io.StringIO()):
            return cli.main([str(self.tracks), "-o", str(self.out), *args])

    def refused(self, *args: str, inputs: tuple[Path, ...] = ()) -> str:
        errors = io.StringIO()
        with redirect_stderr(errors), self.assertRaises(SystemExit) as raised:
            cli.main([str(self.tracks), *map(str, inputs), "-o", str(self.out), *args])
        self.assertEqual(raised.exception.code, 2)
        return errors.getvalue()

    def test_answers_file_for_one_deck(self) -> None:
        answers = self.root / "answers.json"
        answers.write_text(json.dumps({ORDER: "rows-first"}))
        self.assertEqual(self.run_cli("--answers", str(answers)), 0)
        self.assertIn(ROWS_FIRST, self.markdown())
        self.assertTrue((self.out / "tracks" / "bundle-recipe.json").is_file())

    def test_flat_answers_for_several_decks_are_refused(self) -> None:
        answers = self.root / "answers.json"
        answers.write_text(json.dumps({ORDER: "rows-first"}))
        other = build_tracks(self.root / "other.pptx")
        self.assertIn(
            "keyed by deck file name", self.refused("--answers", str(answers), inputs=(other,))
        )

    def test_suggested_keeps_this_order_because_keep_is_suggested(self) -> None:
        self.assertEqual(self.run_cli("--decide", "suggested"), 0)
        self.assertNotIn(ROWS_FIRST, self.markdown())

    def test_ask_needs_a_terminal_and_one_job(self) -> None:
        self.assertIn("needs a terminal", self.refused("--decide", "ask"))
        self.assertIn("--jobs 1", self.refused("--decide", "ask", "-j", "2"))
        self.assertIn("only applies", self.refused("--ask-all"))
        self.assertIn("--review", self.refused("--decide", "suggested", "--review"))

    def test_ask_in_a_terminal(self) -> None:
        terminal = _Terminal()
        with (
            mock.patch("sys.stdin", _Terminal("x\n2\n")),
            mock.patch("sys.stderr", terminal),
        ):
            code = cli.main([str(self.tracks), "-o", str(self.out), "--decide", "ask"])
        self.assertEqual(code, 0)
        self.assertIn(ROWS_FIRST, self.markdown())
        shown = terminal.getvalue()
        self.assertIn("== tracks.pptx", shown)
        self.assertIn("rows-first: Alpha step 0 | Alpha step 1", shown)
        self.assertIn("1. Keep the converter's order (suggested)", shown)
        self.assertIn("Pick 1-2", shown)

    def test_ended_input_stops_without_a_bundle(self) -> None:
        with mock.patch("sys.stdin", _Terminal("")), mock.patch("sys.stderr", _Terminal()):
            code = cli.main([str(self.tracks), "-o", str(self.out), "--decide", "ask"])
        self.assertEqual(code, 130)
        self.assertFalse((self.out / "tracks").exists())


class AskerTests(unittest.TestCase):
    def setUp(self) -> None:
        self.document = _document()
        self.items = {item.topic: item for item in review(self.document)}
        self.context = DecisionContext(source_name="deck.pptx", document=self.document)

    def ask(self, item, typed: str, *, ask_all: bool = True) -> str | None:
        asker = cli._Asker(ask_all=ask_all, stdin=io.StringIO(typed), stdout=io.StringIO())
        return asker(item, self.context)

    def test_enter_takes_the_suggestion_and_numbers_or_ids_pick(self) -> None:
        item = self.items["table-header-rows"]
        self.assertEqual(self.ask(item, "\n"), item.suggested)
        self.assertEqual(self.ask(item, "1\n"), item.options[0].id)
        self.assertEqual(self.ask(item, f"{item.options[-1].id}\n"), item.options[-1].id)

    def test_low_impact_items_are_asked_only_with_ask_all(self) -> None:
        low = next(item for item in self.items.values() if item.impact == "low")
        self.assertIsNone(self.ask(low, "", ask_all=False))

    def test_free_text_describes_a_picture(self) -> None:
        item = self.items["image-description"]
        self.assertEqual(self.ask(item, "A bar chart\n"), "A bar chart")


if __name__ == "__main__":
    unittest.main()
