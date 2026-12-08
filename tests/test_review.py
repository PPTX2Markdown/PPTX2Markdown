from __future__ import annotations

import unittest

from pptx2markdown.model import (
    AssetDescriptor,
    HeadingBlock,
    ImageBlock,
    ListBlock,
    ListItem,
    OrderAlternative,
    PresentationDocument,
    ReadingOrderReview,
    SlideDocument,
    SourceDocument,
    TableBlock,
    TableCell,
    TextBlock,
)
from pptx2markdown.recipe import apply_recipe
from pptx2markdown.review import recipe_from_answers, review, review_data
from pptx2markdown.tables import rows_markdown

ASSET = "asset-" + "b" * 16


def _table(block_id: str, rows, caption_rows: int = 0) -> TableBlock:
    return TableBlock(
        id=block_id,
        rows=rows,
        caption_rows=caption_rows,
        markdown=rows_markdown(rows, caption_rows=caption_rows),
    )


C = TableCell
GROUPED = (
    (C(text="Item", row_span=2), C(text="2024", col_span=2), C(merged_from=(0, 1))),
    (C(merged_from=(0, 0)), C(text="H1"), C(text="H2")),
    (C(text="Sales"), C(text="10"), C(text="12")),
)
NUMERIC = ((C(text="1"), C(text="2")), (C(text="3"), C(text="4")))
TITLED = (
    (C(text="Summary", col_span=2), C(merged_from=(0, 0))),
    (C(text="A"), C(text="B")),
    (C(text="1"), C(text="2")),
)


def _document() -> PresentationDocument:
    return PresentationDocument(
        source=SourceDocument(name="deck.pptx", sha256="0" * 64),
        assets=(
            AssetDescriptor(
                id=ASSET,
                kind="image",
                original_name="a.png",
                media_type="image/png",
                size=50_000,
                sha256="1" * 64,
                source_part="ppt/media/a.png",
            ),
        ),
        slides=(
            SlideDocument(
                page=1,
                blocks=(
                    HeadingBlock(id="s1.b1", text="Results", level=1),
                    TextBlock(id="s1.b2", text="**Key points**", shape_id="5"),
                    ListBlock(id="s1.b3", items=(ListItem(text="Up"),), shape_id="5"),
                    TextBlock(id="s1.b4", text="**Standalone bold**", shape_id="6"),
                    TextBlock(id="s1.b5", text="Other shape", shape_id="7"),
                    _table("s1.b6", GROUPED),
                    _table("s1.b7", NUMERIC),
                    _table("s1.b8", TITLED, caption_rows=1),
                    ImageBlock(id="s1.b9", asset_id=ASSET, alt_text="Picture 4"),
                    ImageBlock(id="s1.b10", asset_id=ASSET, alt_text="Org chart"),
                ),
            ),
        ),
    )


def _repeated_picture_document(size: int) -> PresentationDocument:
    return PresentationDocument(
        source=SourceDocument(name="deck.pptx", sha256="0" * 64),
        assets=(
            AssetDescriptor(
                id=ASSET,
                kind="image",
                original_name="a.png",
                media_type="image/png",
                size=size,
                sha256="1" * 64,
                source_part="ppt/media/a.png",
            ),
        ),
        slides=tuple(
            SlideDocument(
                page=page,
                blocks=(
                    TextBlock(id=f"s{page}.b1", text=f"Slide {page}"),
                    ImageBlock(id=f"s{page}.b2", asset_id=ASSET, alt_text="그림 162"),
                    ImageBlock(id=f"s{page}.b3", asset_id=ASSET, alt_text="그림 165"),
                ),
            )
            for page in (1, 2, 3)
        ),
    )


def _order_slide(*alternatives: tuple[str, tuple[str, ...]]) -> PresentationDocument:
    return PresentationDocument(
        source=SourceDocument(name="deck.pptx", sha256="0" * 64),
        assets=(
            AssetDescriptor(
                id=ASSET,
                kind="image",
                original_name="a.png",
                media_type="image/png",
                size=50_000,
                sha256="1" * 64,
                source_part="ppt/media/a.png",
            ),
        ),  # fmt: skip
        slides=(
            SlideDocument(
                page=1,
                blocks=(
                    TextBlock(id="s1.b1", text="Left"),
                    ImageBlock(id="s1.b2", asset_id=ASSET, alt_text="Logo"),
                    TextBlock(id="s1.b3", text="Right"),
                ),
                reading_order=ReadingOrderReview(
                    reasons=("no-cut",),
                    alternatives=tuple(
                        OrderAlternative(label=label, block_ids=ids) for label, ids in alternatives
                    ),
                ),
            ),
        ),
    )


class ReadingOrderImpactTests(unittest.TestCase):
    def _impact(self, *alternatives: tuple[str, tuple[str, ...]]) -> str:
        (item,) = [i for i in review(_order_slide(*alternatives)) if i.topic == "reading-order"]
        return item.impact

    def test_a_different_text_order_is_high_impact(self) -> None:
        self.assertEqual(self._impact(("rows first", ("s1.b3", "s1.b2", "s1.b1"))), "high")

    def test_only_the_stored_order_or_moved_pictures_is_low_impact(self) -> None:
        stored = ("as stored in the file", ("s1.b3", "s1.b1", "s1.b2"))
        pictures_only = ("rows first", ("s1.b2", "s1.b1", "s1.b3"))
        self.assertEqual(self._impact(stored), "low")
        self.assertEqual(self._impact(pictures_only, stored), "low")


class RepeatedPictureTests(unittest.TestCase):
    def test_a_repeated_picture_is_asked_once_and_suggested_decorative(self) -> None:
        items = [item for item in review(_repeated_picture_document(1373))]
        self.assertEqual(len(items), 1)
        item = items[0]
        self.assertEqual(item.id, f"image-description@asset[{ASSET}]")
        self.assertEqual(
            item.reasons, ("default-picture-name", "repeated-on-slides", "tiny-image")
        )
        self.assertEqual((item.page, item.impact, item.suggested), (1, "low", "decorative"))
        self.assertEqual(item.evidence["pages"], [1, 2, 3])
        self.assertEqual(len(item.evidence["blocks"]), 6)

    def test_the_answer_applies_to_every_occurrence(self) -> None:
        document = _repeated_picture_document(50_000)
        items = review(document)
        self.assertEqual(items[0].reasons, ("default-picture-name", "repeated-on-slides"))
        described = apply_recipe(
            document, recipe_from_answers(items, {items[0].id: "Binder ring"})
        )
        images = [b for s in described.slides for b in s.blocks if isinstance(b, ImageBlock)]
        self.assertEqual({image.description for image in images}, {"Binder ring"})
        dropped = apply_recipe(document, recipe_from_answers(items, {}, unanswered="suggested"))
        self.assertFalse(
            [b for s in dropped.slides for b in s.blocks if isinstance(b, ImageBlock)]
        )

    def test_a_picture_shown_twice_on_one_slide_is_still_one_question(self) -> None:
        document = _repeated_picture_document(50_000)
        document = document.model_copy(update={"slides": document.slides[:1]})
        (item,) = review(document)
        self.assertEqual(item.target, f"asset[{ASSET}]")
        self.assertEqual((item.impact, item.suggested), ("high", "keep"))


class ReviewTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.items = {(item.target, item.topic): item for item in review(_document())}

    def test_only_uncertain_decisions_are_asked(self) -> None:
        self.assertEqual(
            sorted(self.items),
            [
                ("s1.b2", "subheading"),
                ("s1.b6", "table-header-rows"),
                ("s1.b7", "table-header-rows"),
                ("s1.b8", "table-caption"),
                ("s1.b8", "table-header-rows"),
                ("s1.b9", "image-description"),
            ],
        )

    def test_every_table_is_asked_its_header_rows(self) -> None:
        item = self.items[("s1.b8", "table-header-rows")]
        self.assertEqual(
            (item.reasons, item.suggested, item.impact), (("default-one-row",), "keep", "low")
        )
        self.assertEqual([option.id for option in item.options], ["keep", "no-header"])

    def test_grouped_header_suggests_two_header_rows(self) -> None:
        item = self.items[("s1.b6", "table-header-rows")]
        self.assertTrue(item.evidence["header_spans_rows"])
        self.assertEqual(item.option(item.suggested).rule.header_rows, 2)

    def test_numeric_first_row_suggests_no_header(self) -> None:
        item = self.items[("s1.b7", "table-header-rows")]
        self.assertEqual(item.option(item.suggested).rule.header_rows, 0)

    def test_suggested_options_form_a_recipe(self) -> None:
        recipe = recipe_from_answers(tuple(self.items.values()), {}, unanswered="suggested")
        result = apply_recipe(_document(), recipe)
        blocks = {block.id: block for block in result.slides[0].blocks}
        self.assertEqual(
            blocks["s1.b2"], HeadingBlock(id="s1.b2", text="Key points", level=2, shape_id="5")
        )
        self.assertEqual(
            blocks["s1.b6"].markdown.splitlines()[0], "| Item | 2024 / H1 | 2024 / H2 |"
        )
        self.assertEqual(blocks["s1.b7"].markdown.splitlines()[0], "| col_1 | col_2 |")

    def test_items_have_stable_ids_pages_and_what_to_look_at(self) -> None:
        image = self.items[("s1.b9", "image-description")]
        self.assertEqual(image.id, "image-description@s1.b9")
        self.assertEqual((image.page, image.look, image.impact), (1, "image", "high"))
        self.assertEqual(image.reasons, ("default-picture-name",))
        self.assertEqual(image.asset_id, ASSET)
        heading = self.items[("s1.b2", "subheading")]
        self.assertEqual((heading.look, heading.impact), ("text", "low"))
        for item in self.items.values():
            self.assertIsNotNone(item.option(item.suggested))
            self.assertEqual(item.options[0].id, "keep")
            self.assertIsNone(item.options[0].rule)

    def test_answers_become_rules_and_free_text_describes(self) -> None:
        items = tuple(self.items.values())
        recipe = recipe_from_answers(
            items,
            {
                "subheading@s1.b2": "keep",
                "table-header-rows@s1.b7": "no-header",
                "image-description@s1.b9": "Org chart of the sales team",
            },
        )
        self.assertEqual([rule.target for rule in recipe.rules], ["s1.b7", "s1.b9"])
        self.assertEqual(recipe.rules[1].description, "Org chart of the sales team")

    def test_wrong_answers_are_all_reported(self) -> None:
        with self.assertRaises(ValueError) as caught:
            recipe_from_answers(
                tuple(self.items.values()),
                {"heading@s9.b1": "keep", "table-header-rows@s1.b7": "Org chart"},
            )
        self.assertIn("heading@s9.b1", str(caught.exception))
        self.assertIn("not one of keep, no-header", str(caught.exception))

    def test_data_is_json_with_option_ids_and_rules(self) -> None:
        import json

        data = review_data(tuple(self.items.values()))
        json.dumps(data)
        first = next(entry for entry in data if entry["topic"] == "table-header-rows")
        self.assertEqual(
            first["options"][2],
            {
                "id": "two-rows",
                "label": "Two header rows",
                "rule": {"target": "s1.b6", "header_rows": 2, "reason": "two header rows"},
            },
        )


class ReadingOrderItemTests(unittest.TestCase):
    def test_flagged_slide_offers_candidate_orders_by_id(self) -> None:
        from pptx2markdown.model import OrderAlternative, ReadingOrderReview

        slide = SlideDocument(
            page=2,
            blocks=(TextBlock(id="s2.b1", text="Left"), TextBlock(id="s2.b2", text="Right")),
            reading_order=ReadingOrderReview(
                reasons=("two-way cut",),
                alternatives=(OrderAlternative(label="rows first", block_ids=("s2.b2", "s2.b1")),),
            ),
        )
        document = _document().model_copy(update={"slides": (slide,)})
        (item,) = review(document)
        self.assertEqual(item.id, "reading-order@slide[2]")
        self.assertEqual((item.reasons, item.look), (("two-way-cut",), "slide"))
        self.assertEqual([option.id for option in item.options], ["keep", "rows-first"])
        self.assertEqual(item.evidence["orders"]["rows-first"], ["Right", "Left"])
        recipe = recipe_from_answers((item,), {item.id: "rows-first"})
        self.assertEqual(recipe.rules[0].order, ("s2.b2", "s2.b1"))


class CliReviewTests(unittest.TestCase):
    def test_review_prints_questions_with_rules_and_writes_nothing(self) -> None:
        import io
        import json
        import tempfile
        from contextlib import redirect_stdout
        from pathlib import Path

        from pptx2markdown import cli

        from .pptx_factory import build_test_pptx

        with tempfile.TemporaryDirectory() as directory:
            source = build_test_pptx(Path(directory) / "deck.pptx")
            output = io.StringIO()
            with redirect_stdout(output):
                code = cli.main([str(source), "--review", "-o", str(Path(directory) / "out")])
            self.assertEqual(code, 0)
            self.assertFalse((Path(directory) / "out").exists())
        report = json.loads(output.getvalue())
        self.assertEqual(report[0]["source"], "deck.pptx")
        self.assertEqual(report[0]["schema_version"], 1)
        for item in report[0]["items"]:
            self.assertIn(item["suggested"], [option["id"] for option in item["options"]])


if __name__ == "__main__":
    unittest.main()
