"""Decisions the converter makes on its own stay visible and reversible.

Automatic rules that take a block out of the reading order keep it in the slide's
``set_aside`` (listed by audit, restored by ``exclude: false``); decisions that are
guesses are asked in review, with a recipe rule for every answer.
"""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

import pptx2markdown
from pptx2markdown import Recipe, Rule, apply_recipe, review
from pptx2markdown.model import (
    AssetDescriptor,
    ImageBlock,
    PresentationDocument,
    SetAsideBlock,
    SlideDocument,
    SourceDocument,
    TableBlock,
    TableCell,
    TextBlock,
)
from pptx2markdown.recipe import template_key
from pptx2markdown.tables import rows_markdown

from .pptx_factory import build_test_pptx
from .test_slide_furniture import _box, _slide

ASSET = "asset-" + "c" * 16


def _parse(*shapes: str):
    with tempfile.TemporaryDirectory() as directory:
        source = build_test_pptx(Path(directory) / "deck.pptx", _slide(*shapes))
        with pptx2markdown.parse(source, include_assets=False) as presentation:
            return presentation.document, pptx2markdown.audit(source, presentation.document)


def _texts(slide: SlideDocument) -> list[str]:
    return [getattr(block, "text", block.kind) for block in slide.blocks]


class SetAsideTests(unittest.TestCase):
    def test_a_typed_page_number_is_set_aside_listed_and_restorable(self) -> None:
        document, report = _parse(
            _box(2, "Agenda", 0.5, 0.5, 8, 0.6, 28),
            _box(3, "Plan the work", 0.5, 2, 8, 0.6, 14),
            _box(4, "01", 9.4, 7.1, 0.4, 0.3, 12),
        )
        slide = document.slides[0]
        self.assertEqual(_texts(slide), ["Agenda", "Plan the work"])
        (aside,) = slide.set_aside
        self.assertEqual(
            (aside.reason, aside.block.id, aside.after), ("page-number", "s1.b3", "s1.b2")
        )
        self.assertEqual(report.losses, ())
        self.assertEqual(
            [(item.block_id, item.reason, item.text) for item in report.set_aside],
            [("s1.b3", "page-number", "01")],
        )
        restored = apply_recipe(document, Recipe(rules=(Rule(target="s1.b3", exclude=False),)))
        self.assertEqual(_texts(restored.slides[0]), ["Agenda", "Plan the work", "01"])
        self.assertEqual(restored.slides[0].set_aside, ())

    def test_a_title_joined_to_its_badge_can_be_split_again(self) -> None:
        document, _ = _parse(
            _box(2, "1", 0.2, 0.4, 0.5, 0.5, 32),
            _box(3, "Keep children safe", 0.8, 0.4, 7, 0.5, 24),
            _box(4, "Body text under the title", 0.5, 2, 8, 1, 14),
        )
        slide = document.slides[0]
        self.assertEqual(_texts(slide)[0], "1 Keep children safe")
        (aside,) = slide.set_aside
        self.assertEqual(
            (aside.reason, aside.into, aside.joined),
            ("badge-title", "s1.b1", "Keep children safe"),
        )
        restored = apply_recipe(
            document, Recipe(rules=(Rule(target=aside.block.id, exclude=False),))
        )
        self.assertEqual(_texts(restored.slides[0])[:2], ["1", "Keep children safe"])

    def test_a_repeated_heading_is_set_aside_and_asked(self) -> None:
        document, _ = _parse(
            _box(2, "1. Scope", 0.5, 0.5, 8, 0.6, 28),
            _box(3, "1. Scope", 0.5, 2, 8, 0.6, 28),
            _box(4, "What is in and out", 0.5, 3, 8, 0.6, 14),
        )
        slide = document.slides[0]
        self.assertEqual(_texts(slide), ["1. Scope", "What is in and out"])
        (aside,) = slide.set_aside
        self.assertEqual((aside.reason, aside.after), ("duplicate-heading", "s1.b1"))
        (item,) = [item for item in review(document) if item.topic == "duplicate-heading"]
        self.assertEqual(item.suggested, "keep")
        restored = apply_recipe(document, Recipe(rules=(item.option("restore").rule,)))
        self.assertEqual(
            [block.kind for block in restored.slides[0].blocks], ["heading", "text", "text"]
        )

    def test_parallel_numbered_headings_are_asked(self) -> None:
        document, _ = _parse(
            _box(2, "Overview", 0.5, 0.3, 8, 0.6, 32),
            _box(3, "1. Analysis", 0.5, 2, 3, 0.6, 24),
            _box(4, "2. Design", 4, 2, 3, 0.6, 24),
        )
        items = [item for item in review(document) if item.topic == "heading"]
        numbered = [item for item in items if item.reasons == ("parallel-numbered-lines",)]
        self.assertEqual(len(numbered), 2)
        rule = numbered[0].option("text").rule
        changed = apply_recipe(document, Recipe(rules=(rule,)))
        block = next(b for b in changed.slides[0].blocks if b.id == rule.target)
        self.assertIsInstance(block, TextBlock)


def _image_table_document() -> PresentationDocument:
    line = f"![logo](asset://{ASSET})"
    rows = (
        (TableCell(text="Name"), TableCell(text="Mark")),
        (TableCell(text="A"), TableCell(text=line)),
    )
    table = TableBlock(id="s1.b1", rows=rows, markdown=rows_markdown(rows), asset_ids=(ASSET,))
    return PresentationDocument(
        source=SourceDocument(name="deck.pptx", sha256="0" * 64),
        assets=(
            AssetDescriptor(
                id=ASSET,
                kind="image",
                original_name="a.png",
                media_type="image/png",
                size=10,
                sha256="1" * 64,
                source_part="ppt/media/a.png",
            ),  # fmt: skip
        ),
        slides=(
            SlideDocument(
                page=1,
                blocks=(table, TextBlock(id="s1.b2", text="After")),
                set_aside=(
                    SetAsideBlock(
                        reason="table-cell-image",
                        block=ImageBlock(id="s1.b3", asset_id=ASSET, alt_text="logo"),
                        after="s1.b1",
                        into="s1.b1",
                        joined=line,
                    ),
                ),
            ),
        ),
    )


class TableImageTests(unittest.TestCase):
    def test_pictures_written_into_cells_can_be_put_after_the_table(self) -> None:
        document = _image_table_document()
        (item,) = [item for item in review(document) if item.topic == "table-images"]
        self.assertEqual((item.target, item.suggested), ("s1.b1", "keep"))
        result = apply_recipe(document, Recipe(rules=(item.option("after-table").rule,)))
        blocks = result.slides[0].blocks
        self.assertEqual([block.id for block in blocks], ["s1.b1", "s1.b3", "s1.b2"])
        self.assertNotIn("asset://", blocks[0].markdown)
        self.assertEqual(blocks[0].asset_ids, ())


class TemplateTextTests(unittest.TestCase):
    def test_layout_text_repeated_on_slides_is_asked_with_drop_suggested(self) -> None:
        banner = {"text": "Project X", "shape_id": "9", "source_part": "layout"}
        slides = tuple(
            SlideDocument(
                page=page,
                blocks=(
                    TextBlock(id=f"s{page}.b1", text=f"Body {page}"),
                    TextBlock(id=f"s{page}.b2", **banner),
                ),
            )
            for page in (1, 2, 3)
        )
        document = PresentationDocument(
            source=SourceDocument(name="deck.pptx", sha256="0" * 64), slides=slides
        )
        (item,) = [item for item in review(document) if item.topic == "template-text"]
        key = template_key(slides[0].blocks[1])
        self.assertEqual(item.target, f"template[{key}]")
        self.assertEqual(item.suggested, "drop")
        self.assertIn("repeated-on-slides", item.reasons)
        result = apply_recipe(document, Recipe(rules=(item.option("drop").rule,)))
        self.assertEqual(
            [_texts(slide) for slide in result.slides], [["Body 1"], ["Body 2"], ["Body 3"]]
        )
        self.assertIsNone(template_key(slides[0].blocks[0]))


if __name__ == "__main__":
    unittest.main()
