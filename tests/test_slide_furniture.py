"""Number badges beside titles, figures in large type, and page numbers typed by hand."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

import pptx2markdown
from pptx2markdown.model import HeadingBlock, TextBlock

from .pptx_factory import build_test_pptx

INCH = 914_400


def _box(shape_id: int, text: str, x: float, y: float, w: float, h: float, pt: int) -> str:
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{shape_id}" name="T{shape_id}"/><p:cNvSpPr txBox="1"/>'
        f'<p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{int(x * INCH)}" y="{int(y * INCH)}"/>'
        f'<a:ext cx="{int(w * INCH)}" cy="{int(h * INCH)}"/></a:xfrm></p:spPr><p:txBody>'
        f'<a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="{pt * 100}"/><a:t>{text}</a:t></a:r>'
        "</a:p></p:txBody></p:sp>"
    )


def _slide(*shapes: str) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/>'
        "</p:nvGrpSpPr><p:grpSpPr/>" + "".join(shapes) + "</p:spTree></p:cSld></p:sld>"
    )


class SlideFurnitureTests(unittest.TestCase):
    def _blocks(self, *shapes: str):
        with tempfile.TemporaryDirectory() as directory:
            source = build_test_pptx(Path(directory) / "deck.pptx", _slide(*shapes))
            with pptx2markdown.parse(source, include_assets=False) as presentation:
                report = pptx2markdown.audit(source, presentation.document)
                return presentation.document.slides[0].blocks, report

    def test_a_number_badge_joins_the_title_beside_it(self) -> None:
        blocks, _ = self._blocks(
            _box(2, "1", 0.2, 0.4, 0.5, 0.5, 32),
            _box(3, "Keep children safe", 0.8, 0.4, 7, 0.5, 24),
            _box(4, "Body text under the title", 0.5, 2, 8, 1, 14),
        )
        self.assertIsInstance(blocks[0], HeadingBlock)
        self.assertEqual(blocks[0].text, "1 Keep children safe")
        self.assertEqual(len(blocks), 2)

    def test_a_badge_overlapped_by_its_title_still_joins(self) -> None:
        blocks, _ = self._blocks(
            _box(2, "1.", 0.7, 0.2, 1, 0.5, 32),
            _box(3, "Requirements", 1, 0.2, 4, 0.5, 24),
        )
        self.assertEqual(blocks[0].text, "1. Requirements")

    def test_a_figure_in_large_type_is_not_a_heading(self) -> None:
        blocks, _ = self._blocks(
            _box(2, "Deaths per 100,000 children", 0.5, 0.5, 8, 0.6, 20),
            _box(3, "4.3명", 6, 3, 1, 0.6, 40),
        )
        figure = next(block for block in blocks if "4.3" in getattr(block, "text", ""))
        self.assertIsInstance(figure, TextBlock)

    def test_a_typed_page_number_is_dropped_and_not_reported_lost(self) -> None:
        blocks, report = self._blocks(
            _box(2, "Agenda", 0.5, 0.5, 8, 0.6, 28),
            _box(3, "01", 9.4, 7.1, 0.4, 0.3, 12),
        )
        self.assertEqual([getattr(block, "text", "") for block in blocks], ["Agenda"])
        self.assertEqual(report.losses, ())

    def test_a_slide_number_field_takes_its_decoration_along(self) -> None:
        field = _box(3, "", 9, 7.1, 0.8, 0.3, 10).replace(
            '<a:r><a:rPr sz="1000"/><a:t></a:t></a:r>',
            '<a:fld id="{1}" type="slidenum"><a:t>1</a:t></a:fld><a:r><a:t>/67</a:t></a:r>',
        )
        blocks, _ = self._blocks(_box(2, "Agenda", 0.5, 0.5, 8, 0.6, 28), field)
        self.assertEqual([getattr(block, "text", "") for block in blocks], ["Agenda"])

    def test_a_matching_number_in_the_body_or_title_band_stays(self) -> None:
        blocks, _ = self._blocks(
            _box(2, "Agenda", 0.5, 0.5, 8, 0.6, 28),
            _box(3, "1", 4, 3, 0.4, 0.3, 12),
            _box(4, "1", 9.4, 0.1, 0.4, 0.3, 12),
        )
        self.assertEqual([getattr(block, "text", "") for block in blocks].count("1"), 2)


if __name__ == "__main__":
    unittest.main()
