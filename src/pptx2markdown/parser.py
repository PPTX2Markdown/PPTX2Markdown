"""Extraction-free PPTX parser that builds the canonical v2 model."""

from __future__ import annotations

import html
import re
import xml.etree.ElementTree as ET
from dataclasses import dataclass, replace
from pathlib import Path, PurePosixPath
from typing import BinaryIO, Literal

from .assets import AssetLimits, AssetStore, safe_basename
from .attachments import unpack_ole
from .charts import chart_markdown
from .errors import (
    AssetLimitError,
    PackageSecurityError,
    PresentationParseError,
    UnsupportedPresentationError,
)
from .headings import (
    HeadingDetector,
    HeadingHint,
    TextShape,
    heading_hints,
)
from .inheritance import (
    TemplateResolver,
    shape_text,
)
from .inline import (
    finalize,
    finalize_heading,
)
from .model import (
    AttachmentBlock,
    BoundingBox,
    ChartBlock,
    ContentBlock,
    ConversionWarning,
    HeadingBlock,
    ImageBlock,
    OrderAlternative,
    PresentationDocument,
    ReadingOrderReview,
    SetAsideBlock,
    SetAsideReason,
    SlideDocument,
    SmartArtBlock,
    SourceDocument,
    TableBlock,
    TextBlock,
    UnsupportedBlock,
)
from .ooxml import (
    OFFICE_REL_NS,
    OOXMLPackage,
    PackageLimits,
    Relationship,
    SlideEntry,
    resolve_relationship_target,
)
from .paragraphs import (
    Paragraph,
    apply_inherited_lists,
    font_sections,
    join_stacked,
    paragraph_blocks,
    parse_paragraph,
    shape_markdown,
    table_cell_lines,
)
from .reading_order import LayoutNode, geometry_reading_order
from .shapes import (
    NS,
    Shape,
    bbox_model,
    element_shape_id,
    flatten_shapes,
    heading_signals,
    is_decorative,
    is_footer,
    is_typed_page_number,
    local_name,
    table_overlays,
    with_template_style,
)
from .smartart import smartart_markdown
from .tables import (
    GridCell,
    MergedCells,
    caption_rows,
    cell_at,
    cell_bounds,
    cell_in,
    grid_rows,
    rows_markdown,
    table_grid,
)
from .vector import VectorImages, render_vector_images


@dataclass(frozen=True)
class ParseOptions:
    """Public parsing behavior with explicit resource limits."""

    include_assets: bool = True
    include_notes: bool = True
    include_hidden: bool = True
    strict: bool = True
    merged_cells: MergedCells = "fill"
    # "png" has LibreOffice draw EMF/WMF images as PNG (see ``vector``).
    vector_images: VectorImages = "keep"
    package_limits: PackageLimits = PackageLimits()
    asset_limits: AssetLimits = AssetLimits()


@dataclass(frozen=True)
class ParsedComponents:
    """Internal result consumed by the public ParsedPresentation wrapper."""

    document: PresentationDocument
    assets: AssetStore
    source_path: Path | None


class _WarningCollector:
    def __init__(self) -> None:
        self._warnings: list[ConversionWarning] = []

    def add(
        self,
        code: str,
        message: str,
        *,
        slide: int | None = None,
        shape_id: str | None = None,
        asset_id: str | None = None,
    ) -> None:
        self._warnings.append(
            ConversionWarning(
                code=code,
                message=message,
                slide=slide,
                shape_id=shape_id,
                asset_id=asset_id,
            )
        )

    def values(self) -> tuple[ConversionWarning, ...]:
        return tuple(
            sorted(
                self._warnings,
                key=lambda warning: (
                    warning.slide or 0,
                    warning.shape_id or "",
                    warning.code,
                    warning.asset_id or "",
                    warning.message,
                ),
            )
        )


def _image_markdown(alt_text: str, asset_id: str) -> str:
    alt = alt_text.replace("\\", "\\\\").replace("[", r"\[").replace("]", r"\]")
    return f"![{alt}](asset://{asset_id})"


# PowerPoint may store the file a picture was inserted from as its description:
# "C:\\Users\\<account>\\Desktop\\logo.png". That is no description, and it leaks
# the author's account and folders, so such values fall back to the shape name.
_FILE_PATH = re.compile(r"^(?:[A-Za-z]:[\\/]|\\\\|file:|/(?:Users|home|Volumes|private|tmp|var)/)")
_FILE_NAME = re.compile(r"\.(?:png|jpe?g|gif|bmp|tiff?|emf|wmf|svg|webp|ico|heic)$", re.IGNORECASE)


def _is_file_reference(text: str) -> bool:
    value = text.strip()
    return bool(_FILE_PATH.match(value) or _FILE_NAME.search(value))


def _picture_alt_text(element: ET.Element, default: str = "image") -> str:
    properties = element.find(".//p:cNvPr", NS)
    if properties is None:
        return default
    for key in ("descr", "name"):
        value = properties.attrib.get(key, "")
        if value and not _is_file_reference(value):
            return value
    return default


# A number badge ("1", "01", "1.", "Ⅱ") drawn as its own box beside a title is
# part of that title, and a figure with a unit ("4.3명", "62.9조") is large text,
# not a heading, whatever its font size.
_NUMBER_BADGE = re.compile(r"^(?:\d{1,2}|[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]{1,3}|[IVX]{1,4})\.?$")
_FIGURE = re.compile(r"^[+-]?\d[\d.,]*\s*[^\s\d.,]{1,3}$")
_WHOLE_BOLD = re.compile(r"^\*\*(?P<text>[^*]+)\*\*$")
_INCH = 914_400


def _beside(badge: BoundingBox, title: BoundingBox) -> bool:
    """Whether ``title`` sits on the badge's line, starting inside it or just to its right."""

    overlap = min(badge.y + badge.height, title.y + title.height) - max(badge.y, title.y)
    gap = title.x - (badge.x + badge.width)
    return (
        overlap >= 0.5 * min(badge.height, title.height)
        and title.x > badge.x
        and gap <= max(3 * badge.width, _INCH)
    )


@dataclass(frozen=True)
class _Absorbed:
    """A title joined to the number badge before it: old index, badge's new index, words."""

    index: int
    into: int
    words: str


def _merge_number_badges(
    blocks: list[ContentBlock],
) -> tuple[list[ContentBlock], list[int], list[_Absorbed]]:
    """Blocks with badge headings joined to their titles, where each old block went, and
    the titles joined."""

    merged: list[ContentBlock] = []
    moved: list[int] = []
    skip: dict[int, int] = {}
    absorbed: list[_Absorbed] = []
    for index, block in enumerate(blocks):
        if index in skip:
            moved.append(skip[index])
            continue
        if (
            isinstance(block, HeadingBlock)
            and block.source not in {"placeholder", "position"}
            and _FIGURE.match(block.text.strip())
        ):
            block = TextBlock(
                text=block.text, shape_id=block.shape_id, bbox=block.bbox,
                source_part=block.source_part,
            )  # fmt: skip
        elif (
            isinstance(block, HeadingBlock)
            and block.bbox is not None
            and _NUMBER_BADGE.match(block.text.strip())
        ):
            for later in range(index + 1, len(blocks)):
                title = blocks[later]
                if isinstance(title, ImageBlock):
                    continue
                if (
                    isinstance(title, (TextBlock, HeadingBlock))
                    and title.bbox is not None
                    and "\n" not in title.text.strip()
                    and _beside(block.bbox, title.bbox)
                ):
                    words = title.text.strip()
                    if (bold := _WHOLE_BOLD.match(words)) is not None:
                        words = bold.group("text").strip()
                    block = block.model_copy(
                        update={
                            "text": f"{block.text.strip()} {words}",
                            "bbox": _union(block.bbox, title.bbox),
                        }
                    )
                    skip[later] = len(merged)
                    absorbed.append(_Absorbed(later, len(merged), words))
                break
        moved.append(len(merged))
        merged.append(block)
    return merged, moved, absorbed


def _union(first: BoundingBox, second: BoundingBox) -> BoundingBox:
    left, top = min(first.x, second.x), min(first.y, second.y)
    right = max(first.x + first.width, second.x + second.width)
    bottom = max(first.y + first.height, second.y + second.height)
    return BoundingBox(x=left, y=top, width=right - left, height=bottom - top)


@dataclass
class _Pending:
    """A block set aside while a slide is parsed, placed by old block indexes.

    ``position`` is where it would have stood among the slide's blocks (before the
    block of that index); ``into`` the index of the block that took it in.
    """

    reason: SetAsideReason
    block: ContentBlock
    position: int
    into: int | None = None
    joined: str | None = None


class _PresentationParser:
    def __init__(
        self, source: Path | bytes, options: ParseOptions, *, name: str | None = None
    ) -> None:
        self.source = source
        self.name = name or (source.name if isinstance(source, Path) else "presentation.pptx")
        self.source_path = source if isinstance(source, Path) else None
        self.options = options
        self.assets = AssetStore(options.asset_limits)
        self.warnings = _WarningCollector()
        # Blocks set aside on the slide being parsed, and the index its next block gets.
        self._pending: list[_Pending] = []
        self._position = 0

    def parse(self) -> ParsedComponents:
        try:
            with OOXMLPackage(self.source, self.options.package_limits, name=self.name) as package:
                templates = TemplateResolver(package)
                sections = package.slide_sections()
                slides: list[SlideDocument] = []
                for entry in package.slide_entries():
                    try:
                        slide = self._parse_slide(package, entry, templates)
                    except Exception as exc:
                        if self.options.strict:
                            raise PresentationParseError(
                                self.name,
                                str(exc),
                                slide_number=entry.page,
                            ) from exc
                        self.warnings.add(
                            "slide-parse-failed",
                            str(exc),
                            slide=entry.page,
                        )
                        slide = SlideDocument(page=entry.page)
                    if entry.slide_id in sections:
                        slide = slide.model_copy(update={"section": sections[entry.slide_id]})
                    if self.options.include_hidden or not slide.hidden:
                        slides.append(slide)

                if self.options.vector_images == "png" and self.options.include_assets:
                    _, failed = render_vector_images(self.assets)
                    for asset_id in failed:
                        self.warnings.add(
                            "vector-image-not-converted",
                            "LibreOffice could not draw this EMF/WMF image; it is kept as is",
                            asset_id=asset_id,
                        )
                document = PresentationDocument(
                    source=SourceDocument(
                        name=safe_basename(self.name, fallback="presentation.pptx"),
                        sha256=package.source_sha256,
                    ),
                    assets=self.assets.descriptors(),
                    slides=tuple(slides),
                    warnings=self.warnings.values(),
                )
                return ParsedComponents(document, self.assets, self.source_path)
        except Exception:
            self.assets.close()
            raise

    def _parse_slide(
        self, package: OOXMLPackage, entry: SlideEntry, templates: TemplateResolver
    ) -> SlideDocument:
        root = package.xml(entry.part_name)
        hidden = str(root.attrib.get("show", "1")).strip().casefold() in {
            "0",
            "false",
            "off",
        }
        tree = root.find("./p:cSld/p:spTree", NS)
        if tree is None:
            raise ValueError("missing p:cSld/p:spTree")
        relationships = package.relationships(entry.part_name)
        template = templates.for_slide(entry.part_name, root)
        shapes = flatten_shapes(tree)
        shapes.extend(
            Shape(
                element=inherited.element,
                tag="sp",
                shape_id=element_shape_id(inherited.element),
                bbox=inherited.bbox,
                source_order=len(shapes) + offset,
                source_part=inherited.source_part,
                template_part=inherited.part_name,
            )
            for offset, inherited in enumerate(template.inherited_text_shapes())
        )
        shapes.extend(
            Shape(
                element=inherited.element,
                tag="pic",
                shape_id=element_shape_id(inherited.element),
                bbox=inherited.bbox,
                source_order=len(shapes) + offset,
                source_part=inherited.source_part,
                template_part=inherited.part_name,
            )
            for offset, inherited in enumerate(template.inherited_pictures())
        )
        slide_size = package.slide_size()
        self._pending = []
        page_numbers = [
            shape
            for shape in shapes
            if is_typed_page_number(shape_text(shape.element), shape.bbox, entry.page, slide_size)
        ]
        styled = [
            with_template_style(shape, template)
            for shape in shapes
            if all(shape is not number for number in page_numbers)
        ]
        layout = [
            LayoutNode(
                shape,
                shape.source_order,
                shape.bbox,
                # A background covering the slide overlaps every region and would leave
                # no gap to cut; it takes no part in finding them and is read last.
                structure=not (
                    is_footer(shape)
                    or is_decorative(shape, shape_text(shape.element))
                    or template.covers_slide(shape.bbox)
                ),
                groups=shape.groups,
                # Frames, labelled shapes and pictures hold what they enclose.
                container=shape.tag in {"sp", "pic"}
                and shape.source_part == "slide"
                and not is_footer(shape)
                and not template.covers_slide(shape.bbox),
                annotated=shape.tag == "pic",
            )
            for shape in styled
        ]
        order_notes: list[str] = []
        ordered_shapes = geometry_reading_order(layout, notes=order_notes)
        # Where the geometry allows another order, keep the candidates for review.
        candidates = (
            [
                ("rows first", geometry_reading_order(layout, prefer="rows")),
                ("columns allowing overlap", geometry_reading_order(layout, loose=True)),
                ("as stored in the file", list(styled)),
            ]
            if order_notes
            else []
        )
        hints = heading_hints([heading_signals(shape) for shape in ordered_shapes])
        detector = HeadingDetector()
        overlays = table_overlays(ordered_shapes)
        in_tables = {id(picture.element) for pictures in overlays.values() for picture in pictures}
        blocks: list[ContentBlock] = []
        shape_blocks: dict[int, range] = {}
        for shape, hint in zip(ordered_shapes, hints):
            if id(shape.element) in in_tables:
                continue
            first = self._position = len(blocks)
            if shape.tag in {"sp", "cxnSp"}:
                shape_relationships = (
                    package.relationships(shape.template_part)
                    if shape.template_part is not None
                    else relationships
                )
                if shape.element.find("./p:spPr/a:blipFill/a:blip", NS) is not None:
                    # A shape filled with a picture shows that picture.
                    blocks.extend(self._picture_blocks(package, entry, shape, shape_relationships))
                blocks.extend(
                    self._text_shape_blocks(entry, shape, shape_relationships, hint, detector)
                )
            else:
                blocks.extend(
                    self._shape_blocks(
                        package,
                        entry,
                        shape,
                        package.relationships(shape.template_part)
                        if shape.template_part is not None
                        else relationships,
                        overlays.get(id(shape.element), []),
                    )
                )
            shape_blocks[id(shape.element)] = range(first, len(blocks))
        for number in page_numbers:
            text = " ".join(shape_text(number.element).split())
            self._pending.append(
                _Pending(
                    "page-number",
                    TextBlock(
                        text=finalize(text),
                        shape_id=number.shape_id,
                        bbox=bbox_model(number.bbox),
                        source_part=number.source_part,
                    ),
                    position=len(blocks),
                )
            )
        old_blocks = blocks
        blocks, moved, absorbed_titles = _merge_number_badges(blocks)
        titles = {absorbed.index: absorbed for absorbed in absorbed_titles}
        for index, absorbed in titles.items():
            self._pending.append(
                _Pending(
                    "badge-title",
                    old_blocks[index],
                    position=index,
                    into=index,
                    joined=absorbed.words,
                )
            )
        heading_indexes = [i for i, block in enumerate(blocks) if isinstance(block, HeadingBlock)]
        if len(heading_indexes) == 1:
            # A slide's only heading is its title.
            index = heading_indexes[0]
            blocks[index] = blocks[index].model_copy(update={"level": 1})
        notes = self._notes(package, entry.part_name) if self.options.include_notes else None
        ids = [f"s{entry.page}.b{index}" for index in range(1, len(blocks) + 1)]
        alternatives: list[OrderAlternative] = []
        for label, shapes_in_order in candidates:
            order = tuple(
                dict.fromkeys(
                    ids[moved[index]]
                    for shape in shapes_in_order
                    for index in shape_blocks.get(id(shape.element), ())
                )
            )
            known = [tuple(ids), *(alternative.block_ids for alternative in alternatives)]
            if len(order) == len(ids) and order not in known:
                alternatives.append(OrderAlternative(label=label, block_ids=order))
        set_aside: list[SetAsideBlock] = []
        for pending in sorted(self._pending, key=lambda item: item.position):
            # The block it followed: the nearest earlier block still shown.
            after = None
            for index in range(pending.position - 1, -1, -1):
                if index not in titles:
                    after = ids[moved[index]]
                    break
            into = None
            if pending.into is not None:
                into = ids[moved[pending.into]]
            set_aside.append(
                SetAsideBlock(
                    reason=pending.reason,
                    block=pending.block.model_copy(
                        update={"id": f"s{entry.page}.b{len(ids) + len(set_aside) + 1}"}
                    ),
                    after=after,
                    into=into,
                    joined=pending.joined,
                )
            )
        self._pending = []
        return SlideDocument(
            page=entry.page,
            hidden=hidden,
            blocks=tuple(
                block.model_copy(update={"id": block_id}) for block_id, block in zip(ids, blocks)
            ),
            notes=notes,
            reading_order=(
                ReadingOrderReview(reasons=tuple(order_notes), alternatives=tuple(alternatives))
                if alternatives
                else None
            ),
            set_aside=tuple(set_aside),
        )

    def _shape_blocks(
        self,
        package: OOXMLPackage,
        entry: SlideEntry,
        shape: Shape,
        relationships: dict[str, Relationship],
        overlays: list[Shape],
    ) -> list[ContentBlock]:
        if shape.tag == "pic":
            return self._picture_blocks(package, entry, shape, relationships)
        if shape.tag == "graphicFrame":
            return self._graphic_frame_blocks(package, entry, shape, relationships, overlays)
        return []

    def _text_shape_blocks(
        self,
        entry: SlideEntry,
        shape: Shape,
        relationships: dict[str, Relationship],
        hint: HeadingHint,
        detector: HeadingDetector,
    ) -> list[ContentBlock]:
        body = shape.element.find("./p:txBody", NS)
        if body is None or is_footer(shape):
            return []
        paragraphs: list[Paragraph] = []
        unconverted_math = 0
        for element in body.findall("./a:p", NS):
            paragraph, unconverted = parse_paragraph(element, relationships)
            unconverted_math += unconverted
            if paragraph.text:
                paragraphs.append(paragraph)
        if unconverted_math:
            self.warnings.add(
                "math-unconverted",
                f"{unconverted_math} equation(s) could not be converted to LaTeX",
                slide=entry.page,
                shape_id=shape.shape_id,
            )
        if not paragraphs:
            return []

        paragraphs = join_stacked(apply_inherited_lists(paragraphs, shape.style))
        if all(p.uniform_emphasis for p in paragraphs) and (
            len(paragraphs) > 1 or sum(len(p.plain) for p in paragraphs) > 60
        ):
            # A whole text box set in bold is styled, not emphasised; a short bold
            # label on its own keeps its emphasis as a hint that it is a subheading.
            paragraphs = [replace(p, rich=p.text) for p in paragraphs]
        heading = detector.classify(
            TextShape(
                markdown=shape_markdown(paragraphs),
                plain=" ".join(p.plain for p in paragraphs if p.plain),
                placeholder_type=shape.style.placeholder_type,
                font_pt=shape.style.font_pt,
                has_list=any(p.is_list for p in paragraphs),
                has_math=any(p.math for p in paragraphs),
                font_sections=font_sections(paragraphs),
            ),
            hint,
        )
        bbox = bbox_model(shape.bbox)
        if heading == "duplicate":
            for block in paragraph_blocks(paragraphs, shape=shape, bbox=bbox_model(shape.bbox)):
                self._pending.append(_Pending("duplicate-heading", block, self._position))
            return []
        if heading is None:
            return paragraph_blocks(paragraphs, shape=shape, bbox=bbox)
        provenance = {"shape_id": shape.shape_id, "bbox": bbox, "source_part": shape.source_part}
        blocks: list[ContentBlock] = [
            HeadingBlock(
                text=finalize_heading(heading.text),
                level=heading.level,
                source=heading.source,
                **provenance,
            )
        ]
        if heading.trailing:
            blocks.append(TextBlock(text=finalize(heading.trailing), **provenance))
        return blocks

    def _register_related_asset(
        self,
        package: OOXMLPackage,
        *,
        source_part: str,
        relationship: Relationship,
        kind: Literal["image", "attachment"],
        slide: int,
        shape_id: str | None,
    ):
        if relationship.external:
            self.warnings.add(
                "external-asset-ignored",
                f"external asset was not downloaded: {relationship.target}",
                slide=slide,
                shape_id=shape_id,
            )
            return None
        target = resolve_relationship_target(source_part, relationship)
        if target is None or not package.exists(target):
            self.warnings.add(
                "asset-target-missing",
                f"asset relationship target is unavailable: {relationship.target}",
                slide=slide,
                shape_id=shape_id,
            )
            return None
        return self._register_part(package, target, kind=kind, slide=slide, shape_id=shape_id)

    def _register_part(
        self,
        package: OOXMLPackage,
        target: str,
        *,
        kind: Literal["image", "attachment"],
        slide: int,
        shape_id: str | None,
    ):
        try:
            with package.open_part(target) as stream:
                return self.assets.register_stream(
                    stream,
                    logical_key=target,
                    kind=kind,
                    original_name=PurePosixPath(target).name,
                    source_part=target,
                    preserve_payload=self.options.include_assets,
                )
        except AssetLimitError as exc:
            if self.options.strict:
                raise
            self.warnings.add(
                "asset-limit-exceeded",
                str(exc),
                slide=slide,
                shape_id=shape_id,
            )
            return None

    def _smartart_blocks(
        self,
        package: OOXMLPackage,
        entry: SlideEntry,
        shape: Shape,
        data_part: str,
        bbox: BoundingBox | None,
    ) -> list[ContentBlock]:
        provenance = {"shape_id": shape.shape_id, "bbox": bbox}
        try:
            conversion = smartart_markdown(package, data_part)
        except (PackageSecurityError, AssetLimitError):
            raise
        except Exception as exc:  # smartart2md on a malformed data model
            self.warnings.add(
                "smartart-conversion-failed",
                f"SmartArt could not be converted: {type(exc).__name__}: {exc}",
                slide=entry.page,
                shape_id=shape.shape_id,
            )
            return [UnsupportedBlock(message="SmartArt could not be converted", **provenance)]

        asset_ids: list[str] = []

        def picture(part: str) -> str:
            descriptor = self._register_part(
                package, part, kind="image", slide=entry.page, shape_id=shape.shape_id
            )
            if descriptor is None:
                return ""
            asset_ids.append(descriptor.id)
            return _image_markdown("image", descriptor.id)

        markdown = conversion.render(picture)
        if markdown:
            return [
                SmartArtBlock(
                    markdown=markdown, asset_ids=tuple(dict.fromkeys(asset_ids)), **provenance
                )
            ]
        if conversion.content_points:
            count = conversion.content_points
            label = f"{count} unlabeled node{'' if count == 1 else 's'}"
            return [SmartArtBlock(markdown=f"[smartart: {label}]", **provenance)]
        self.warnings.add(
            "smartart-empty",
            "SmartArt has no content nodes",
            slide=entry.page,
            shape_id=shape.shape_id,
        )
        return []

    def _ole_attachment(
        self,
        package: OOXMLPackage,
        entry: SlideEntry,
        shape: Shape,
        ole: ET.Element,
        relationships: dict[str, Relationship],
    ):
        """The embedded file, unpacked from its OLE compound file when it has one."""

        relationship = relationships.get(ole.attrib.get(f"{{{OFFICE_REL_NS}}}id", ""))
        if relationship is None:
            return None
        target = (
            None
            if relationship.external
            else resolve_relationship_target(entry.part_name, relationship)
        )
        if target is not None and target.casefold().endswith(".bin") and package.exists(target):
            limit = self.options.asset_limits.max_single_asset_bytes
            with package.open_part(target) as stream:
                data = stream.read(limit + 1)
            unpacked = None
            if len(data) <= limit:
                stem = safe_basename(
                    ole.attrib.get("name") or PurePosixPath(target).stem, fallback="attachment"
                )
                try:
                    unpacked = unpack_ole(data, prog_id=ole.attrib.get("progId", ""), stem=stem)
                except ValueError as exc:
                    self.warnings.add(
                        "ole-unpack-failed",
                        f"embedded OLE object kept as stored: {exc}",
                        slide=entry.page,
                        shape_id=shape.shape_id,
                    )
            if len(data) <= limit:
                if unpacked is not None:
                    payload, name, key = unpacked.payload, unpacked.name, f"{target}#payload"
                else:
                    # Kept as stored, it is still better named after the object
                    # ("Slide.bin") than after its part ("oleObject2.bin").
                    payload, name, key = data, f"{stem}.bin", target
                try:
                    return self.assets.register_bytes(
                        payload,
                        logical_key=key,
                        kind="attachment",
                        original_name=name,
                        source_part=target,
                        preserve_payload=self.options.include_assets,
                    )
                except AssetLimitError as exc:
                    if self.options.strict:
                        raise
                    self.warnings.add(
                        "asset-limit-exceeded", str(exc), slide=entry.page, shape_id=shape.shape_id
                    )
                    return None
        return self._register_related_asset(
            package,
            source_part=entry.part_name,
            relationship=relationship,
            kind="attachment",
            slide=entry.page,
            shape_id=shape.shape_id,
        )

    def _picture_blocks(
        self,
        package: OOXMLPackage,
        entry: SlideEntry,
        shape: Shape,
        relationships: dict[str, Relationship],
    ) -> list[ContentBlock]:
        blocks: list[ContentBlock] = []
        bbox = bbox_model(shape.bbox)
        # A picture drawn from the layout or master resolves its links from that part.
        part_name = shape.template_part or entry.part_name
        blip = shape.element.find(".//a:blip", NS)
        rid = blip.attrib.get(f"{{{OFFICE_REL_NS}}}embed", "") if blip is not None else ""
        relationship = relationships.get(rid)
        if relationship is not None:
            descriptor = self._register_related_asset(
                package,
                source_part=part_name,
                relationship=relationship,
                kind="image",
                slide=entry.page,
                shape_id=shape.shape_id,
            )
            if descriptor is not None:
                alt_text = _picture_alt_text(shape.element)
                blocks.append(
                    ImageBlock(
                        asset_id=descriptor.id,
                        alt_text=alt_text,
                        shape_id=shape.shape_id,
                        bbox=bbox,
                        source_part=shape.source_part,
                    )
                )
        elif rid:
            self.warnings.add(
                "image-relationship-missing",
                f"image relationship not found: {rid}",
                slide=entry.page,
                shape_id=shape.shape_id,
            )

        for tag in ("audioFile", "videoFile"):
            media = shape.element.find(f".//a:{tag}", NS)
            media_rid = (
                media.attrib.get(f"{{{OFFICE_REL_NS}}}link", "") if media is not None else ""
            )
            media_relationship = relationships.get(media_rid)
            if media_relationship is None:
                continue
            descriptor = self._register_related_asset(
                package,
                source_part=part_name,
                relationship=media_relationship,
                kind="attachment",
                slide=entry.page,
                shape_id=shape.shape_id,
            )
            if descriptor is not None:
                blocks.append(
                    AttachmentBlock(
                        asset_id=descriptor.id,
                        label=descriptor.original_name,
                        shape_id=shape.shape_id,
                        bbox=bbox,
                    )
                )
        return blocks

    def _chart_block(
        self,
        package: OOXMLPackage,
        entry: SlideEntry,
        shape: Shape,
        part_name: str,
        bbox: BoundingBox | None,
    ) -> ChartBlock | UnsupportedBlock | None:
        try:
            conversion = chart_markdown(package, part_name)
        except (PresentationParseError, PackageSecurityError):
            raise
        except Exception as exc:  # third-party converter: report and keep the slide
            self.warnings.add(
                "chart-conversion-failed",
                f"chart conversion failed: {type(exc).__name__}: {exc}",
                slide=entry.page,
                shape_id=shape.shape_id,
            )
            return UnsupportedBlock(
                message="chart conversion failed", shape_id=shape.shape_id, bbox=bbox
            )
        for message in conversion.rejected_workbooks:
            self.warnings.add(
                "chart-workbook-rejected",
                f"embedded chart workbook rejected; using cached chart values: {message}",
                slide=entry.page,
                shape_id=shape.shape_id,
            )
        if not conversion.markdown:
            return None
        return ChartBlock(markdown=conversion.markdown, shape_id=shape.shape_id, bbox=bbox)

    def _table_block(
        self,
        package: OOXMLPackage,
        entry: SlideEntry,
        shape: Shape,
        table: ET.Element,
        relationships: dict[str, Relationship],
        overlays: list[Shape],
    ) -> TableBlock | None:
        unconverted_math = 0

        def cell_lines(cell: ET.Element) -> list[str]:
            nonlocal unconverted_math
            lines, missing = table_cell_lines(cell, relationships)
            unconverted_math += missing
            return lines

        grid = table_grid(table, cell_lines)
        if not grid:
            return None
        if unconverted_math:
            self.warnings.add(
                "math-unconverted",
                f"{unconverted_math} equation(s) could not be converted to LaTeX",
                slide=entry.page,
                shape_id=shape.shape_id,
            )

        asset_ids: list[str] = []

        def add_image(
            cell: GridCell | None, rid: str, alt_text: str, owner: str | None
        ) -> tuple[str, str] | None:
            relationship = relationships.get(rid)
            if relationship is None:
                if rid:
                    self.warnings.add(
                        "image-relationship-missing",
                        f"image relationship not found: {rid}",
                        slide=entry.page,
                        shape_id=owner,
                    )
                return None
            descriptor = self._register_related_asset(
                package,
                source_part=entry.part_name,
                relationship=relationship,
                kind="image",
                slide=entry.page,
                shape_id=owner,
            )
            if descriptor is None or cell is None:
                return None
            line = _image_markdown(alt_text, descriptor.id)
            cell.lines.append(line)
            asset_ids.append(descriptor.id)
            return descriptor.id, line

        bounds = cell_bounds(table, shape.bbox) if shape.bbox is not None else None
        for picture in overlays:
            left, top, right, bottom = picture.bbox  # type: ignore[misc]
            cell = (
                cell_at(grid, bounds, ((left + right) // 2, (top + bottom) // 2))
                if bounds
                else None
            )
            blip = picture.element.find(".//a:blip", NS)
            rid = blip.attrib.get(f"{{{OFFICE_REL_NS}}}embed", "") if blip is not None else ""
            alt_text = _picture_alt_text(picture.element)
            placed = add_image(cell, rid, alt_text, picture.shape_id)
            if placed is not None:
                # Written into the cell under its centre; kept so a recipe can put the
                # picture back after the table instead.
                asset_id, line = placed
                self._pending.append(
                    _Pending(
                        "table-cell-image",
                        ImageBlock(
                            asset_id=asset_id,
                            alt_text=alt_text,
                            shape_id=picture.shape_id,
                            bbox=bbox_model(picture.bbox),
                            source_part=picture.source_part,
                        ),  # fmt: skip
                        position=self._position + 1,
                        into=self._position,
                        joined=line,
                    )
                )
        for row_index, row in enumerate(table.findall("./a:tr", NS)):
            for column, element in enumerate(row.findall("./a:tc", NS)):
                blip = element.find("./a:tcPr/a:blipFill/a:blip", NS)
                if blip is not None:
                    rid = blip.attrib.get(f"{{{OFFICE_REL_NS}}}embed", "")
                    add_image(cell_in(grid, row_index, column), rid, "image", shape.shape_id)

        rows = grid_rows(grid)
        captions = caption_rows(rows)
        return TableBlock(
            markdown=rows_markdown(
                rows, merged_cells=self.options.merged_cells, caption_rows=captions
            ),
            rows=rows,
            caption_rows=captions,
            merged_cells=self.options.merged_cells,
            asset_ids=tuple(dict.fromkeys(asset_ids)),
            shape_id=shape.shape_id,
            bbox=bbox_model(shape.bbox),
        )

    def _graphic_frame_blocks(
        self,
        package: OOXMLPackage,
        entry: SlideEntry,
        shape: Shape,
        relationships: dict[str, Relationship],
        overlays: list[Shape],
    ) -> list[ContentBlock]:
        bbox = bbox_model(shape.bbox)
        table = shape.element.find(".//a:tbl", NS)
        if table is not None:
            block = self._table_block(package, entry, shape, table, relationships, overlays)
            return [block] if block is not None else []

        chart = shape.element.find(".//c:chart", NS)
        if chart is None:
            chart = shape.element.find(".//cx:chart", NS)
        if chart is not None:
            rid = chart.attrib.get(f"{{{OFFICE_REL_NS}}}id", "")
            relationship = relationships.get(rid)
            if relationship is not None and not relationship.external:
                target = resolve_relationship_target(entry.part_name, relationship)
                if target is not None and package.exists(target):
                    block = self._chart_block(package, entry, shape, target, bbox)
                    if block is not None:
                        return [block]
            self.warnings.add(
                "chart-data-unavailable",
                "chart relationship or cached data is unavailable",
                slide=entry.page,
                shape_id=shape.shape_id,
            )
            return [
                UnsupportedBlock(
                    message="chart data unavailable",
                    shape_id=shape.shape_id,
                    bbox=bbox,
                )
            ]

        diagram = shape.element.find(".//dgm:relIds", NS)
        if diagram is not None:
            rid = diagram.attrib.get(f"{{{OFFICE_REL_NS}}}dm", "")
            relationship = relationships.get(rid)
            if relationship is not None and not relationship.external:
                target = resolve_relationship_target(entry.part_name, relationship)
                if target is not None and package.exists(target):
                    return self._smartart_blocks(package, entry, shape, target, bbox)
            self.warnings.add(
                "smartart-data-unavailable",
                "SmartArt data relationship is unavailable",
                slide=entry.page,
                shape_id=shape.shape_id,
            )
            return [
                UnsupportedBlock(
                    message="SmartArt data unavailable",
                    shape_id=shape.shape_id,
                    bbox=bbox,
                )
            ]

        ole = shape.element.find(".//p:oleObj", NS)
        if ole is not None:
            descriptor = self._ole_attachment(package, entry, shape, ole, relationships)
            if descriptor is not None:
                return [
                    AttachmentBlock(
                        asset_id=descriptor.id,
                        label=descriptor.original_name,
                        program=ole.attrib.get("progId") or None,
                        shape_id=shape.shape_id,
                        bbox=bbox,
                    )
                ]

        model = next(
            (element for element in shape.element.iter() if local_name(element.tag) == "model3d"),
            None,
        )
        if model is not None:
            model_blocks: list[ContentBlock] = []
            preview = next(
                (element for element in model.iter() if local_name(element.tag) == "blip"),
                None,
            )
            preview_rid = (
                preview.attrib.get(f"{{{OFFICE_REL_NS}}}embed", "") if preview is not None else ""
            )
            preview_relationship = relationships.get(preview_rid)
            if preview_relationship is not None:
                preview_descriptor = self._register_related_asset(
                    package,
                    source_part=entry.part_name,
                    relationship=preview_relationship,
                    kind="image",
                    slide=entry.page,
                    shape_id=shape.shape_id,
                )
                if preview_descriptor is not None:
                    alt_text = _picture_alt_text(shape.element, "3D model preview")
                    model_blocks.append(
                        ImageBlock(
                            asset_id=preview_descriptor.id,
                            alt_text=alt_text,
                            shape_id=shape.shape_id,
                            bbox=bbox,
                        )
                    )
            rid = model.attrib.get(f"{{{OFFICE_REL_NS}}}embed", "")
            relationship = relationships.get(rid)
            if relationship is not None:
                descriptor = self._register_related_asset(
                    package,
                    source_part=entry.part_name,
                    relationship=relationship,
                    kind="attachment",
                    slide=entry.page,
                    shape_id=shape.shape_id,
                )
                if descriptor is not None:
                    model_blocks.append(
                        AttachmentBlock(
                            asset_id=descriptor.id,
                            label=descriptor.original_name,
                            shape_id=shape.shape_id,
                            bbox=bbox,
                        )
                    )
            if model_blocks:
                return model_blocks

        self.warnings.add(
            "unsupported-graphic-frame",
            "graphic frame type is not supported",
            slide=entry.page,
            shape_id=shape.shape_id,
        )
        return [
            UnsupportedBlock(
                message="unsupported graphic frame",
                shape_id=shape.shape_id,
                bbox=bbox,
            )
        ]

    def _notes(self, package: OOXMLPackage, slide_part: str) -> str | None:
        relationships = package.relationships(slide_part)
        notes_relationship = next(
            (
                relationship
                for relationship in relationships.values()
                if relationship.type.endswith("/notesSlide") and not relationship.external
            ),
            None,
        )
        if notes_relationship is None:
            return None
        target = resolve_relationship_target(slide_part, notes_relationship)
        if target is None or not package.exists(target):
            return None
        root = package.xml(target)
        paragraphs: list[str] = []
        for shape in root.findall(".//p:sp", NS):
            placeholder = shape.find("./p:nvSpPr/p:nvPr/p:ph", NS)
            placeholder_type = (
                placeholder.attrib.get("type", "body") if placeholder is not None else ""
            )
            if placeholder_type in {"hdr", "ftr", "dt", "sldNum"}:
                continue
            # LibreOffice writes the page number as a plain text box on the notes page.
            if placeholder is None and shape_text(shape).strip().isdigit():
                continue
            for paragraph in shape.findall("./p:txBody/a:p", NS):
                text = "".join(node.text or "" for node in paragraph.findall(".//a:t", NS))
                text = re.sub(r"\s+", " ", html.unescape(text)).strip()
                if text:
                    paragraphs.append(text)
        return "\n".join(paragraphs) or None


def parse_components(
    source: str | Path | bytes | BinaryIO,
    *,
    options: ParseOptions | None = None,
    name: str | None = None,
) -> ParsedComponents:
    """Parse one PPTX, from a local path or in memory, into canonical components.

    ``source`` may be a path, the file's bytes, or a binary stream (read to its end,
    up to ``PackageLimits.max_package_bytes``). ``name`` is the file name recorded in
    the document for in-memory input.
    """

    options = options or ParseOptions()
    if isinstance(source, (str, Path)):
        path = Path(source).expanduser()
        if path.suffix.casefold() != ".pptx":
            raise UnsupportedPresentationError("only .pptx files are supported")
        if not path.is_file():
            raise FileNotFoundError(path)
        payload: Path | bytes = path.resolve()
        label = name or path.name
    else:
        limit = options.package_limits.max_package_bytes
        if isinstance(source, (bytes, bytearray, memoryview)):
            data = bytes(source)
        elif hasattr(source, "read"):
            data = source.read(limit + 1)
            if not isinstance(data, bytes):
                raise TypeError("the stream must be opened in binary mode")
        else:
            raise TypeError("source must be a path, bytes or a binary stream")
        if len(data) > limit:
            raise PackageSecurityError(f"presentation exceeds {limit} bytes")
        # A compound file goes on to the package, which explains encryption or .ppt.
        if not data.startswith((b"PK", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1")):
            raise UnsupportedPresentationError("input is not a .pptx (ZIP) package")
        payload = data
        label = name or "presentation.pptx"
    try:
        return _PresentationParser(payload, options, name=label).parse()
    except (PresentationParseError, PackageSecurityError, AssetLimitError):
        raise
    except Exception as exc:
        raise PresentationParseError(label, str(exc)) from exc
