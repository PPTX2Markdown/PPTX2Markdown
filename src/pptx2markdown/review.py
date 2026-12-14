"""Where the deterministic converter is least sure, as questions with recipe answers.

The parser always decides; ``review`` points at the decisions most worth a second
look and offers each alternative as a ready-made recipe rule. A person, a UI or a
language model then only has to pick options, and the choice stays a recipe.

Every item is a decision point in one shape whatever it is about (see
docs/agent_contract.md): a stable ``id``, machine-readable ``reasons``, the page
and what to ``look`` at to decide (the slide's text, its rendering, or a picture),
an ``impact`` for budgeting, and options with stable ids. ``recipe_from_answers``
turns ``{item id: option id}`` (or free text where ``free_text`` allows it) into a
recipe, so an agent never has to copy rules by hand.
"""

from __future__ import annotations

import re
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass
from typing import Any, Literal

from pydantic import BaseModel, ConfigDict, Field

from .model import (
    ContentBlock,
    HeadingBlock,
    ImageBlock,
    ListBlock,
    PresentationDocument,
    SetAsideBlock,
    SlideDocument,
    TableBlock,
    TableCell,
    TextBlock,
)
from .reading_order import CONTAINER_ACROSS, FRAGILE_GAP, NO_CUT, OVERLAPPING, TWO_WAY_CUT
from .recipe import Recipe, Rule, template_key

# Bumped when a field changes meaning or goes away; new fields keep the version.
REVIEW_SCHEMA_VERSION = 1
KEEP = "keep"
_STORED = "as-stored-in-the-file"

Topic = Literal[
    "reading-order", "heading", "subheading", "table-caption", "table-header-rows",
    "image-description", "table-images", "template-text", "duplicate-heading",
]  # fmt: skip
# What a judge needs to decide: the slide's text (Markdown) is enough, the slide
# as rendered, or the picture itself.
Look = Literal["text", "slide", "image"]
# "high": a wrong answer corrupts content for retrieval (mixed-up order, table
# cells under the wrong header, a picture nobody can find); "low": formatting.
Impact = Literal["high", "low"]

_ORDER_REASONS = {
    TWO_WAY_CUT: "two-way-cut",
    NO_CUT: "no-cut",
    OVERLAPPING: "overlapping-boxes",
    FRAGILE_GAP: "fragile-gap",
    CONTAINER_ACROSS: "container-across-content",
}
_BOLD_LINE = re.compile(r"^\*\*(?P<text>[^*\n]+)\*\*$")
_DEFAULT_PICTURE_NAME = re.compile(
    r"^(?:picture|image|graphic|grafik|imagen|그림|이미지|図|图片)\s*\d*$", re.IGNORECASE
)


class Option(BaseModel):
    """One answer to a review question; ``rule`` is None for "keep as converted"."""

    model_config = ConfigDict(frozen=True)

    id: str
    label: str
    rule: Rule | None = None


class ReviewItem(BaseModel):
    """A converter decision worth checking, with its alternatives."""

    model_config = ConfigDict(frozen=True)

    id: str = Field(description="Stable within a conversion: '<topic>@<target>'.")
    topic: Topic
    target: str = Field(description="Recipe selector the options' rules apply to.")
    page: int = Field(description="Slide to look at.")
    question: str
    reasons: tuple[str, ...] = Field(description="Machine-readable codes for why it is asked.")
    look: Look
    impact: Impact
    options: tuple[Option, ...]
    suggested: str = Field(description="Id of the option to take when nothing settles it.")
    free_text: Literal["description"] | None = Field(
        default=None,
        description="Rule field a free-text answer fills, for questions not limited to options.",
    )
    asset_id: str | None = Field(default=None, description="The picture, when look is 'image'.")
    evidence: dict[str, Any] = Field(default_factory=dict)

    def option(self, option_id: str) -> Option | None:
        return next((option for option in self.options if option.id == option_id), None)


def _item(topic: Topic, target: str, page: int, **fields: Any) -> ReviewItem:
    return ReviewItem(id=f"{topic}@{target}", topic=topic, target=target, page=page, **fields)


def _slug(label: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", label.casefold()).strip("-")


def _text(cell: TableCell, rows: tuple[tuple[TableCell, ...], ...]) -> str:
    if cell.merged_from is not None:
        row, column = cell.merged_from
        cell = rows[row][column]
    return cell.text.replace("*", "").replace("\\", "").strip()


def _is_number(text: str) -> bool:
    """Values such as "1,200", "36 / -", "+4.2%" or "2024": digits and symbols only."""

    compact = "".join(text.split())
    return any(char.isdigit() for char in compact) and all(
        char.isdigit() or char in ".,%+-−/():$€£¥₩~" for char in compact
    )


def _label_like(cells: list[str]) -> bool:
    filled = [text for text in cells if text]
    return bool(filled) and all(not _is_number(text) and len(text) <= 40 for text in filled)


def _table_items(block: TableBlock, page: int) -> list[ReviewItem]:
    rows = block.rows
    if not rows or block.id is None:
        return []
    items: list[ReviewItem] = []
    start = block.caption_rows
    if block.caption_rows:
        title = rows[0][0].text
        items.append(
            _item(
                "table-caption",
                block.id,
                page,
                question=f"Is the merged first row {title!r} a title above the table?",
                reasons=("merged-first-row",),
                look="text",
                impact="low",
                options=(
                    Option(id=KEEP, label="Yes, a title above the table"),
                    Option(
                        id="header",
                        label="No, it is the header",
                        rule=Rule(
                            target=block.id, caption_rows=0, reason="first row is the header"
                        ),
                    ),
                ),
                suggested=KEEP,
                evidence={"title": title},
            )
        )
    header = rows[start] if start < len(rows) else ()
    second = rows[start + 1] if start + 1 < len(rows) else ()
    header_texts = [_text(cell, rows) for cell in header]
    second_texts = [_text(cell, rows) for cell in second]
    spans_columns = any(cell.col_span > 1 for cell in header if cell.merged_from is None)
    spans_rows = max((cell.row_span for cell in header if cell.merged_from is None), default=1)
    body = rows[start + 2 :]
    body_has_numbers = any(_is_number(_text(cell, rows)) for row in body for cell in row)
    data_rows = len(rows) - start
    if data_rows < 2:
        return items
    # The converter always takes one header row; it never infers more. Every table
    # is asked, and the evidence only picks the suggestion.
    reasons: tuple[str, ...]
    if spans_columns and second and _label_like(second_texts) and body_has_numbers:
        reasons, suggested, question = (
            ("grouped-header",),
            "two-rows",
            "The header has merged groups; is the next row part of the header?",
        )
    elif spans_rows > 1:
        reasons, suggested, question = (
            ("header-cell-spans-rows",),
            "two-rows" if spans_rows == 2 else "three-rows",
            "A header cell is merged down over the next row; how many rows form the header?",
        )
    elif (
        len(header_texts) > 1
        and all(_is_number(text) for text in header_texts if text)
        and any(header_texts)
    ):
        reasons, suggested, question = (
            ("numeric-first-row",),
            "no-header",
            "The first row is all numbers; does the table have a header?",
        )
    else:
        reasons, suggested, question = (
            ("default-one-row",),
            KEEP,
            "The converter took one header row without evidence; how many rows form the header?",
        )
    choices = [(KEEP, "One header row", None), ("no-header", "No header row", 0)]
    choices += [
        (name, label, count)
        for name, label, count in (
            ("two-rows", "Two header rows", 2),
            ("three-rows", "Three header rows", 3),
        )
        if count < data_rows
    ]
    if suggested not in {name for name, _, _ in choices}:
        suggested = KEEP
    items.append(
        _item(
            "table-header-rows",
            block.id,
            page,
            question=question,
            reasons=reasons,
            look="text",
            impact="high" if suggested != KEEP else "low",
            options=tuple(
                Option(
                    id=name,
                    label=label,
                    rule=None
                    if count is None
                    else Rule(target=block.id, header_rows=count, reason=f"{label.lower()}"),
                )
                for name, label, count in choices
            ),
            suggested=suggested,
            evidence={
                "header": header_texts,
                "next_row": second_texts,
                # A header cell merged down into the next row makes that row header too.
                "header_spans_rows": spans_rows > 1,
            },
        )
    )
    return items


def _first_words(block: ContentBlock) -> str:
    text = getattr(block, "text", None) or " ".join(
        getattr(item, "text", "") for item in getattr(block, "items", ())
    )
    text = " ".join((text or block.kind).replace("*", "").replace("\\", "").split())
    return text if len(text) <= 40 else text[:37] + "..."


def _reading_order_item(slide: SlideDocument) -> ReviewItem | None:
    review_ = slide.reading_order
    if review_ is None:
        return None
    by_id = {block.id: block for block in slide.blocks if block.id}
    target = f"slide[{slide.page}]"
    orders = {KEEP: [block.id for block in slide.blocks if block.id]}
    options = [Option(id=KEEP, label="Keep the converter's order")]
    for alternative in review_.alternatives:
        option_id = _slug(alternative.label)
        if option_id in orders:
            continue
        orders[option_id] = list(alternative.block_ids)
        options.append(
            Option(
                id=option_id,
                label=f"Read it {alternative.label}",
                rule=Rule(
                    target=target,
                    order=alternative.block_ids,
                    reason=f"reading order: {alternative.label}",
                ),
            )
        )
    # The order shapes are stored in is a weak candidate (it is the order they were
    # drawn, often unrelated to reading), and orders that only move pictures do not
    # change the text. A slide with nothing stronger is still asked, at low impact.
    pictures = {block.id for block in slide.blocks if isinstance(block, ImageBlock)}
    words = [block_id for block_id in orders[KEEP] if block_id not in pictures]
    strong = any(
        [block_id for block_id in ids if block_id not in pictures] != words
        for option_id, ids in orders.items()
        if option_id not in {KEEP, _STORED}
    )
    return _item(
        "reading-order",
        target,
        slide.page,
        question="The layout can be read in more than one order "
        f"({', '.join(review_.reasons)}). Which order is right?",
        reasons=tuple(_ORDER_REASONS.get(reason, _slug(reason)) for reason in review_.reasons),
        look="slide",
        impact="high" if strong else "low",
        options=tuple(options),
        suggested=KEEP,
        evidence={
            # Option id -> the first words of each block, in that order.
            "orders": {
                option_id: [_first_words(by_id[block_id]) for block_id in ids if block_id in by_id]
                for option_id, ids in orders.items()
            },
        },
    )


def _heading_item(block: HeadingBlock, page: int) -> ReviewItem:
    assert block.id is not None
    return _item(
        "heading",
        block.id,
        page,
        question=f"{block.text!r} is a heading only because of its font size. Is it a heading?",
        reasons=("font-size-only",),
        look="text",
        impact="low",
        options=(
            Option(id=KEEP, label="Yes, a heading"),
            Option(
                id="text",
                label="No, plain text",
                rule=Rule(target=block.id, as_text=True, reason="large text, not a heading"),
            ),
        ),
        suggested=KEEP,
        evidence={"level": block.level},
    )


def _needs_description(block: ContentBlock) -> bool:
    if not isinstance(block, ImageBlock) or block.description or block.id is None:
        return False
    alt = block.alt_text.strip()
    return not alt or bool(_DEFAULT_PICTURE_NAME.match(alt))


# A picture this small, or one repeated on this many slides, is most likely
# decoration (a bullet, a corner ornament, a logo), so dropping it is suggested.
_TINY_IMAGE_BYTES = 2048
_REPEATED_ON_SLIDES = 3


def _image_item(occurrences: list[tuple[int, ImageBlock]], size: int | None) -> ReviewItem:
    """One question per picture, however often the deck shows it.

    A picture shown once is targeted by its block id; one shown several times by
    ``asset[ID]``, so the answer applies to every occurrence.
    """

    page, first = occurrences[0]
    assert first.id is not None
    alt = first.alt_text.strip()
    target = first.id if len(occurrences) == 1 else f"asset[{first.asset_id}]"
    pages = sorted({page for page, _ in occurrences})
    reasons = ["default-picture-name" if alt else "no-alt-text"]
    if len(pages) >= _REPEATED_ON_SLIDES:
        reasons.append("repeated-on-slides")
    if size is not None and size < _TINY_IMAGE_BYTES:
        reasons.append("tiny-image")
    decorative = len(reasons) > 1
    shown = (
        ""
        if len(occurrences) == 1
        else f" It appears {len(occurrences)} times on {len(pages)} slide(s)."
    )
    return _item(
        "image-description",
        target,
        page,
        question=f"This image has no description. What does it show?{shown}",
        reasons=tuple(reasons),
        look="image",
        impact="low" if decorative else "high",
        options=(
            Option(id=KEEP, label="Leave it undescribed"),
            Option(
                id="decorative",
                label="Decorative; drop it",
                rule=Rule(target=target, exclude=True, reason="decorative image"),
            ),
        ),
        suggested="decorative" if decorative else KEEP,
        free_text="description",
        asset_id=first.asset_id,
        evidence={
            "alt_text": alt,
            "blocks": [block.id for _, block in occurrences],
            "pages": pages,
            **({"size": size} if size is not None else {}),
        },
    )


def image_targets(items: Sequence[ReviewItem]) -> dict[str, str]:
    """Each image block an image-description item covers, mapped to the item's target."""

    return {
        block_id: item.target
        for item in items
        if item.topic == "image-description"
        for block_id in item.evidence.get("blocks", [item.target])
    }


def _subheading_item(blocks: tuple[ContentBlock, ...], index: int, page: int) -> ReviewItem | None:
    block = blocks[index]
    assert isinstance(block, TextBlock) and block.id is not None
    match = _BOLD_LINE.match(block.text.strip())
    following = blocks[index + 1] if index + 1 < len(blocks) else None
    introduces = isinstance(following, (ListBlock, TableBlock)) or (
        isinstance(following, TextBlock)
        and following.shape_id is not None
        and following.shape_id == block.shape_id
    )
    if not (match and len(match.group("text")) <= 60 and introduces):
        return None
    assert following is not None
    level = min(
        6,
        max((b.level for b in blocks[:index] if isinstance(b, HeadingBlock)), default=1) + 1,
    )
    return _item(
        "subheading",
        block.id,
        page,
        question=f"Is the bold line {match.group('text')!r} a subheading?",
        reasons=("bold-line-introduces-block",),
        look="text",
        impact="low",
        options=(
            Option(id=KEEP, label="Keep as bold text"),
            Option(
                id="heading",
                label=f"Make it a level-{level} heading",
                rule=Rule(
                    target=block.id,
                    heading_level=level,
                    reason="bold line introducing the next block",
                ),
            ),
        ),
        suggested="heading",
        evidence={"followed_by": following.kind},
    )


def _numbered_heading_item(block: HeadingBlock, page: int, siblings: int) -> ReviewItem:
    assert block.id is not None
    return _item(
        "heading",
        block.id,
        page,
        question=f"{block.text!r} is a heading because it is numbered, like {siblings - 1} "
        "other line(s) on this slide. Are they headings or items of a list?",
        reasons=("parallel-numbered-lines",),
        look="slide",
        impact="low",
        options=(
            Option(id=KEEP, label="Yes, a heading"),
            Option(
                id="text",
                label="No, plain text",
                rule=Rule(target=block.id, as_text=True, reason="numbered line, not a heading"),
            ),
        ),
        suggested=KEEP,
        evidence={"level": block.level, "numbered_siblings": siblings},
    )


def _table_images_item(block: TableBlock, page: int, pictures: list[SetAsideBlock]) -> ReviewItem:
    assert block.id is not None
    return _item(
        "table-images",
        block.id,
        page,
        question=f"{len(pictures)} picture(s) lie on this table and were written into the "
        "cells under them. Do they belong in those cells?",
        reasons=("picture-over-table",),
        look="slide",
        impact="low",
        options=(
            Option(id=KEEP, label="Yes, in the cells"),
            Option(
                id="after-table",
                label="No, show them after the table",
                rule=Rule(
                    target=block.id, cell_images=False, reason="pictures are not cell content"
                ),
            ),
        ),
        suggested=KEEP,
        evidence={"pictures": [aside.block.id for aside in pictures]},
    )


# Text a layout or master draws on this many slides is boilerplate (a project name,
# an organisation banner), so dropping it is suggested.
_REPEATED_TEMPLATE_TEXT = 3


def _template_text_item(occurrences: list[tuple[int, ContentBlock]], key: str) -> ReviewItem:
    page, first = occurrences[0]
    pages = sorted({page for page, _ in occurrences})
    repeated = len(pages) >= _REPEATED_TEMPLATE_TEXT
    reasons = [f"{first.source_part}-text"]
    if repeated:
        reasons.append("repeated-on-slides")
    target = f"template[{key}]"
    return _item(
        "template-text",
        target,
        page,
        question=f"{_first_words(first)!r} comes from the slide {first.source_part} and is "
        f"shown on {len(pages)} slide(s). Is it content?",
        reasons=tuple(reasons),
        look="slide",
        impact="low",
        options=(
            Option(id=KEEP, label="Yes, keep it on every slide"),
            Option(
                id="drop",
                label="No, it is boilerplate; drop it",
                rule=Rule(target=target, exclude=True, reason="layout boilerplate"),
            ),
        ),
        suggested="drop" if repeated else KEEP,
        evidence={"blocks": [block.id for _, block in occurrences], "pages": pages},
    )


def _duplicate_heading_item(aside: SetAsideBlock, page: int) -> ReviewItem:
    block = aside.block
    assert block.id is not None
    return _item(
        "duplicate-heading",
        block.id,
        page,
        question=f"{_first_words(block)!r} repeats a heading on this slide and was left out. "
        "Is it a repeat?",
        reasons=("same-text-as-heading",),
        look="text",
        impact="low",
        options=(
            Option(id=KEEP, label="Yes, leave it out"),
            Option(
                id="restore",
                label="No, show it as text",
                rule=Rule(target=block.id, exclude=False, reason="not a repeated heading"),
            ),
        ),
        suggested=KEEP,
        evidence={"after": aside.after},
    )


def review(document: PresentationDocument) -> tuple[ReviewItem, ...]:
    """Questions about the conversion, in reading order."""

    sizes = {asset.id: asset.size for asset in document.assets}
    pictures: dict[str, list[tuple[int, ImageBlock]]] = {}
    for slide in document.slides:
        for block in slide.blocks:
            if _needs_description(block):
                assert isinstance(block, ImageBlock)
                pictures.setdefault(block.asset_id, []).append((slide.page, block))
    templates: dict[str, list[tuple[int, ContentBlock]]] = {}
    for slide in document.slides:
        for block in slide.blocks:
            if (key := template_key(block)) is not None:
                templates.setdefault(key, []).append((slide.page, block))
    items: list[ReviewItem] = []
    for slide in document.slides:
        if (order_item := _reading_order_item(slide)) is not None:
            items.append(order_item)
        blocks = slide.blocks
        numbered: dict[int, int] = {}
        for block in blocks:
            if isinstance(block, HeadingBlock) and block.source == "numbering":
                numbered[block.level] = numbered.get(block.level, 0) + 1
        in_cells: dict[str, list[SetAsideBlock]] = {}
        for aside in slide.set_aside:
            if aside.reason == "table-cell-image" and aside.into is not None:
                in_cells.setdefault(aside.into, []).append(aside)
        for index, block in enumerate(blocks):
            if block.id is None:
                continue
            item: ReviewItem | None = None
            key = template_key(block)
            if key is not None:
                if templates[key][0][1] is block:
                    item = _template_text_item(templates[key], key)
            elif isinstance(block, HeadingBlock) and block.source == "font":
                item = _heading_item(block, slide.page)
            elif (
                isinstance(block, HeadingBlock)
                and block.source == "numbering"
                and numbered.get(block.level, 0) >= 2
            ):
                item = _numbered_heading_item(block, slide.page, numbered[block.level])
            elif isinstance(block, TableBlock):
                items.extend(_table_items(block, slide.page))
                if block.id in in_cells:
                    items.append(_table_images_item(block, slide.page, in_cells[block.id]))
            elif isinstance(block, ImageBlock):
                occurrences = pictures.get(block.asset_id, [])
                if occurrences and occurrences[0][1] is block:
                    item = _image_item(occurrences, sizes.get(block.asset_id))
            elif isinstance(block, TextBlock):
                item = _subheading_item(blocks, index, slide.page)
            if item is not None:
                items.append(item)
        for aside in slide.set_aside:
            if aside.reason == "duplicate-heading":
                items.append(_duplicate_heading_item(aside, slide.page))
    return tuple(items)


def review_data(items: Sequence[ReviewItem]) -> list[dict[str, Any]]:
    """Review items as JSON-ready data; each option carries its recipe rule."""

    data: list[dict[str, Any]] = []
    for item in items:
        entry = item.model_dump(mode="json", exclude={"options"})
        entry["options"] = [
            {
                "id": option.id,
                "label": option.label,
                "rule": option.rule.model_dump(mode="json", exclude_none=True)
                if option.rule
                else None,
            }
            for option in item.options
        ]
        data.append(entry)
    return data


def review_report(
    items: Sequence[ReviewItem], shown: Sequence[ReviewItem] | None = None
) -> dict[str, Any]:
    """The form the CLI and MCP server return: schema version, counts, items.

    The counts (by topic, look and impact) cover all ``items``, so a caller can plan
    what to render or fetch; ``shown`` limits the items listed, as a filter would.
    """

    def count(values: list[str]) -> dict[str, int]:
        return {value: values.count(value) for value in dict.fromkeys(values)}

    return {
        "schema_version": REVIEW_SCHEMA_VERSION,
        "counts": {
            "total": len(items),
            "topic": count([item.topic for item in items]),
            "look": count([item.look for item in items]),
            "impact": count([item.impact for item in items]),
        },
        "items": review_data(items if shown is None else shown),
    }


def review_json_schema() -> dict[str, Any]:
    """The JSON Schema of one review item."""

    return ReviewItem.model_json_schema()


def recipe_from_answers(
    items: Sequence[ReviewItem],
    answers: Mapping[str, str],
    *,
    unanswered: Literal["keep", "suggested"] = "keep",
) -> Recipe:
    """The recipe for ``answers``, a map of item id to option id.

    Where an item allows ``free_text``, an answer that is no option id fills that
    rule field instead (an image's description). Items left out keep the
    converter's decision, or take their suggested option with
    ``unanswered="suggested"``. Unknown item ids and option ids raise
    ``ValueError`` listing every problem, so a caller can correct all at once.
    """

    by_id = {item.id: item for item in items}
    problems = [f"no review item {item_id!r}" for item_id in answers if item_id not in by_id]
    rules: list[Rule] = []
    for item in items:
        answer = answers.get(item.id)
        if answer is None:
            if unanswered == "keep":
                continue
            answer = item.suggested
        option = item.option(answer)
        if option is not None:
            if option.rule is not None:
                rules.append(option.rule)
        elif item.free_text is not None and answer.strip():
            rules.append(
                Rule(
                    target=item.target,
                    reason="answered in review",
                    **{item.free_text: answer.strip()},
                )
            )
        else:
            choices = ", ".join(option.id for option in item.options)
            problems.append(f"{item.id}: {answer!r} is not one of {choices}")
    if problems:
        raise ValueError("; ".join(problems))
    return Recipe(rules=tuple(rules))


DecideMode = Literal["keep", "suggested"]


@dataclass(frozen=True)
class DecisionContext:
    """What a decider may look at besides the item: the deck and its converted document."""

    source_name: str
    document: PresentationDocument


# Returns an option id (or free text where the item allows it), or None to keep the
# converter's decision.
Decider = Callable[[ReviewItem, DecisionContext], "str | None"]


@dataclass(frozen=True)
class Decisions:
    """How the review items of one deck were settled, and the recipe that does it."""

    recipe: Recipe
    items: int
    answered: int = 0
    decided: int = 0
    kept: int = 0

    def to_data(self) -> dict[str, int]:
        return {
            "items": self.items,
            "answered": self.answered,
            "decided": self.decided,
            "kept": self.kept,
        }


def check_decide(decide: object) -> None:
    """Refuse a ``decide`` value that is neither a mode nor a function."""

    if decide not in ("keep", "suggested") and not callable(decide):
        raise ValueError("decide must be 'keep', 'suggested' or a function")


def decide(
    items: Sequence[ReviewItem],
    *,
    context: DecisionContext,
    answers: Mapping[str, str] | None = None,
    unanswered: DecideMode | Decider = "keep",
) -> Decisions:
    """Settle review items: ``answers`` first, then ``unanswered`` for the rest.

    ``unanswered`` is ``"keep"`` (the converter's decision stands), ``"suggested"``
    (each item's suggested option, which may drop pictures suggested as decorative)
    or a function asked once per remaining item. Answers are checked like
    ``recipe_from_answers``: an unknown item or option id raises ``ValueError``.
    """

    check_decide(unanswered)
    given = dict(answers or {})
    chosen = dict(given)
    decided = 0
    for item in items:
        if item.id in given or unanswered == "keep":
            continue
        if unanswered == "suggested":
            answer: str | None = item.suggested
        else:
            answer = unanswered(item, context)  # type: ignore[operator]
        if answer is not None:
            chosen[item.id] = answer
            decided += 1
    recipe = recipe_from_answers(items, chosen)
    answered = sum(1 for item in items if item.id in given)
    return Decisions(
        recipe=recipe,
        items=len(items),
        answered=answered,
        decided=decided,
        kept=len(items) - answered - decided,
    )
