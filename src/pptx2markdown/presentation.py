"""Runtime owner for a canonical document and its managed asset payloads."""

from __future__ import annotations

from collections.abc import Mapping
from pathlib import Path
from typing import TYPE_CHECKING, Any, Literal

from .assets import AssetStore
from .errors import AssetUnavailableError
from .model import PresentationDocument
from .recipe import Recipe, merge_recipes
from .render import AssetResolver, render_presentation_json, render_presentation_markdown

if TYPE_CHECKING:
    from .audit import AuditReport
    from .review import DecideMode, Decider, Decisions, ReviewItem


class ParsedPresentation:
    """A parsed document whose asset payloads remain valid until close()."""

    def __init__(
        self,
        *,
        document: PresentationDocument,
        assets: AssetStore,
        source_path: Path | None,
    ) -> None:
        descriptor_ids = tuple(asset.id for asset in assets.descriptors())
        document_ids = tuple(asset.id for asset in document.assets)
        if descriptor_ids != document_ids:
            assets.close()
            raise ValueError("document asset descriptors do not match the owned asset store")
        self.document = document
        self.assets = assets
        self.source_path = source_path
        # Everything applied since parsing, as one recipe that redoes it on a fresh parse.
        self.recipe: Recipe | None = None
        self.decisions: Decisions | None = None
        self._closed = False

    @property
    def closed(self) -> bool:
        return self._closed

    @property
    def slides(self):
        """Convenience view of document.slides."""

        return self.document.slides

    def _ensure_open(self) -> None:
        if self._closed:
            raise AssetUnavailableError("parsed presentation is closed")

    def render_markdown(
        self,
        *,
        asset_url: AssetResolver | None = None,
        assets: Literal["error", "omit"] = "error",
        block_ids: bool = False,
    ) -> str:
        """Render Markdown with explicit asset URL behavior."""

        self._ensure_open()
        return render_presentation_markdown(
            self.document,
            asset_resolver=asset_url,
            asset_mode=assets,
            block_ids=block_ids,
        )

    def audit(self) -> "AuditReport":
        """Text typed on the source slides that the document does not contain.

        Needs the source file; for a presentation parsed from bytes, call
        ``pptx2markdown.audit(data, document)``. Content a recipe removed is reported too.
        """

        from .audit import audit

        if self.source_path is None:
            raise ValueError("the presentation was not parsed from a file; pass its bytes")
        return audit(self.source_path, self.document)

    def review(self) -> "tuple[ReviewItem, ...]":
        """The decisions most worth a second look; see ``pptx2markdown.review``."""

        from .review import review

        return review(self.document)

    def apply(self, recipe: "Recipe | Mapping[str, Any] | str") -> "ParsedPresentation":
        """Apply a recipe (model, mapping or JSON text) to the document in place."""

        from .recipe import apply_recipe

        if isinstance(recipe, str):
            recipe = Recipe.model_validate_json(recipe)
        elif not isinstance(recipe, Recipe):
            recipe = Recipe.model_validate(recipe)
        self._ensure_open()
        self.document = apply_recipe(self.document, recipe)
        self.recipe = recipe if self.recipe is None else merge_recipes(self.recipe, recipe)
        return self

    def decide(
        self,
        *,
        answers: "Mapping[str, str] | None" = None,
        unanswered: "DecideMode | Decider" = "keep",
    ) -> "Decisions":
        """Settle the review items and apply the resulting recipe.

        ``answers`` maps item ids to option ids (or free text); ``unanswered`` settles
        the rest: ``"keep"`` the converter's decision, ``"suggested"`` each item's
        suggested option, or a function called as ``decider(item, context)``. See
        ``pptx2markdown.review.decide``.
        """

        from .review import DecisionContext, decide, review

        self._ensure_open()
        decisions = decide(
            review(self.document),
            context=DecisionContext(source_name=self.document.source.name, document=self.document),
            answers=answers,
            unanswered=unanswered,
        )
        if decisions.recipe.rules:
            self.apply(decisions.recipe)
        self.decisions = decisions
        return decisions

    def render_json(self) -> str:
        """Render canonical JSON; asset bytes are intentionally excluded."""

        return render_presentation_json(self.document)

    def export_asset(self, asset_id: str, directory: str | Path) -> Path:
        """Materialize one asset into an explicit durable directory."""

        self._ensure_open()
        descriptor = self.assets.descriptor(asset_id)
        destination = Path(directory).expanduser().resolve() / descriptor.original_name
        if destination.exists():
            raise FileExistsError(destination)
        self.assets.materialize(asset_id, destination)
        return destination

    def save(
        self,
        bundle_dir: str | Path,
        *,
        output_format: Literal["markdown", "json", "chunks"] = "markdown",
        assets: Literal["copy", "omit"] = "copy",
        overwrite: Literal["error", "replace"] = "error",
        max_chunk_chars: int | None = None,
    ):
        """Write a portable bundle using the atomic writer."""

        self._ensure_open()
        from .writer import SaveOptions, save_bundle

        return save_bundle(
            self,
            bundle_dir,
            options=SaveOptions(
                output_format=output_format,
                assets=assets,
                overwrite=overwrite,
                max_chunk_chars=max_chunk_chars,
            ),
        )

    def close(self) -> None:
        if self._closed:
            return
        self.assets.close()
        self._closed = True

    def __enter__(self) -> "ParsedPresentation":
        self._ensure_open()
        return self

    def __exit__(self, *_: object) -> None:
        self.close()

    def __del__(self) -> None:
        try:
            self.close()
        except Exception:
            pass
