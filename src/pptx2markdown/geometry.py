"""Shape bounding boxes in slide EMU, through any enclosing group transforms."""

from __future__ import annotations

import math
import xml.etree.ElementTree as ET
from dataclasses import dataclass

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}


@dataclass(frozen=True)
class Transform:
    """An affine map from a group's child coordinates to slide coordinates:
    (x, y) -> (a·x + c·y + tx, b·x + d·y + ty)."""

    a: float = 1.0
    b: float = 0.0
    c: float = 0.0
    d: float = 1.0
    tx: float = 0.0
    ty: float = 0.0

    def point(self, x: float, y: float) -> tuple[float, float]:
        return self.a * x + self.c * y + self.tx, self.b * x + self.d * y + self.ty

    def apply(self, bbox: tuple[int, int, int, int]) -> tuple[int, int, int, int]:
        """The axis-aligned box around ``bbox`` once mapped (rotation included)."""

        x1, y1, x2, y2 = bbox
        corners = [self.point(x, y) for x in (x1, x2) for y in (y1, y2)]
        xs, ys = [x for x, _ in corners], [y for _, y in corners]
        return (
            int(round(min(xs))), int(round(min(ys))),
            int(round(max(xs))), int(round(max(ys))),
        )  # fmt: skip

    def compose(self, inner: "Transform") -> "Transform":
        """Apply ``inner`` first, then this transform."""

        return Transform(
            a=self.a * inner.a + self.c * inner.b,
            b=self.b * inner.a + self.d * inner.b,
            c=self.a * inner.c + self.c * inner.d,
            d=self.b * inner.c + self.d * inner.d,
            tx=self.a * inner.tx + self.c * inner.ty + self.tx,
            ty=self.b * inner.tx + self.d * inner.ty + self.ty,
        )


def _rotation(xfrm: ET.Element, bbox: tuple[int, int, int, int]) -> Transform:
    """Rotation by the xfrm's ``rot`` (1/60000 degree, clockwise) about the box centre."""

    degrees = integer(xfrm.attrib.get("rot")) / 60_000 % 360
    if not degrees:
        return Transform()
    angle = math.radians(degrees)
    cos, sin = math.cos(angle), math.sin(angle)
    if abs(cos) < 1e-9:
        cos = 0.0
    if abs(sin) < 1e-9:
        sin = 0.0
    cx, cy = (bbox[0] + bbox[2]) / 2, (bbox[1] + bbox[3]) / 2
    # Clockwise on screen, where y grows downwards.
    return Transform(
        a=cos, b=sin, c=-sin, d=cos,
        tx=cx - cos * cx + sin * cy, ty=cy - sin * cx - cos * cy,
    )  # fmt: skip


def integer(value: str | None, default: int = 0) -> int:
    try:
        return int(value or default)
    except (TypeError, ValueError):
        return default


def xfrm_bbox(element: ET.Element) -> tuple[int, int, int, int] | None:
    xfrm = element.find("./p:spPr/a:xfrm", NS)
    if xfrm is None:
        xfrm = element.find("./p:xfrm", NS)
    if xfrm is None:
        xfrm = element.find("./p:grpSpPr/a:xfrm", NS)
    if xfrm is None:
        return None
    offset = xfrm.find("./a:off", NS)
    extent = xfrm.find("./a:ext", NS)
    if offset is None or extent is None:
        return None
    x = integer(offset.attrib.get("x"))
    y = integer(offset.attrib.get("y"))
    width = integer(extent.attrib.get("cx"))
    height = integer(extent.attrib.get("cy"))
    if width <= 0 or height <= 0:
        return None
    box = (x, y, x + width, y + height)
    # A rotated shape covers its rotated outline: a quarter turn swaps width and height.
    return _rotation(xfrm, box).apply(box)


def group_transform(element: ET.Element) -> Transform:
    xfrm = element.find("./p:grpSpPr/a:xfrm", NS)
    if xfrm is None:
        return Transform()
    offset = xfrm.find("./a:off", NS)
    extent = xfrm.find("./a:ext", NS)
    child_offset = xfrm.find("./a:chOff", NS)
    child_extent = xfrm.find("./a:chExt", NS)
    if None in {offset, extent, child_offset, child_extent}:
        return Transform()
    assert offset is not None
    assert extent is not None
    assert child_offset is not None
    assert child_extent is not None
    child_width = integer(child_extent.attrib.get("cx"))
    child_height = integer(child_extent.attrib.get("cy"))
    if child_width <= 0 or child_height <= 0:
        return Transform()
    sx = integer(extent.attrib.get("cx")) / child_width
    sy = integer(extent.attrib.get("cy")) / child_height
    child_x = integer(child_offset.attrib.get("x"))
    child_y = integer(child_offset.attrib.get("y"))
    x, y = integer(offset.attrib.get("x")), integer(offset.attrib.get("y"))
    scale = Transform(a=sx, d=sy, tx=x - child_x * sx, ty=y - child_y * sy)
    frame = (
        x, y, x + integer(extent.attrib.get("cx")), y + integer(extent.attrib.get("cy")),
    )  # fmt: skip
    # Children are laid out in the group's frame, which is then turned about its centre.
    return _rotation(xfrm, frame).compose(scale)
