"""Solid-body measurement helpers (shared by the domain modules)."""

import math

from . import binding
from .constants import SW_BODY_INTERSECT, SW_BODY_SOLID
from .errors import SolidWorksError
from .units import m_to_mm
from . import binding
from .constants import SW_BODY_SOLID
from .errors import SolidWorksError


def _part_bodies(s) -> list:
    """The current part's solid bodies (IBody2), in SolidWorks' order."""
    bodies = binding.wrap(s._model, s._mod.IPartDoc).GetBodies2(SW_BODY_SOLID, False) or ()
    return [binding.wrap(body, s._mod.IBody2) for body in bodies]


def _body_box(s, body) -> dict:
    """A body's tight box in part coordinates (mm), from its extreme points."""
    low = [m_to_mm(s._extreme_point(body, [-1.0 if i == axis else 0.0 for i in range(3)])[axis])
           for axis in range(3)]
    high = [m_to_mm(s._extreme_point(body, [1.0 if i == axis else 0.0 for i in range(3)])[axis])
            for axis in range(3)]
    return s._joined_box([{"min_mm": [round(v, 4) for v in low], "max_mm": [round(v, 4) for v in high]}])


def _body_volume(body) -> float:
    """A body's volume in mm3."""
    return float(body.GetMassProperties(1.0)[3] * 1e9)


def _joined_box(boxes) -> dict | None:
    """The box around `boxes` (min_mm / max_mm); None entries hold nothing."""
    boxes = [box for box in boxes if box]
    if not boxes:
        return None
    low = [min(box["min_mm"][axis] for box in boxes) for axis in range(3)]
    high = [max(box["max_mm"][axis] for box in boxes) for axis in range(3)]
    return {"min_mm": low, "max_mm": high, "size_mm": [round(h - l, 4) for l, h in zip(low, high)]}


def _extreme_point(body, direction) -> tuple:
    """The body's point furthest along `direction` (its own coordinates, m)."""
    result = body.GetExtremePoint(*direction)
    if not isinstance(result, tuple) or len(result) < 3 or (len(result) == 4 and not result[0]):
        raise SolidWorksError(f"SolidWorks found no extreme point of a body (got {result!r}).")
    return result[-3:]


def _body_overlap(s, main, tool):
    """What main and tool share: volume and box, or None if it cannot be measured."""
    try:
        return s._overlap_of_copies(main.Copy(), tool.Copy())
    except Exception:  # noqa: BLE001 - a report must never fail the combine
        return None


def _overlap_of_copies(s, main_copy, tool_copy):
    """What two temporary bodies share (Operations2 needs temporary bodies).

    Returns {'volume_mm3': 0.0} when they do not intersect, None when the
    measurement fails.
    """
    try:
        raw = main_copy.Operations2(SW_BODY_INTERSECT, tool_copy)
        pieces = raw[0] if isinstance(raw, tuple) and len(raw) == 2 else raw
        if not pieces:
            return {"volume_mm3": 0.0, "bounding_box_mm": None}
        if not isinstance(pieces, (list, tuple)):
            pieces = [pieces]
        bodies = [binding.wrap(piece, s._mod.IBody2) for piece in pieces]
        volume = sum(s._body_volume(body) for body in bodies)
        if volume <= 0:
            return {"volume_mm3": 0.0, "bounding_box_mm": None}
        return {"volume_mm3": round(volume, 4),
                "bounding_box_mm": s._joined_box([s._body_box(body) for body in bodies])}
    except Exception:  # noqa: BLE001
        return None


def _component_box(s, comp) -> dict | None:
    """The component's tight bounding box in ASSEMBLY coordinates (mm), or
    None when it holds no solid material (suppressed, or surfaces only).

    IComponent2.GetBox boxes the component's own box, turned with it: too
    big for a rotated round or slanted part (an arm was reported reaching
    y = 0 while it ended at -4.7). So each solid body's extreme points along
    the assembly axes are found in its part's frame and mapped through that
    part's transform; a sub-assembly joins the boxes of its parts.
    """
    return s._joined_box([s._part_box(part) for part in s._solid_parts(comp)])


def _part_box(s, part) -> dict | None:
    bodies = s._solid_bodies(part)
    if not bodies:
        return None
    rotation, shift, scale = s._frame(part)
    low, high = [math.inf] * 3, [-math.inf] * 3
    for body in bodies:
        for axis in range(3):
            for sign in (1.0, -1.0):
                # the assembly axis seen from the part: row `axis` of R (R transposed)
                point = s._extreme_point(body, [sign * c for c in rotation[axis]])
                coordinate = scale * sum(r * p for r, p in zip(rotation[axis], point)) + shift[axis]
                low[axis], high[axis] = min(low[axis], coordinate), max(high[axis], coordinate)
    return s._joined_box([{"min_mm": [round(m_to_mm(v), 4) for v in low],
                              "max_mm": [round(m_to_mm(v), 4) for v in high]}])


def _solid_bodies(s, part) -> list:
    """The part component's solid bodies (part coordinates)."""
    bodies = part.GetBodies2(SW_BODY_SOLID) or ()
    if not isinstance(bodies, (list, tuple)):
        bodies = [bodies]
    return [binding.wrap(body, s._mod.IBody2) for body in bodies]

# --- session operations -----------------------------------------------------

def _solid_body(s, visible_only: bool = True):
    """The first solid body of the current part (early-bound IBody2)."""
    part = s._require_part()
    bodies = part.GetBodies2(SW_BODY_SOLID, visible_only)
    if not bodies:
        raise SolidWorksError("No solid body; build geometry first (e.g. add_box).")
    if not isinstance(bodies, (list, tuple)):
        bodies = [bodies]
    return binding.wrap(bodies[0], s._mod.IBody2)
