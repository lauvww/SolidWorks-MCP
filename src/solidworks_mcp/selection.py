"""Face, edge and point selection helpers (shared by the domain modules)."""

import math
import re

from . import binding
from .errors import SolidWorksError
from .units import m_to_mm, mm_to_m


def _planar_faces_facing(s, faces, target) -> list:
    """(IFace2, position_mm along `target`) of every PLANAR face facing `target`.

    Non-planar faces (a cylinder left by a hole, a fillet surface) are skipped
    so every result is a valid sketch base.
    """
    tx, ty, tz = target
    found = []
    for face_dispatch in faces:
        face = binding.wrap(face_dispatch, s._mod.IFace2)
        surface = binding.wrap(face.GetSurface(), s._mod.ISurface)
        if surface is None or not surface.IsPlane():
            continue  # only sketch on flat faces
        nx, ny, nz = face.Normal
        if nx * tx + ny * ty + nz * tz < 0.999:  # ~2.6 degrees
            continue
        box = face.GetBox()  # planar face -> its box centre lies in the plane
        found.append((face, m_to_mm(sum((box[i] + box[i + 3]) / 2.0 * target[i] for i in range(3)))))
    return found


def _pick_planar_face(s, faces, target, side: str):
    """Extreme PLANAR face along `target`: 'outer' = max, 'inner' = min position.

    Returns (IFace2, position_mm along `target`) or (None, None) if no planar
    face faces that way.
    """
    if side not in s._FACE_SIDES:
        raise SolidWorksError(f"Unknown face side '{side}'. Use 'outer' or 'inner'.")
    facing = s._planar_faces_facing(faces, target)
    if not facing:
        return None, None
    return (max if side == "outer" else min)(facing, key=lambda fp: fp[1])


def _body_faces(s, body) -> list:
    faces = body.GetFaces()
    if not faces:
        return []
    return list(faces) if isinstance(faces, (list, tuple)) else [faces]


def _planar_face_by_normal(s, body, target, side: str = "outer"):
    """The body's outermost (default) or innermost planar face facing `target`."""
    faces = s._body_faces(body)
    return s._pick_planar_face(faces, target, side)[0] if faces else None


def _select_face_through(s, body, normal, side, point_mm, label: str):
    """Select the planar face facing `normal` that the 3D point lies on.

    A face selector with an explicit ':outer'/':inner' side keeps picking that
    extreme face; without one the point decides, so a pocket floor or a step
    between the outermost and innermost face can be sketched on too.
    """
    if side is not None:
        return s._select_planar_face(body, normal, label, side)
    position = sum(p * n for p, n in zip(point_mm, normal))
    facing = s._planar_faces_facing(s._body_faces(body), normal)
    at_level = [f for f, pos in facing if abs(pos - position) <= s._ON_FACE_TOLERANCE_MM]
    # faces at one height (a top split by a slot): the one the point is on
    face = min(at_level, key=lambda f: s._off_face_mm(f, point_mm), default=None)
    if face is None:
        levels = ", ".join(f"{pos:g}" for pos in sorted({round(pos, 6) for _, pos in facing})) or "none"
        raise SolidWorksError(
            f"No planar {label} face through ({', '.join(f'{c:g}' for c in point_mm)}) mm: the faces "
            f"facing that way lie at {levels} mm along it. Give a point on one of them."
        )
    s._model.ClearSelection2(True)
    if not binding.wrap(face, s._mod.IEntity).Select4(False, None):
        raise SolidWorksError(f"Could not select the {label} face.")
    return face


def _off_face_mm(s, face, point_mm) -> float:
    """How far the 3D point lies from the face: 0 on it, more beyond its edge
    or over an opening in it, such as a hole."""
    nearest = face.GetClosestPointOn(*(mm_to_m(c) for c in point_mm))
    if not nearest or len(nearest) < 3:
        raise SolidWorksError("SolidWorks found no nearest point on the face.")
    return math.dist(point_mm, [m_to_mm(c) for c in nearest[:3]])


def _parse_direction(s, token: str):
    """'+z'/'-x'/... -> a unit vector tuple. Raises on an unknown token."""
    key = (token or "").lower().strip()
    if key not in s._DIRECTIONS:
        raise SolidWorksError(f"Unknown direction '{token}'. Use +x/-x/+y/-y/+z/-z.")
    return s._DIRECTIONS[key]


def _face_index(selector) -> int | None:
    """'#5' or '5' -> 5, a face by its list_faces index; a direction -> None."""
    text = str(selector).strip()
    digits = text[1:] if text.startswith("#") else text
    return int(digits) if digits.isdigit() else None


def _parse_face_selector(s, token: str, default_side: str | None = "outer"):
    """'+z' or '+z:inner' -> ((0,0,1), 'outer'|'inner'); pure, unit-tested.

    The optional ':inner' suffix asks for the cavity-side face instead of the
    outside skin, where several faces share the same normal (a shelled box, a
    room). Without a suffix the side is `default_side`; tools that get a point
    on the face pass None and let the point pick the face.
    """
    text = (token or "").lower().strip()
    direction, _, side = text.partition(":")
    side = side.strip() or default_side
    if side is None:
        return s._parse_direction(direction), None
    if side not in s._FACE_SIDES:
        raise SolidWorksError(
            f"Unknown face side ':{side}' in '{token}'. Use ':outer' (default) or ':inner'."
        )
    return s._parse_direction(direction), side


def _edge_parallel_to(s, edge_dispatch, target) -> bool:
    """True if a STRAIGHT edge runs parallel to unit vector `target`.

    Requires the edge's underlying curve to be a line, so arcs left by a
    fillet/chamfer (open arcs that DO have two vertices) and a hole's circle
    are never matched, then compares the line direction against `target`.
    """
    edge = binding.wrap(edge_dispatch, s._mod.IEdge)
    curve = binding.wrap(edge.GetCurve(), s._mod.ICurve)
    if curve is None or not curve.IsLine():
        return False
    start = edge.GetStartVertex()
    end = edge.GetEndVertex()
    if start is None or end is None:
        return False
    p1 = binding.wrap(start, s._mod.IVertex).GetPoint()
    p2 = binding.wrap(end, s._mod.IVertex).GetPoint()
    dx, dy, dz = p2[0] - p1[0], p2[1] - p1[1], p2[2] - p1[2]
    length = (dx * dx + dy * dy + dz * dz) ** 0.5
    if length < 1e-9:
        return False
    dot = abs(dx * target[0] + dy * target[1] + dz * target[2]) / length
    return dot > 0.999  # ~2.6 degrees


def _parse_edge_indices(selector):
    """Return a list of int indices if `selector` denotes indices, else None.

    Accepts a list/tuple of ints, or a string like '2,5' / '2 5'.
    """
    if isinstance(selector, (list, tuple)):
        return [int(i) for i in selector]
    text = str(selector).strip()
    if text and any(c.isdigit() for c in text) and all(c.isdigit() or c in ", " for c in text):
        return [int(p) for p in text.replace(",", " ").split()]
    return None


def _select_edges(s, body, selector="all") -> int:
    """Append-select body edges matching `selector`; return how many.

    selector: 'all' = every edge; 'x'|'y'|'z' = straight edges parallel to
    that world axis (for an add_box block, 'z' is the depth edges); a face
    outline like '+z:outline' (see _select_outline); or explicit indices as
    [2, 5] or '2,5' (into list_edges order).
    """
    edges = body.GetEdges()
    if not edges:
        return 0
    if not isinstance(edges, (list, tuple)):
        edges = [edges]
    s._model.ClearSelection2(True)
    count = 0

    indices = s._parse_edge_indices(selector)
    if indices is not None:
        for idx in indices:
            if idx < 0 or idx >= len(edges):
                raise SolidWorksError(f"Edge index {idx} is out of range (0..{len(edges) - 1}).")
            if binding.wrap(edges[idx], s._mod.IEntity).Select4(True, None):
                count += 1
        return count

    feature = re.fullmatch(r"feature:(.+)", str(selector).strip(), re.IGNORECASE)
    if feature:
        return s._select_feature_edges(feature.group(1).strip())
    sel = str(selector).lower().replace(" ", "")
    outline = re.fullmatch(r"([+-][xyz]):outline", sel)
    if outline:
        return s._select_outline(body, outline.group(1))
    if sel != "all" and sel not in s._EDGE_AXES:
        raise SolidWorksError(
            f"Unknown edge selector '{selector}'. Use 'all', 'x'/'y'/'z', a face outline like "
            "'+z:outline', a feature's edges like 'feature:Boss', or indices like '2,5'."
        )
    target = s._EDGE_AXES.get(sel)
    for edge_dispatch in edges:
        if target is not None and not s._edge_parallel_to(edge_dispatch, target):
            continue
        if binding.wrap(edge_dispatch, s._mod.IEntity).Select4(True, None):
            count += 1
    return count


def _select_feature_edges(s, name: str) -> int:
    """Append-select every edge of the faces feature `name` made: rounding them
    all at once gives a boss or a rib the soft look of a moulded part."""
    feature = s._history_feature(name)
    extension = binding.wrap(s._model.Extension, s._mod.IModelDocExtension)
    seen, count = set(), 0
    for face in feature.GetFaces() or ():
        for edge in binding.wrap(face, s._mod.IFace2).GetEdges() or ():
            key = bytes(extension.GetPersistReference3(edge))  # one edge, two faces: select it once
            if key in seen:
                continue
            seen.add(key)
            if binding.wrap(edge, s._mod.IEntity).Select4(True, None):
                count += 1
    if not count:
        raise SolidWorksError(f"Feature '{name}' has no edges to round.")
    return count


def _select_outline(s, body, direction: str) -> int:
    """Select the outer loop of the outermost planar face facing `direction`:
    its outline, without the edges of holes and pockets inside it."""
    face = s._planar_face_by_normal(body, s._parse_direction(direction), "outer")
    if face is None:
        raise SolidWorksError(f"No planar {direction} face to take the outline of.")
    loops = [binding.wrap(loop, s._mod.ILoop2) for loop in binding.wrap(face, s._mod.IFace2).GetLoops() or ()]
    outer = next((loop for loop in loops if loop.IsOuter()), None)
    if outer is None:
        raise SolidWorksError(f"The {direction} face has no outer loop.")
    count = 0
    for edge in outer.GetEdges() or ():
        if binding.wrap(edge, s._mod.IEntity).Select4(True, None):
            count += 1
    return count


def _select_planar_face(s, body, normal, label: str, side: str = "outer"):
    """Select the outermost (default) or innermost planar face facing `normal`."""
    face = s._planar_face_by_normal(body, normal, side)
    if face is None:
        raise SolidWorksError(f"No planar {label} face found.")
    s._model.ClearSelection2(True)
    if not binding.wrap(face, s._mod.IEntity).Select4(False, None):
        raise SolidWorksError(f"Could not select the {label} face.")
    return face


def _plane_point_size(points_mm) -> int:
    """2 for points [u, v] in a plane's own frame, 3 for [x, y, z] on it.
    Checked before any sketch opens: [u, v] given where [x, y, z] was
    read took SolidWorks down."""
    sizes = {len(p) if isinstance(p, (list, tuple)) and all(isinstance(c, (int, float)) for c in p) else 0
             for p in points_mm}
    if len(sizes) != 1 or sizes.pop() not in (2, 3):
        raise SolidWorksError(f"Give the points all as [u, v] on the plane or all as [x, y, z] on it, in mm "
                              f"(got {points_mm}).")
    return len(points_mm[0])
