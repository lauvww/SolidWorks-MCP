"""Sketch and feature helpers shared by the modelling modules."""

import math
import re

import pythoncom
import win32com.client

from . import binding
from .constants import (
    SW_CONSTRAINED_CORNER_KEEP,
    SW_CONSTRAINT_RADIUS,
    SW_COSMETIC_THREAD_WITH_CALLOUT,
    SW_END_COND_BLIND,
    SW_END_COND_UP_TO_NEXT,
    SW_END_COND_UP_TO_SURFACE,
    SW_FULLY_CONSTRAINED,
    SW_RELATIONS_ALL,
    SW_SKETCH_ARC,
    SW_START_SKETCH_PLANE,
)
from .errors import SolidWorksError
from .sketch_constraints import MAX_DIMENSIONED_VERTICES, SketchDefiner
from .units import m_to_mm, mm_to_m


def _finish_feature(s, feature, name: str, **extra) -> dict:
    """Name a freshly created feature, rebuild, and build the result dict.

    Shared tail for the feature builders. `rebuild_ok` mirrors set_dimension
    so the agent can tell when a feature was created but the rebuild failed.
    """
    try:
        feature.Name = name
    except pythoncom.com_error:
        pass  # naming is best-effort; we read the real name back below
    rebuilt_ok = bool(s._model.ForceRebuild3(False))
    return {
        "ok": True,
        "feature": feature.Name,
        "rebuild_ok": rebuilt_ok,
        **extra,
        "mass_properties": s.get_mass_properties()["mass_properties"],
    }


def _with_depth(result: dict, depth_mm) -> dict:
    """Name a blind cut's depth among its dimensions; a through-all cut has none."""
    if depth_mm is not None:
        result["dimensions"]["depth"] = f"D1@{result['feature']}"
    return result


def _extrude_sketch(s, depth_mm: float | None, name: str, sketch: dict, hint: str = "",
                    role: str = "depth", reverse: bool = False, draft_deg: float = 0.0,
                    merge: bool = True, end_face=None) -> dict:
    """Extrude the sketch just closed (it stays selected) depth_mm along its
    normal (reverse: the other way), merged with the body; finish the
    feature and name its depth. depth_mm None runs up to the next face of
    the part instead, or up to end_face when given, ending on its shape,
    with no depth to name.

    Shared by every boss. `sketch` is the _define_sketch result, `role` the
    depth's name among the dimensions, `hint` what to check when it fails.
    draft_deg tapers the walls inwards as they rise (negative: outwards) and
    is named 'draft'; merge=False keeps the result a body of its own, named
    in the result's 'body'.
    """
    bodies_before = {body.Name for body in s._part_bodies()}
    feat_mgr = binding.wrap(s._model.FeatureManager, s._mod.IFeatureManager)
    up_to_next = depth_mm is None
    if end_face is not None:
        data = binding.wrap(binding.wrap(s._model.SelectionManager, s._mod.ISelectionMgr).CreateSelectData(),
                            s._mod.ISelectData)
        data.Mark = 1
        if not binding.wrap(end_face, s._mod.IEntity).Select4(True, data):
            raise SolidWorksError("Could not select the face to extrude up to.")
    end = SW_END_COND_BLIND if not up_to_next else SW_END_COND_UP_TO_SURFACE if end_face else SW_END_COND_UP_TO_NEXT
    extrude = feat_mgr.FeatureExtrusion3(
        True, False, reverse,      # Sd (single dir), Flip, Dir
        end, 0,                    # T1, T2 (end conditions)
        0.0 if up_to_next else mm_to_m(depth_mm), 0.0,  # D1 (depth), D2
        bool(draft_deg), False,    # Dchk1 (draft), Dchk2
        draft_deg < 0, False,      # Ddir1 (outward), Ddir2
        math.radians(abs(draft_deg)), 0.0,  # Dang1, Dang2 (draft, radians)
        False, False,              # OffsetReverse1, OffsetReverse2
        False, False,              # TranslateSurface1, TranslateSurface2
        bool(merge),               # Merge
        True,                      # UseFeatScope
        True,                      # UseAutoSelect
        SW_START_SKETCH_PLANE,     # T0 (start condition)
        0.0,                       # StartOffset
        False,                     # FlipStartOffset
    )
    if extrude is None:
        raise SolidWorksError(f"FeatureExtrusion3 failed (None). {hint}".strip())
    result = s._finish_feature(extrude, name, **sketch)
    if not up_to_next:
        result["dimensions"][role] = f"D1@{result['feature']}"
    if draft_deg:
        feature = binding.wrap(extrude, s._mod.IFeature)
        result["dimensions"]["draft"] = next(d["name"] for d in s._dimension_entries(feature)
                                             if d["unit"] == "deg")
    if not merge:
        [result["body"]] = [body.Name for body in s._part_bodies() if body.Name not in bodies_before]
    return result


def _clean_polygon(points_mm) -> list:
    """Distinct polygon vertices as tuples, [x, y] or [x, y, z]; pure (no COM), unit-testable.

    Drops coincident consecutive points and a trailing point equal to the
    first (so open and explicitly-closed rings both work). Raises if fewer
    than 3 distinct vertices remain.
    """
    def same(a, b):
        return all(abs(p - q) < 1e-9 for p, q in zip(a, b))

    cleaned = []
    for point in points_mm:
        p = tuple(float(c) for c in point)
        if not cleaned or not same(p, cleaned[-1]):
            cleaned.append(p)
    if len(cleaned) >= 2 and same(cleaned[0], cleaned[-1]):
        cleaned.pop()  # drop an explicit closing point
    if len(cleaned) < 3:
        raise SolidWorksError(
            f"A profile needs at least 3 distinct points (got {len(cleaned)})."
        )
    return cleaned


def _loft_section(s, section):
    """A loft profile: a cleaned polygon, or a checked round section
    {"center_mm": [x, y], "diameter_mm": d}; pure, unit-tested."""
    if not isinstance(section, dict):
        return s._clean_polygon(section)
    try:
        (cx, cy), diameter = section["center_mm"], float(section["diameter_mm"])
        centre = (float(cx), float(cy))
    except (KeyError, TypeError, ValueError):
        raise SolidWorksError(f'A round section is {{"center_mm": [x, y], "diameter_mm": d}} (got {section}).') from None
    if diameter <= 0:
        raise SolidWorksError(f"A round section needs a diameter > 0 (got {diameter}).")
    return {"center_mm": centre, "diameter_mm": diameter}


def _loft_start(section) -> tuple:
    """Where a loft profile starts: +x on a round section, else the first
    vertex; pure, unit-tested."""
    if isinstance(section, dict):
        (cx, cy), diameter = section["center_mm"], section["diameter_mm"]
        return cx + diameter / 2, cy
    return tuple(section[0])


def _check_draft(draft_deg) -> None:
    if not -90.0 < draft_deg < 90.0:
        raise SolidWorksError(f"draft_deg must be between -90 and 90 (got {draft_deg}).")


def _turned_points(points_mm, rotate_deg, about_mm) -> list:
    """[x, y] points turned rotate_deg counterclockwise about about_mm (the
    origin when None); pure, unit-tested."""
    if not rotate_deg:
        return points_mm
    try:
        cx, cy = (0.0, 0.0) if about_mm is None else (float(about_mm[0]), float(about_mm[1]))
        pts = [(float(p[0]), float(p[1])) for p in points_mm]
    except (TypeError, ValueError, IndexError):
        raise SolidWorksError(f"rotate_deg turns [x, y] points about [x, y] (got about_mm={about_mm}).") from None
    c, s = math.cos(math.radians(rotate_deg)), math.sin(math.radians(rotate_deg))
    return [[cx + c * (x - cx) - s * (y - cy), cy + s * (x - cx) + c * (y - cy)] for x, y in pts]


def _corner_groups(corner_radii_mm, count: int) -> list:
    """[(radius_mm, [corner indices]), ...] in corner order; pure (no COM), unit-tested.

    corner_radii_mm is None, one radius for every corner, or one per vertex
    (0 = sharp). Corners with the same radius share one dimension, the way
    vertices at the same x share one, so they form one group.
    """
    if corner_radii_mm is None:
        return []
    radii = ([float(corner_radii_mm)] * count if isinstance(corner_radii_mm, (int, float))
             else [float(r) for r in corner_radii_mm])
    if len(radii) != count:
        raise SolidWorksError(
            f"corner_radii_mm has {len(radii)} values for {count} corners: give one radius for all "
            "corners, or one per vertex (0 = sharp)."
        )
    if any(r < 0 for r in radii):
        raise SolidWorksError(f"Corner radii must be >= 0 (got {radii}).")
    groups = {}
    for i, radius in enumerate(radii):
        if radius > 0:
            groups.setdefault(radius, []).append(i)
    if groups and count > MAX_DIMENSIONED_VERTICES:
        raise SolidWorksError(
            f"Corner radii need a profile of at most {MAX_DIMENSIONED_VERTICES} points (this one has "
            f"{count}): larger profiles are fixed, not dimensioned."
        )
    return sorted(groups.items(), key=lambda group: group[1][0])


def _check_corner_radii(points, groups) -> None:
    """Fail before SolidWorks does; pure (no COM), unit-tested.

    A rounded corner sets its arc back r / tan(angle / 2) along both edges,
    so each needs a real corner and each edge room for the arcs at both its
    ends. Lengths and angles hold in 2D sketch and 3D model points alike.
    """
    n = len(points)
    setback = {}
    for radius, corners in groups:
        for i in corners:
            here = points[i]
            u = [p - h for p, h in zip(points[i - 1], here)]
            w = [p - h for p, h in zip(points[(i + 1) % n], here)]
            cos = sum(a * b for a, b in zip(u, w)) / (math.hypot(*u) * math.hypot(*w))
            angle = math.acos(max(-1.0, min(1.0, cos)))
            if angle < 1e-6 or angle > math.pi - 1e-6:
                raise SolidWorksError(f"Corner {i} cannot be rounded: its edges are in line.")
            setback[i] = radius / math.tan(angle / 2)
    for i in range(n):
        j = (i + 1) % n
        need = setback.get(i, 0.0) + setback.get(j, 0.0)
        length = math.dist(points[i], points[j])
        if need and need > length - 1e-6:
            raise SolidWorksError(
                f"Edge {i}-{j} is {length:g} mm long, but the corner radii at its ends need "
                f"{need:g} mm of it. Use smaller radii."
                + (" Arcs that would meet merge into one, which the corners cannot keep: for a "
                   "circle use add_disc, for round ends add_extruded_slot, for any outline add_sketch with "
                   "tangent arcs." if need < length + 1e-6 else "")
            )


def _round_polyline(points_mm, radius_mm) -> list:
    """Open polyline with filleted interior corners; pure (no COM), unit-testable.

    Returns drawable segments in mm: ("line", (x1,y1), (x2,y2)) or
    ("arc", (cx,cy), (sx,sy), (ex,ey), direction) where direction is +1 (CCW)
    or -1 (CW). Each interior corner is replaced by a tangent arc of radius
    radius_mm. A straight 2-point path needs no radius; a path with corners
    requires radius_mm > 0. Raises if the radius does not fit a segment.
    """
    clean = []
    for p in points_mm:
        q = (float(p[0]), float(p[1]))
        if not clean or abs(q[0] - clean[-1][0]) > 1e-9 or abs(q[1] - clean[-1][1]) > 1e-9:
            clean.append(q)
    if len(clean) < 2:
        raise SolidWorksError(f"A path needs at least 2 distinct points (got {len(clean)}).")
    if len(clean) == 2:
        return [("line", clean[0], clean[1])]
    if radius_mm <= 0:
        raise SolidWorksError("bend_radius must be > 0 for a path with corners.")

    # Pass 1: fillet geometry per interior corner that genuinely turns.
    corners = []
    for i in range(1, len(clean) - 1):
        a, v, b = clean[i - 1], clean[i], clean[i + 1]
        ax, ay = a[0] - v[0], a[1] - v[1]
        bx, by = b[0] - v[0], b[1] - v[1]
        la, lb = math.hypot(ax, ay), math.hypot(bx, by)
        ax, ay, bx, by = ax / la, ay / la, bx / lb, by / lb
        theta = math.acos(max(-1.0, min(1.0, ax * bx + ay * by)))
        if abs(theta - math.pi) < 1e-6:
            continue  # collinear straight-through: no corner to round
        if theta < 1e-6:
            raise SolidWorksError(
                f"The path doubles back on itself at point {i}; a sweep path cannot fold back 180 degrees."
            )
        setback = radius_mm / math.tan(theta / 2.0)
        if setback > la - 1e-9 or setback > lb - 1e-9:
            raise SolidWorksError(f"bend_radius {radius_mm} is too large for the segment at point {i}.")
        t_in = (v[0] + ax * setback, v[1] + ay * setback)
        t_out = (v[0] + bx * setback, v[1] + by * setback)
        bisx, bisy = ax + bx, ay + by
        lbis = math.hypot(bisx, bisy)
        dist_c = radius_mm / math.sin(theta / 2.0)
        c = (v[0] + bisx / lbis * dist_c, v[1] + bisy / lbis * dist_c)
        cross = (t_in[0] - c[0]) * (t_out[1] - c[1]) - (t_in[1] - c[1]) * (t_out[0] - c[0])
        corners.append({"i": i, "setback": setback, "t_in": t_in, "t_out": t_out,
                        "c": c, "dir": 1 if cross > 0 else -1})

    # Pass 2: two corners sharing a segment must not both eat past its length.
    # Use the distance between corner VERTICES (collinear points between them
    # were skipped and consume no setback).
    for prev, nxt in zip(corners, corners[1:]):
        shared = math.dist(clean[prev["i"]], clean[nxt["i"]])
        if prev["setback"] + nxt["setback"] > shared - 1e-9:
            raise SolidWorksError(
                f"bend_radius {radius_mm} is too large: the bends at points {prev['i']} and {nxt['i']} "
                "overlap on the segment between them."
            )

    # Pass 3: emit segments, skipping any zero-length connecting line.
    segs = []
    cur = clean[0]
    for corner in corners:
        if math.dist(cur, corner["t_in"]) > 1e-9:
            segs.append(("line", cur, corner["t_in"]))
        segs.append(("arc", corner["c"], corner["t_in"], corner["t_out"], corner["dir"]))
        cur = corner["t_out"]
    segs.append(("line", cur, clean[-1]))
    return segs


def _draw_polyline(sk, pts_m, closed: bool = True) -> list:
    """Draw CreateLine segments through 2D points in METRES; return the lines.

    The sketch must already be open; segment i runs from point i to i+1,
    and the last back to the first when closed. Shared by the +Z polygon
    path and the any-face path (which supplies transformed sketch
    coordinates). Drawn with AddToDB: otherwise SolidWorks' automatic
    relations snap a nearly horizontal/vertical segment, which silently
    moves a point and makes a closing segment fail outright. That leaves
    every relation to _define_sketch.
    """
    n = len(pts_m)
    lines = []
    sk.AddToDB = True
    try:
        for i in range(n if closed else n - 1):
            x1, y1 = pts_m[i]
            x2, y2 = pts_m[(i + 1) % n]
            line = sk.CreateLine(x1, y1, 0.0, x2, y2, 0.0)
            if not line:
                raise SolidWorksError(f"Could not create line segment {i}.")
            lines.append(line)
    finally:
        sk.AddToDB = False
    return lines


def _draw_circle(sk, u_m, v_m, radius_m):
    """A circle in the open sketch, drawn with AddToDB: else SolidWorks'
    inference snaps a centre near an axis or another sketch onto it (a hole
    0.75 mm below the x axis landed on it, verified)."""
    sk.AddToDB = True
    try:
        circle = sk.CreateCircleByRadius(u_m, v_m, 0.0, radius_m)
    finally:
        sk.AddToDB = False
    if not circle:
        raise SolidWorksError("Circle sketch failed: CreateCircleByRadius returned nothing.")
    return circle


def _draw_centerline(sk, x1_m, y1_m, x2_m, y2_m):
    """A revolve axis, drawn like _draw_polyline so no automatic relation lands on it."""
    sk.AddToDB = True
    try:
        axis = sk.CreateCenterLine(x1_m, y1_m, 0.0, x2_m, y2_m, 0.0)
    finally:
        sk.AddToDB = False
    if not axis:
        raise SolidWorksError("Could not create the revolve axis (centerline).")
    return axis


def _origin_point(s):
    """The model origin as a sketch point, found via the tree (language-independent)."""
    for feat in s._iter_features():
        if feat.GetTypeName2() == "OriginProfileFeature":
            points = binding.wrap(feat.GetSpecificFeature2(), s._mod.ISketch).GetSketchPoints2()
            if points:
                return binding.wrap(points[0], s._mod.ISketchPoint)
    raise SolidWorksError("The part has no origin point to dimension the sketch from.")


def _open_sketch_definer(s, sk):
    sketch = binding.wrap(sk.ActiveSketch, s._mod.ISketch)
    if sketch is None:
        raise SolidWorksError("No open sketch to define.")
    return sketch, SketchDefiner(s._model, s._mod, sk, sketch, s._origin_point())


def _define_sketch(s, sk, lines=(), circles=(), names=None) -> dict:
    """Fully define the open sketch (see sketch_constraints).

    Returns {'dimensions': {role: 'name@Sketch3'}, 'fully_defined': bool},
    ready to merge into a tool result.
    """
    sketch, definer = s._open_sketch_definer(sk)
    u0, v0, _ = s._sketch_coords(sketch, 0.0, 0.0, 0.0)  # the origin, projected
    dims = definer.define(lines, circles, names, (m_to_mm(u0), m_to_mm(v0)))
    return {"dimensions": dims, "fully_defined": definer.fully_defined()}


def _fix_sketch(s, sk, segments) -> dict:
    """Freeze the open sketch's segments: for paths and splines, which have no
    dimensions worth editing. Same result shape as _define_sketch."""
    _, definer = s._open_sketch_definer(sk)
    definer.fix(segments)
    return {"dimensions": {}, "fully_defined": definer.fully_defined()}


def _sketch_closed_polygon(s, sk, points_mm, corner_radii_mm=None) -> dict:
    """Open a sketch, draw a closed polygon from [x, y] points (mm) and define it.

    Tolerant of open and explicitly-closed rings (see _clean_polygon);
    corner_radii_mm rounds its corners (see _round_corners). Returns the
    _define_sketch result.
    """
    points = s._clean_polygon(points_mm)
    corners = s._profile_corners(points, corner_radii_mm)
    sk.InsertSketch(True)
    try:
        return s._draw_defined_polygon(sk, [(mm_to_m(x), mm_to_m(y)) for x, y in points], corners)
    finally:
        s._model.ClearSelection2(True)
        sk.InsertSketch(True)  # close the sketch, also when drawing failed


def _profile_corners(s, points_mm, corner_radii_mm) -> tuple:
    """Check a profile's corner radii before any sketch opens, so a refused
    radius leaves nothing behind. Returns (vertex count, corner groups)."""
    points = s._clean_polygon(points_mm)
    groups = s._corner_groups(corner_radii_mm, len(points))
    s._check_corner_radii(points, groups)
    return len(points), groups


def _draw_defined_polygon(s, sk, polygon_m, corners) -> dict:
    """Draw the cleaned polygon (sketch coordinates, metres) in the open
    sketch, fully define it and round its corners."""
    count, groups = corners
    if groups and len(polygon_m) != count:
        raise SolidWorksError(
            "Two profile points lie within a micrometre of each other: remove one, so each corner "
            "radius lands on its own corner."
        )
    lines = s._draw_polyline(sk, polygon_m)
    return s._round_corners(sk, lines, groups, s._define_sketch(sk, lines))


def _round_corners(s, sk, lines, groups, defined: dict) -> dict:
    """Round corners of the open, fully defined polygon with sketch fillets.

    Each corner keeps its dimensions as a virtual sharp. One fillet call per
    group of equal radii: SolidWorks gives it one radius dimension and ties
    the group with equal relations. Returns `defined` plus that dimension,
    named 'radius' when every rounded corner shares it, else 'r<i>' after
    the group's first corner.
    """
    if not groups:
        return defined
    sketch = binding.wrap(sk.ActiveSketch, s._mod.ISketch)
    corners = [binding.wrap(binding.wrap(line, s._mod.ISketchLine).GetStartPoint2(), s._mod.ISketchPoint)
               for line in lines]
    dimensions = dict(defined["dimensions"])
    for radius, indices in groups:
        radii_before = {d.GetNameForSelection() for d in s._radius_dimensions(sketch)}
        arcs_before = s._arc_count(sketch)
        s._model.ClearSelection2(True)
        if not all(corners[i].Select4(k > 0, None) for k, i in enumerate(indices)):
            raise SolidWorksError(f"Could not select corner(s) {indices} to round.")
        if sk.CreateFillet(mm_to_m(radius), SW_CONSTRAINED_CORNER_KEEP) is None:
            raise SolidWorksError(f"SolidWorks could not round corner(s) {indices} with R{radius:g}.")
        rounded = s._arc_count(sketch) - arcs_before
        new = [d for d in s._radius_dimensions(sketch) if d.GetNameForSelection() not in radii_before]
        if rounded != len(indices) or len(new) != 1:
            raise SolidWorksError(
                f"Rounding corner(s) {indices} with R{radius:g} gave {rounded} arc(s) and {len(new)} "
                "radius dimension(s); expected one arc per corner and one dimension."
            )
        role = "radius" if len(groups) == 1 else f"r{indices[0]}"
        new[0].Name = role
        dimensions[role] = new[0].GetNameForSelection()
    s._model.ClearSelection2(True)
    return {"dimensions": dimensions, "fully_defined": sketch.GetConstrainedStatus() == SW_FULLY_CONSTRAINED}


def _radius_dimensions(s, sketch) -> list:
    """The sketch's radius dimensions (IDimension), found through their relations."""
    relations = binding.wrap(sketch.RelationManager, s._mod.ISketchRelationManager)
    found = []
    for relation_dispatch in relations.GetRelations(SW_RELATIONS_ALL) or ():
        relation = binding.wrap(relation_dispatch, s._mod.ISketchRelation)
        if relation.GetRelationType() == SW_CONSTRAINT_RADIUS:
            display = binding.wrap(relation.GetDisplayDimension(), s._mod.IDisplayDimension)
            found.append(binding.wrap(display.GetDimension2(0), s._mod.IDimension))
    return found


def _arc_count(s, sketch) -> int:
    return sum(1 for segment in sketch.GetSketchSegments() or ()
               if binding.wrap(segment, s._mod.ISketchSegment).GetType() == SW_SKETCH_ARC)


def _open_face_sketch(s, sk, face: str):
    """Open a sketch on the already-selected face and return it (never None).

    Callers must close it in a `finally`: a sketch left open after a rejected
    point makes the NEXT InsertSketch close it instead of opening a new one,
    so one loud failure would break the following operation too.
    """
    sk.InsertSketch(True)
    sketch = binding.wrap(sk.ActiveSketch, s._mod.ISketch)
    if sketch is None:
        raise SolidWorksError(
            f"Could not open a sketch on the {face} face (InsertSketch gave no active sketch). "
            "Was a sketch left open by an earlier failed operation?"
        )
    return sketch


def _sketch_coords(s, sketch, x_m, y_m, z_m):
    """A 3D model point (m) in the sketch's own coordinates (u, v, w), in m.

    Via ISketch.ModelToSketchTransform; w is the distance off the sketch
    plane. The point must be a proper SAFEARRAY VARIANT -- a plain Python
    list is mis-marshalled by CreatePoint.
    """
    xform = binding.wrap(sketch.ModelToSketchTransform, s._mod.IMathTransform)
    mathutil = binding.wrap(s._sw.GetMathUtility(), s._mod.IMathUtility)
    coords = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [x_m, y_m, z_m])
    p = binding.wrap(mathutil.CreatePoint(coords), s._mod.IMathPoint)
    return binding.wrap(p.MultiplyTransform(xform), s._mod.IMathPoint).ArrayData


def _plane_points_uv(s, sketch, points_mm, in_plane: bool, label: str) -> list:
    """The points as the open sketch's (u, v) in metres: [u, v] are that
    already (the frame add_plane and add_sketch give); [x, y, z] must lie on the plane."""
    if in_plane:
        return [(mm_to_m(u), mm_to_m(v)) for u, v in points_mm]
    return [s._model_to_sketch_uv(sketch, *(mm_to_m(c) for c in p), label) for p in points_mm]


def _model_to_sketch_uv(s, sketch, x_m, y_m, z_m, face):
    """Map a 3D model point (m) to the active sketch's local 2D (u, v) (m).

    The point must LIE on the sketch's face: local[2] is its perpendicular
    distance to the face plane, which we reject past _ON_FACE_TOLERANCE_MM so
    an off-face point fails fast instead of being silently projected onto the
    face (which would place the feature at the wrong spot). `face` names the
    face in the error.
    """
    local = s._sketch_coords(sketch, x_m, y_m, z_m)
    off_mm = m_to_mm(local[2])
    if abs(off_mm) > s._ON_FACE_TOLERANCE_MM:
        raise SolidWorksError(
            f"Point ({m_to_mm(x_m):g}, {m_to_mm(y_m):g}, {m_to_mm(z_m):g}) mm is not "
            f"on the {face} face: it is {off_mm:.3f} mm off the face. Give a "
            f"point on the face (the perpendicular distance must be ~0)."
        )
    return local[0], local[1]


def _open_sketch_on_face(s, face: str, point_mm):
    """Select the face -- the one through point_mm unless the selector names a
    side -- and open a sketch on it. Returns (sketch manager, open sketch)."""
    sk, sketch, _ = s._open_sketch_on_face_of(face, point_mm)
    return sk, sketch


def _open_sketch_on_face_of(s, face: str, point_mm):
    """As _open_sketch_on_face, and the face itself: (sketch manager, sketch, face)."""
    body = s._solid_body()
    normal, side = s._parse_face_selector(face, default_side=None)
    picked = s._select_face_through(body, normal, side, point_mm, face)
    sk = binding.wrap(s._model.SketchManager, s._mod.ISketchManager)
    return sk, s._open_face_sketch(sk, face), picked


def _sketch_circle_on_face(s, face: str, diameter_mm: float, x_mm: float, y_mm: float, z_mm: float,
                           from_edges: bool = False) -> dict:
    """A fully defined circle on the face through (x, y, z); the sketch is
    closed again. from_edges dimensions its centre from the face's nearest
    straight edges instead of the origin, so it follows them."""
    before = {f.Name for f in s._history()}
    sk, sketch, picked = s._open_sketch_on_face_of(face, (x_mm, y_mm, z_mm))
    try:
        try:
            u, v = s._model_to_sketch_uv(sketch, mm_to_m(x_mm), mm_to_m(y_mm),
                                            mm_to_m(z_mm), face)
            circle = s._draw_circle(sk, u, v, mm_to_m(diameter_mm / 2.0))
            if not from_edges:
                # x/y are the face sketch's own horizontal/vertical directions
                return s._define_sketch(sk, circles=[circle], names={("x", 0): "x", ("y", 0): "y"})
            return s._define_from_edges(sk, sketch, circle, picked, face)
        finally:
            s._model.ClearSelection2(True)
            sk.InsertSketch(True)  # close the sketch, also when the point is rejected
    except SolidWorksError:
        if from_edges:
            s._remove_features_since(before)  # a refused from_edges leaves no sketch behind
        raise


def _define_from_edges(s, sk, sketch, circle, face_dispatch, label: str) -> dict:
    """Define a circle by its diameter and its centre's distances to the
    nearest straight edge of the face along each sketch axis."""
    _, definer = s._open_sketch_definer(sk)
    arc = binding.wrap(circle, s._mod.ISketchArc)
    centre = binding.wrap(arc.GetCenterPoint2(), s._mod.ISketchPoint)
    nearest = {}  # axis -> (distance, edge, its end points in model mm)
    for dispatch in binding.wrap(face_dispatch, s._mod.IFace2).GetEdges() or ():
        edge = binding.wrap(dispatch, s._mod.IEdge)
        curve = binding.wrap(edge.GetCurve(), s._mod.ICurve)
        if curve is None or not curve.IsLine():
            continue
        ends = [binding.wrap(v, s._mod.IVertex).GetPoint() for v in (edge.GetStartVertex(), edge.GetEndVertex())]
        (u1, v1, _), (u2, v2, _) = (s._sketch_coords(sketch, *p) for p in ends)
        # an edge along the sketch's v axis fixes x (u), one along u fixes y (v)
        for axis, across, along, place in (("x", abs(u2 - u1), abs(v2 - v1), u1), ("y", abs(v2 - v1), abs(u2 - u1), v1)):
            if across < 1e-9 < along:
                distance = abs(place - (centre.X if axis == "x" else centre.Y))
                if distance < nearest.get(axis, (float("inf"),))[0]:
                    nearest[axis] = (distance, dispatch, [[round(m_to_mm(c), 4) for c in p] for p in ends])
    missing = [axis for axis in ("x", "y") if axis not in nearest]
    if missing:
        raise SolidWorksError(f"from_edges needs a straight edge on the {label} face along each sketch axis; "
                              f"there is none to measure {' and '.join(missing)} from. Leave from_edges out "
                              "to dimension from the origin.")
    dims = {"diameter": definer._diameter(arc, "diameter")}
    for axis, add in (("x", s._model.AddHorizontalDimension2), ("y", s._model.AddVerticalDimension2)):
        entity = binding.wrap(nearest[axis][1], s._mod.IEntity)
        dims[axis] = definer.dimension_to(add, centre, entity, axis)
    return {"dimensions": dims, "fully_defined": definer.fully_defined(),
            "measured_from": {axis: {"edge_mm": nearest[axis][2]} for axis in ("x", "y")}}


def _sketch_polygon_on_face(s, face: str, points_mm, corner_radii_mm=None) -> dict:
    """A fully defined polygon through 3D points on the face, its corners
    rounded by corner_radii_mm; the sketch is closed again."""
    if not points_mm:
        raise SolidWorksError("No profile points given.")
    corners = s._profile_corners(points_mm, corner_radii_mm)
    sk, sketch = s._open_sketch_on_face(face, points_mm[0])
    try:
        uv_m = [s._model_to_sketch_uv(sketch, mm_to_m(p[0]), mm_to_m(p[1]),
                                         mm_to_m(p[2]), face)
                for p in points_mm]
        # x/y dimensions run along the face sketch's own axes
        return s._draw_defined_polygon(sk, s._clean_polygon(uv_m), corners)
    finally:
        s._model.ClearSelection2(True)
        sk.InsertSketch(True)  # close the sketch, also when a point is rejected


def _require_path_starts_along_x(path_mm) -> None:
    """Fail-fast: a swept-profile path must start at the origin heading +X.

    The cross-section sits on the Right plane (normal +X), so the path's start
    tangent must be +X for the profile to be perpendicular to it. Pure helper.
    """
    raw = [(float(x), float(y)) for x, y in path_mm]
    if len(raw) < 2:
        raise SolidWorksError("path needs at least 2 points.")
    p0 = raw[0]
    p1 = next((p for p in raw[1:] if abs(p[0] - p0[0]) > 1e-9 or abs(p[1] - p0[1]) > 1e-9), None)
    if p1 is None:
        raise SolidWorksError("path needs at least 2 distinct points.")
    if math.hypot(p0[0], p0[1]) > 1e-6:
        raise SolidWorksError("path must start at the origin (0,0).")
    dx, dy = p1[0] - p0[0], p1[1] - p0[1]
    if dx / math.hypot(dx, dy) < 1.0 - 1e-6:  # start tangent not +X
        raise SolidWorksError("path must start along +X (first segment pointing +X).")


def _rib_material_reversed(start, end, toward) -> bool:
    """Whether InsertRib must reverse its material side to grow toward `toward`.

    SolidWorks grows a rib to the RIGHT of start->end (viewed from +Z), so a
    toward point on the left needs ReverseMaterialDir. Pure, unit-tested.
    """
    dx, dy = end[0] - start[0], end[1] - start[1]
    length = math.hypot(dx, dy)
    if length < 1e-9:
        raise SolidWorksError("The rib line has zero length: start and end coincide.")
    side = dx * (toward[1] - start[1]) - dy * (toward[0] - start[0])  # > 0: left
    if abs(side) / length < 1e-6:
        raise SolidWorksError(
            "toward_mm lies on the rib line; pick a point on the side to fill."
        )
    return side > 0


def _parse_thread_size(size) -> tuple:
    """(diameter, pitch) in mm from an ISO metric size like 'M10x1.5'; pure."""
    match = re.fullmatch(r"M(\d+(?:\.\d+)?)x(\d+(?:\.\d+)?)", str(size))
    if not match:
        raise SolidWorksError(
            f"Unknown thread size '{size}'. Use ISO metric notation like 'M10x1.5' or 'M3x0.5'."
        )
    return float(match.group(1)), float(match.group(2))


def _thread_minor_diameter(diameter_mm, pitch_mm) -> float:
    """ISO basic minor diameter D1 = D - 2 * 5*sqrt(3)/16 * P (ISO 724); pure."""
    return diameter_mm - 5 * math.sqrt(3) / 8 * pitch_mm


def _wizard_values(kind: str, fit: int, through: bool) -> list:
    """HoleWizard5's Value1..Value12 for `kind`; -1 means 'from the standard'.

    Found by trial on SOLIDWORKS 2026, each vector verified by a volume test:
    a plain hole cut through all fails unless its unused values are 0, while a
    tapped hole given zeros cuts garbage. A tapped hole keeps its cosmetic
    thread: without one SolidWorks mills the threaded length at the major
    diameter.
    """
    if kind == "tapped":
        thread_end = 1.0 if through else 0.0  # swWzdHoleThreadEndCondition_e
        return [-1.0] * 6 + [float(SW_COSMETIC_THREAD_WITH_CALLOUT), thread_end] + [-1.0] * 4
    if kind == "clearance":
        return [float(fit)] + [0.0 if through else -1.0] * 11
    return [-1.0, -1.0, -1.0, float(fit)] + [-1.0] * 8  # counterbore/countersink: fit is Value4
