"""Create parts and their base shapes."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session
import math
import os
try:
    import pythoncom
    import win32com.client
    import win32gui
except ImportError:  # off Windows the server still lists its tools
    pythoncom = win32com = win32gui = None
from .. import binding
from ..constants import SW_END_COND_BLIND, SW_PREF_DEFAULT_TEMPLATE_PART, SW_SKETCH_ARC, SW_SKETCH_LINE
from ..errors import SolidWorksError
from ..units import deg_to_rad, m_to_mm, mm_to_m


@tool(domain="parts.create")
async def new_part() -> dict:
    """Create a new empty part document; it becomes the current part."""
    return await _call(_session.new_part)


@tool(domain="parts.create")
async def add_box(width_mm: float, height_mm: float, depth_mm: float,
                  name: str = "BlockExtrude") -> dict:
    """Add a rectangular block: sketch width x height on the first plane, extrude by depth.

    Dimensions are in millimetres. Returns the created feature name, the
    addressable depth dimension ('D1@<name>'), `dimensions` (width, height,
    depth; for set_dimension) and the resulting mass properties.
    """
    return await _call(_session.add_box, width_mm, height_mm, depth_mm, name)


@tool(domain="parts.create")
async def add_extruded_profile(points_mm: list, depth_mm: float, name: str = "Extrude",
                               corner_radii_mm: float | list | None = None, rotate_deg: float = 0.0,
                               about_mm: list | None = None, draft_deg: float = 0.0, merge: bool = True) -> dict:
    """Extrude a closed polygon into a solid: points_mm = [[x,y], ...] in mm.

    The polygon (first-plane coordinates, same as add_box) is auto-closed and
    extruded by depth_mm. Unlocks arbitrary prismatic shapes (brackets, profiles,
    polygons). corner_radii_mm rounds the corners with real sketch fillets: one
    radius for all, or one per vertex (0 = sharp); equal radii share one
    dimension ('radius', else 'r<i>'). rotate_deg turns the profile
    counterclockwise about about_mm ([x, y], the origin by default) first: draw
    a crank or a lug straight, then set it at its angle. draft_deg tapers the
    walls inwards as they rise (negative: outwards), a dimension 'draft' (a
    moulded boss, a printable taper). merge=False keeps the result a separate
    body: list_bodies, combine_bodies. Returns mass properties (volume = polygon
    area * depth; a right-angled corner of radius r loses r^2 (1 - pi/4), a
    concave one gains it).
    """
    return await _call(_session.add_extruded_profile, points_mm, depth_mm, name, corner_radii_mm, rotate_deg,
                       about_mm, draft_deg, merge)


@tool(domain="parts.create")
async def add_extruded_spline(points_mm: list, depth_mm: float, name: str = "Spline") -> dict:
    """Extrude a smooth CLOSED spline through points: points_mm = [[x,y], ...] in mm.

    Like add_extruded_profile but the outline is a smooth curve through the points
    (free-form/organic shapes: cams, rounded outlines, aesthetic bosses), auto-closed
    and extruded by depth_mm. A spline's area is not analytic, so the returned volume
    is the measured value. Returns mass properties. Use new_part first.
    """
    return await _call(_session.add_extruded_spline, points_mm, depth_mm, name)


@tool(domain="parts.create")
async def add_disc(diameter_mm: float, thickness_mm: float, name: str = "Disc",
                   x_mm: float = 0.0, y_mm: float = 0.0) -> dict:
    """Create a disc/puck/flange: a circle extruded along +Z, centred at (x_mm, y_mm).

    Flat faces are +Z/-Z, so add_hole and add_circular_pattern compose with it
    (round-flange bolt circles). The centre defaults to the origin; off it, its
    x and y are dimensions. Returns mass properties. Use new_part first.
    """
    return await _call(_session.add_disc, diameter_mm, thickness_mm, name, x_mm, y_mm)


@tool(domain="parts.create")
async def add_cylinder(diameter_mm: float, height_mm: float, name: str = "Revolve") -> dict:
    """Create a cylinder by revolving a profile 360° about an axis.

    The first revolve-based primitive. Returns the resulting mass properties
    (volume = π · r² · h). Use new_part first.
    """
    return await _call(_session.add_cylinder, diameter_mm, height_mm, name)


@tool(domain="parts.create")
async def add_cone(bottom_diameter_mm: float, top_diameter_mm: float,
                   height_mm: float, name: str = "Revolve") -> dict:
    """Create a cone/frustum by revolving a trapezoidal profile 360°.

    top_diameter_mm = 0 gives a full cone. Returns mass properties
    (volume = π·h/3 · (rb² + rb·rt + rt²)). Use new_part first.
    """
    return await _call(_session.add_cone, bottom_diameter_mm, top_diameter_mm, height_mm, name)


@tool(domain="parts.create")
async def add_revolved_profile(profile_mm: list, angle_deg: float = 360.0,
                               name: str = "Revolve", corner_radii_mm: float | list | None = None,
                               axis_mm: list | None = None) -> dict:
    """Revolve a closed profile on the Front plane about an axis in it.

    Without axis_mm: profile_mm = [[r, z], …] in mm, r = distance from the Y axis,
    z = position along it. With axis_mm = [[x1, y1], [x2, y2]]: profile_mm gives
    [x, y] points and the axis is the line through those two points, anywhere and
    at any angle (a hub turned about its own centre). Auto-closed and spun
    angle_deg (default 360°). Points on the axis give a solid (shafts, vases); a
    profile away from it gives a ring. The profile may not cross the axis.
    corner_radii_mm rounds corners as for add_extruded_profile (not those on the
    axis). Returns mass properties. Use new_part first.
    """
    return await _call(_session.add_revolved_profile, profile_mm, angle_deg, name, corner_radii_mm, axis_mm)


@tool(domain="parts.create")
async def add_swept_pipe(path_mm: list, diameter_mm: float,
                         bend_radius_mm: float = 0.0, name: str = "Pipe", smooth: bool = False) -> dict:
    """Sweep a circular profile (pipe/tube/rod) along a 2D or 3D path.

    path_mm = [[x, y], …] in mm on the Front plane, or [[x, y, z], …] in mm
    through space, is the centreline. A 2D path rounds corners with
    bend_radius_mm (required when it turns; a straight 2-point path needs none)
    or, with smooth=True, runs a spline through the points. A 3D path is always
    a smooth spline through its points (bend_radius_mm does not apply), for air
    passages that leave one plane. diameter_mm = outer Ø; the round profile is
    auto-generated perpendicular to the path. Returns mass properties
    (pi r^2 x path_length_mm). Use new_part first.
    """
    return await _call(_session.add_swept_pipe, path_mm, diameter_mm, bend_radius_mm, name, smooth)


@tool(domain="parts.create")
async def add_swept_profile(profile_mm: list, path_mm: list,
                            bend_radius_mm: float = 0.0, name: str = "Sweep",
                            corner_radii_mm: float | list | None = None) -> dict:
    """Sweep an arbitrary closed PROFILE (cross-section) along a 2D PATH.

    profile_mm = [[u,v],…] in mm: the closed cross-section on the Right plane (u →
    world -Z, v → world +Y), centred near the origin. path_mm = [[x,y],…] in mm on
    the Front plane — MUST start at the origin heading +X (the profile is
    perpendicular to the path there). Path corners are rounded with bend_radius_mm;
    corner_radii_mm rounds the profile's corners as for add_extruded_profile.
    Volume = profile_area · path_length. For non-round extrusions along a path
    (rails, gaskets, trim, channels). Returns mass properties. Use new_part first.
    """
    return await _call(_session.add_swept_profile, profile_mm, path_mm, bend_radius_mm, name, corner_radii_mm)


@tool(domain="parts.create")
async def add_lofted_solid(profiles_mm: list, heights_mm: list, name: str = "Loft") -> dict:
    """Loft (blend) 2+ closed profiles on parallel planes stacked along +Z.

    profiles_mm: per profile a polygon [[x,y],…] (mm) in Front-plane coords, or a
    round section {"center_mm": [x, y], "diameter_mm": d} (thick at the knee,
    thin at the foot, centres free to wander). heights_mm = the +Z offset (mm)
    of each profile, same length, strictly increasing, starting at 0. A
    2-profile loft is a ruled transition; 3+ blend smoothly. Each profile
    starts at its first vertex (a round one on +x): give polygons in a
    consistent vertex order to avoid twist. Returns mass properties. Use
    new_part first.
    """
    return await _call(_session.add_lofted_solid, profiles_mm, heights_mm, name)


@tool(domain="parts.create")
async def loft_sketches(sketches: list, name: str = "Loft") -> dict:
    """Loft through 2+ closed sketches of the current part, by name, in order.

    The sketches may lie on any planes (add_plane, then add_sketch on it, or a
    person's sketches), so the loft runs in any direction, unlike
    add_lofted_solid's stack along +Z. Start each sketch at the matching
    corner (its first segment's start) to keep the loft from twisting. Returns
    mass properties.
    """
    return await _call(_session.loft_sketches, sketches, name)

# --- session operations -----------------------------------------------------

def new_part(s) -> dict:
    """Create a new empty part; it becomes the current document."""
    sw = s._ensure()
    template = sw.GetUserPreferenceStringValue(SW_PREF_DEFAULT_TEMPLATE_PART)
    model = None
    if template and os.path.isfile(template):
        model = binding.wrap(sw.NewDocument(template, 0, 0, 0), s._mod.IModelDoc2)
    if model is None:
        # Fallback avoids a "template not found" modal dialog.
        model = binding.wrap(sw.NewPart(), s._mod.IModelDoc2)
    if model is None:
        raise SolidWorksError("Could not create a new part document (template and NewPart both failed).")
    s._model = model
    return {"ok": True, "title": model.GetTitle()}


def add_box(s, width_mm: float, height_mm: float, depth_mm: float,
            name: str = "BlockExtrude") -> dict:
    """Sketch a rectangle on the first plane and extrude it; returns mass props.

    The extrude feature gets the stable name `name` so its depth dimension is
    addressable as 'D1@<name>' (used by set_dimension) regardless of language.
    The sketch is fully defined: `dimensions` names the width, height and
    depth, each changeable with set_dimension.
    """
    model = s._require_model()
    for value, label in ((width_mm, "width"), (height_mm, "height"), (depth_mm, "depth")):
        if value <= 0:
            raise SolidWorksError(f"{label} must be > 0 (got {value}).")

    plane = s._first_ref_plane()
    if plane is None:
        raise SolidWorksError("No reference plane found in the feature tree.")
    if not plane.Select2(False, 0):
        raise SolidWorksError("Could not select the reference plane.")

    w, h = mm_to_m(width_mm), mm_to_m(height_mm)
    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sk.InsertSketch(True)
    try:
        lines = s._draw_polyline(sk, [(0.0, 0.0), (w, 0.0), (w, h), (0.0, h)])
        sketch = s._define_sketch(sk, lines, names={("x", 1): "width", ("y", 2): "height"})
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)  # close the sketch (it stays selected for the extrude)

    result = s._extrude_sketch(depth_mm, name, sketch, "Is the sketch valid?")
    result["depth_dimension"] = result["dimensions"]["depth"]
    return result


def add_extruded_profile(s, points_mm: list, depth_mm: float,
                         name: str = "Extrude", corner_radii_mm=None, rotate_deg: float = 0.0,
                         about_mm: list | None = None, draft_deg: float = 0.0, merge: bool = True) -> dict:
    """Extrude a closed polygon profile into a solid on the first plane.

    points_mm is a list of [x, y] vertices (mm) in the first-plane coordinate
    system (same as add_box); the polygon is auto-closed and extruded by
    depth_mm along the plane normal. Unlocks arbitrary prismatic shapes
    (L-brackets, T-sections, polygons, ...). corner_radii_mm rounds the
    corners with real sketch fillets: one radius for all, or one per vertex
    (0 = sharp). rotate_deg turns the profile counterclockwise about about_mm
    ([x, y], the origin by default) before it is drawn, for parts at an angle
    such as a crank at 150 degrees. draft_deg tapers the walls inwards as
    they rise (negative: outwards), a dimension 'draft'; merge=False keeps the
    result a separate body (see list_bodies, combine_bodies). Returns mass
    properties (volume = polygon area * depth; a right-angled corner of
    radius r loses r^2 (1 - pi/4), a concave one gains it).
    """
    model = s._require_model()
    if depth_mm <= 0:
        raise SolidWorksError(f"depth must be > 0 (got {depth_mm}).")
    if not points_mm:
        raise SolidWorksError("No profile points given.")
    s._check_draft(draft_deg)
    points_mm = s._turned_points(points_mm, rotate_deg, about_mm)

    plane = s._first_ref_plane()
    if plane is None:
        raise SolidWorksError("No reference plane found in the feature tree.")
    if not plane.Select2(False, 0):
        raise SolidWorksError("Could not select the reference plane.")

    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sketch = s._sketch_closed_polygon(sk, points_mm, corner_radii_mm)
    return s._extrude_sketch(depth_mm, name, sketch, "Is the profile closed and not self-intersecting?",
                                draft_deg=draft_deg, merge=merge)


def add_extruded_spline(s, points_mm: list, depth_mm: float,
                        name: str = "Spline") -> dict:
    """Extrude a smooth CLOSED spline through the given points (organic shapes).

    points_mm = [[x, y], ...] in mm: interpolation points the spline passes
    through, on the first plane. The curve is closed (last -> first) and
    extruded depth_mm along the plane normal -- like add_extruded_profile but
    smooth/curved (cams, fillided outlines, free-form bosses). NOTE: a spline's
    enclosed area is not analytic, so the returned volume is the measured truth,
    not a hand-calc. Returns mass properties. Use new_part first.
    """
    model = s._require_model()
    if depth_mm <= 0:
        raise SolidWorksError(f"depth must be > 0 (got {depth_mm}).")
    pts = s._clean_polygon(points_mm)  # >= 3 distinct points

    plane = s._first_ref_plane()
    if plane is None:
        raise SolidWorksError("No reference plane found in the feature tree.")
    if not plane.Select2(False, 0):
        raise SolidWorksError("Could not select the reference plane.")

    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sk.InsertSketch(True)
    try:
        coords = []
        for x, y in pts + [pts[0]]:  # repeat the first point to close the spline
            coords += [mm_to_m(x), mm_to_m(y), 0.0]
        point_data = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, coords)
        spline = sk.CreateSpline2(point_data, False)  # SimulateNaturalEnds=False
        if not spline:
            raise SolidWorksError("Spline sketch failed: CreateSpline2 returned nothing.")
        sketch = s._fix_sketch(sk, [spline])  # its points are the design; nothing to dimension
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)  # close the sketch
    return s._extrude_sketch(depth_mm, name, sketch, "Is the spline closed and not self-intersecting?")


def add_disc(s, diameter_mm: float, thickness_mm: float, name: str = "Disc",
             x_mm: float = 0.0, y_mm: float = 0.0) -> dict:
    """Create a disc / puck / flange: a circle extruded along +Z, centred at (x, y).

    Unlike add_cylinder (revolve, axis Y), the disc's flat faces are +Z/-Z, so
    add_hole and add_circular_pattern compose with it directly -- this is how
    round-flange bolt circles are built. The centre defaults to the origin;
    off it, its x and y are dimensions. Returns mass properties (volume =
    pi * r^2 * thickness).
    """
    model = s._require_model()
    if diameter_mm <= 0 or thickness_mm <= 0:
        raise SolidWorksError("diameter and thickness must be > 0.")

    plane = s._first_ref_plane()
    if plane is None:
        raise SolidWorksError("No reference plane found in the feature tree.")
    if not plane.Select2(False, 0):
        raise SolidWorksError("Could not select the reference plane.")

    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sk.InsertSketch(True)
    try:
        circle = s._draw_circle(sk, mm_to_m(x_mm), mm_to_m(y_mm), mm_to_m(diameter_mm / 2.0))
        sketch = s._define_sketch(sk, circles=[circle], names={("x", 0): "x", ("y", 0): "y"})
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)
    return s._extrude_sketch(thickness_mm, name, sketch, role="thickness")


def add_cylinder(s, diameter_mm: float, height_mm: float, name: str = "Revolve") -> dict:
    """Create a cylinder by revolving a rectangular profile 360 deg about an axis.

    Sketches a radius x height rectangle on the first plane with one edge on
    the revolve axis (a centerline at x=0) and revolves it fully. A single
    centerline is auto-detected as the axis. This proves the revolve path; the
    same plumbing extends to cones / general profiles next. Returns mass
    properties (volume should equal pi * r^2 * h).
    """
    model = s._require_model()
    for value, label in ((diameter_mm, "diameter"), (height_mm, "height")):
        if value <= 0:
            raise SolidWorksError(f"{label} must be > 0 (got {value}).")

    plane = s._first_ref_plane()
    if plane is None:
        raise SolidWorksError("No reference plane found in the feature tree.")
    if not plane.Select2(False, 0):
        raise SolidWorksError("Could not select the reference plane.")

    radius = mm_to_m(diameter_mm / 2.0)
    height = mm_to_m(height_mm)
    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sk.InsertSketch(True)
    try:
        lines = s._draw_polyline(sk, [(0.0, 0.0), (radius, 0.0), (radius, height), (0.0, height)])
        axis = s._draw_centerline(sk, 0.0, 0.0, 0.0, height)  # axis at x=0
        sketch = s._define_sketch(sk, lines + [axis], names={("x", 1): "radius", ("y", 2): "height"})
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)  # exit sketch

    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    revolve = feat_mgr.FeatureRevolve2(
        True, True, False, False,    # SingleDir, IsSolid, IsThin, IsCut
        False, False,                # ReverseDir, BothDirectionUpToSameEntity
        SW_END_COND_BLIND, 0,        # Dir1Type, Dir2Type
        deg_to_rad(360.0), 0.0,      # Dir1Angle (full revolve), Dir2Angle
        False, False, 0.0, 0.0,      # OffsetReverse1/2, OffsetDistance1/2
        0, 0.0, 0.0,                 # ThinType, ThinThickness1/2
        True, True, True,            # Merge, UseFeatScope, UseAutoSelect
    )
    if revolve is None:
        raise SolidWorksError("FeatureRevolve2 failed (None). Is the profile valid?")
    return s._finish_feature(revolve, name, **sketch)


def add_cone(s, bottom_diameter_mm: float, top_diameter_mm: float,
             height_mm: float, name: str = "Revolve") -> dict:
    """Create a cone/frustum by revolving a trapezoidal profile 360 deg.

    top_diameter_mm = 0 gives a full cone. Reuses the add_cylinder revolve
    plumbing (a closed profile + a centerline axis). Returns mass properties
    (volume = pi*h/3 * (rb^2 + rb*rt + rt^2)).
    """
    model = s._require_model()
    if bottom_diameter_mm <= 0 or height_mm <= 0:
        raise SolidWorksError("bottom_diameter and height must be > 0.")
    if top_diameter_mm < 0:
        raise SolidWorksError("top_diameter cannot be negative.")
    if top_diameter_mm >= bottom_diameter_mm:
        raise SolidWorksError("top_diameter must be smaller than bottom_diameter (otherwise use add_cylinder).")

    plane = s._first_ref_plane()
    if plane is None:
        raise SolidWorksError("No reference plane found in the feature tree.")
    if not plane.Select2(False, 0):
        raise SolidWorksError("Could not select the reference plane.")

    rb = mm_to_m(bottom_diameter_mm / 2.0)
    rt = mm_to_m(top_diameter_mm / 2.0)
    h = mm_to_m(height_mm)
    # bottom edge, slant edge, top edge (omitted for a full cone), axis edge
    profile = [(0.0, 0.0), (rb, 0.0), (rt, h), (0.0, h)] if rt > 1e-9 else [(0.0, 0.0), (rb, 0.0), (0.0, h)]
    names = {("x", 1): "bottom_radius", ("y", 2): "height"}
    if rt > 1e-9:
        names[("x", 2)] = "top_radius"
    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sk.InsertSketch(True)
    try:
        lines = s._draw_polyline(sk, profile)
        axis = s._draw_centerline(sk, 0.0, 0.0, 0.0, h)  # revolve axis at x=0
        sketch = s._define_sketch(sk, lines + [axis], names=names)
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)

    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    revolve = feat_mgr.FeatureRevolve2(
        True, True, False, False, False, False,
        SW_END_COND_BLIND, 0, deg_to_rad(360.0), 0.0,
        False, False, 0.0, 0.0, 0, 0.0, 0.0, True, True, True,
    )
    if revolve is None:
        raise SolidWorksError("FeatureRevolve2 failed (None). Is the profile closed?")
    return s._finish_feature(revolve, name, **sketch)


def add_revolved_profile(s, profile_mm: list, angle_deg: float = 360.0,
                         name: str = "Revolve", corner_radii_mm=None, axis_mm=None) -> dict:
    """Revolve a closed profile on the Front plane about an axis in it.

    Without axis_mm: profile_mm = [[r, z], ...] in mm, r the distance from
    the revolve axis (the Y axis), z the position along it. With axis_mm =
    [[x1, y1], [x2, y2]]: profile_mm gives [x, y] points on the Front plane
    and the axis is the line through the two points, at any place and angle
    (a hub turned about its own centre); its ends are dimensions too. The
    polygon is auto-closed and spun `angle_deg` (default 360). Points on the
    axis give a solid like add_cone; a profile away from it gives a ring.
    The profile may not cross the axis. corner_radii_mm rounds corners as for
    add_extruded_profile; corners on the axis cannot be rounded. Returns mass
    properties.
    """
    pts = s._clean_polygon(profile_mm)
    if axis_mm is None:
        if any(r < -1e-9 for r, _ in pts):
            raise SolidWorksError("radius (first coordinate) cannot be negative -- the profile may not cross "
                                  "the axis.")
        z_vals = [z for _, z in pts]
        if max(z_vals) - min(z_vals) < 1e-9:
            raise SolidWorksError("The profile is flat along the axis (one z for every point): give it height.")
        start, end = (0.0, min(z_vals)), (0.0, max(z_vals))
    else:
        start, end = s._revolve_axis(axis_mm)
    offsets = [s._offset_from_line(start, end, p) for p in pts]
    if min(offsets) < -1e-9 and max(offsets) > 1e-9:
        raise SolidWorksError("The profile crosses the axis: put it on one side of the axis line.")
    if all(abs(d) < 1e-9 for d in offsets):
        raise SolidWorksError("The profile lies entirely on the axis.")
    on_axis_points = [abs(d) < 1e-9 for d in offsets]
    lone = [i for i, on in enumerate(on_axis_points)
            if on and not (on_axis_points[i - 1] or on_axis_points[(i + 1) % len(pts)])]
    if lone:
        # the solid would pinch to a point there, which SolidWorks refuses (verified)
        raise SolidWorksError(f"Point(s) {lone} touch the axis on their own: a profile may not meet its axis "
                              "in a single point. Move it off the axis, or lay a whole edge on it.")
    if not 0.0 < angle_deg <= 360.0:
        raise SolidWorksError(f"angle must be in (0, 360] (got {angle_deg}).")
    corners = s._profile_corners(pts, corner_radii_mm)
    on_axis = sorted(i for _, group in corners[1] for i in group if abs(offsets[i]) < 1e-9)
    if on_axis:
        raise SolidWorksError(
            f"Corner(s) {on_axis} lie on the axis and cannot be rounded; round the outer edges instead."
        )
    model = s._require_model()

    plane = s._first_ref_plane()
    if plane is None:
        raise SolidWorksError("No reference plane found in the feature tree.")
    if not plane.Select2(False, 0):
        raise SolidWorksError("Could not select the reference plane.")

    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sk.InsertSketch(True)
    try:
        lines = s._draw_polyline(sk, [(mm_to_m(x), mm_to_m(y)) for x, y in pts])
        axis = s._draw_centerline(sk, *(mm_to_m(c) for c in start), *(mm_to_m(c) for c in end))
        sketch = s._round_corners(sk, lines, corners[1], s._define_sketch(sk, lines + [axis]))
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)

    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    revolve = feat_mgr.FeatureRevolve2(
        True, True, False, False, False, False,
        SW_END_COND_BLIND, 0, deg_to_rad(angle_deg), 0.0,
        False, False, 0.0, 0.0, 0, 0.0, 0.0, True, True, True,
    )
    if revolve is None:
        raise SolidWorksError("FeatureRevolve2 failed (None). Is the profile closed and valid?")
    return s._finish_feature(revolve, name, **sketch)


def _revolve_axis(axis_mm) -> tuple:
    """[[x1, y1], [x2, y2]] -> two distinct (x, y) points (mm); pure, unit-tested."""
    try:
        (x1, y1), (x2, y2) = axis_mm
        start, end = (float(x1), float(y1)), (float(x2), float(y2))
    except (TypeError, ValueError):
        raise SolidWorksError(f"axis_mm needs two points [[x1, y1], [x2, y2]] (got {axis_mm}).") from None
    if math.dist(start, end) < 1e-6:
        raise SolidWorksError("The two axis points coincide: give two points on the axis.")
    return start, end


def _offset_from_line(start, end, point) -> float:
    """Signed distance (mm) of `point` from the line start-end: which side, and how far."""
    dx, dy = end[0] - start[0], end[1] - start[1]
    return (dx * (point[1] - start[1]) - dy * (point[0] - start[0])) / math.hypot(dx, dy)


def _draw_path_on_front(s, model, path_mm, bend_radius_mm) -> tuple:
    """Draw a rounded polyline path on the Front plane.

    Returns (the new sketch's name, its _fix_sketch result). Shared by the
    sweep builders. Pins the sketch to the Front plane (every builder selects
    its plane explicitly), rounds interior corners with bend_radius_mm (see
    _round_polyline), and identifies the just-drawn sketch via a
    ProfileFeature before/after diff. The path is fixed rather than
    dimensioned: it is given as points, and its bends follow from them.
    Drawn with AddToDB, so no automatic relation makes the Fix redundant.
    """
    segs = s._round_polyline(path_mm, bend_radius_mm)
    plane = s._first_ref_plane()
    if plane is None:
        raise SolidWorksError("No reference plane found in the feature tree.")
    if not plane.Select2(False, 0):
        raise SolidWorksError("Could not select the reference plane.")

    before = s._profile_feature_names()
    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sk.InsertSketch(True)
    try:
        drawn = []
        sk.AddToDB = True
        try:
            for s in segs:
                if s[0] == "line":
                    (x1, y1), (x2, y2) = s[1], s[2]
                    seg = sk.CreateLine(mm_to_m(x1), mm_to_m(y1), 0.0, mm_to_m(x2), mm_to_m(y2), 0.0)
                    if not seg:
                        raise SolidWorksError("Could not create a path line.")
                else:
                    _, c, p1, p2, direction = s
                    seg = sk.CreateArc(mm_to_m(c[0]), mm_to_m(c[1]), 0.0,
                                       mm_to_m(p1[0]), mm_to_m(p1[1]), 0.0,
                                       mm_to_m(p2[0]), mm_to_m(p2[1]), 0.0, direction)
                    if seg is None:
                        raise SolidWorksError("Could not create a path arc.")
                drawn.append(seg)
        finally:
            sk.AddToDB = False
        fixed = s._fix_sketch(sk, drawn)
        length = sum(m_to_mm(binding.wrap(segment, s._mod.ISketchSegment).GetLength())
                     for segment in drawn)
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)  # close the path sketch

    new_names = s._profile_feature_names() - before
    if len(new_names) != 1:
        raise SolidWorksError(
            f"Could not identify the path just drawn (expected 1 new sketch, found {len(new_names)})."
        )
    return new_names.pop(), {**fixed, "path_length_mm": round(length, 4)}


def add_swept_pipe(s, path_mm: list, diameter_mm: float,
                   bend_radius_mm: float = 0.0, name: str = "Pipe", smooth: bool = False) -> dict:
    """Sweep a circular profile (pipe/tube/rod) along a 2D or 3D path.

    path_mm = [[x, y], ...] in mm on the Front plane, or [[x, y, z], ...] in
    mm through space: the pipe centreline. A 2D path rounds interior corners
    with bend_radius_mm (required when it turns; a straight 2-point path needs
    none) or, with smooth=True, runs a spline through the points. A 3D path
    is always a smooth spline through its points (bend_radius_mm does not
    apply). diameter_mm is the outer diameter; the round profile is generated
    perpendicular to the path automatically. Returns mass properties
    (volume = pi*(d/2)^2 * path_length) and path_length_mm. Use new_part first.
    """
    model = s._require_model()
    if diameter_mm <= 0:
        raise SolidWorksError(f"diameter must be > 0 (got {diameter_mm}).")
    points = []
    for point in path_mm or ():
        try:
            coords = [float(c) for c in point]
        except (TypeError, ValueError):
            raise SolidWorksError(f"Each path point must be [x, y] or [x, y, z] in mm (got {point!r}).")
        if len(coords) not in (2, 3):
            raise SolidWorksError(f"Each path point must be [x, y] or [x, y, z] in mm (got {point!r}).")
        points.append(coords)
    three_d = bool(points) and len(points[0]) == 3
    if any(len(point) != (3 if three_d else 2) for point in points):
        raise SolidWorksError("Give every path point as [x, y] or every one as [x, y, z], not a mix.")
    if three_d:
        if bend_radius_mm:
            raise SolidWorksError(
                "bend_radius_mm applies to a 2D path; a 3D path is a smooth spline through its "
                "points (add points to steer a bend).")
        path_name, path = s._draw_spline_path_3d(model, points)
    elif smooth:
        path_name, path = s._draw_spline_path_on_front(model, points)
    else:
        path_name, path = s._draw_path_on_front(model, points, bend_radius_mm)
    model.ClearSelection2(True)
    ext = binding.wrap(model.Extension, s._mod.IModelDocExtension)
    if not ext.SelectByID2(path_name, "SKETCH", 0.0, 0.0, 0.0, False, 4, None, 0):  # mark 4 = sweep path
        raise SolidWorksError(f"Could not select the path '{path_name}'.")

    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    pipe = feat_mgr.InsertProtrusionSwept4(
        False,     # Propagate
        False,     # Alignment
        0,         # TwistCtrlOption
        False,     # KeepTangency
        False,     # BAdvancedSmoothing
        0, 0,      # Start/EndMatchingType
        False,     # IsThinBody
        0.0, 0.0, 0,  # Thickness1, Thickness2, ThinType
        0,         # PathAlign
        True,      # Merge
        True,      # UseFeatScope
        True,      # UseAutoSelect
        0.0,       # TwistAngle
        True,      # BMergeSmoothFaces
        True,      # CircularProfile (auto round profile, perpendicular to path)
        mm_to_m(diameter_mm),  # CircularProfileDiameter
        0,         # Direction
    )
    if pipe is None:
        raise SolidWorksError(
            "InsertProtrusionSwept4 failed (None). Is the path valid "
            "(no overlapping bends, radius fits)?"
        )
    return s._finish_feature(pipe, name, **path)


def _draw_spline_path_3d(s, model, path_mm) -> tuple:
    """Draw an open 3D spline through [x, y, z] points (a path through space).
    Returns (the sketch's name, its length)."""
    pts = [tuple(point) for point in path_mm]
    if len(pts) < 2 or len(set(pts)) != len(pts):
        raise SolidWorksError(f"A 3D path needs 2 or more distinct points (got {path_mm}).")
    model.ClearSelection2(True)
    before = {feature.Name for feature in s._iter_features()}
    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sk.Insert3DSketch(True)
    try:
        spline = sk.CreateSpline(win32com.client.VARIANT(
            pythoncom.VT_ARRAY | pythoncom.VT_R8,
            [mm_to_m(c) for point in pts for c in point]))
        if not spline:
            raise SolidWorksError("3D spline path failed: CreateSpline returned nothing.")
        length = m_to_mm(binding.wrap(spline, s._mod.ISketchSegment).GetLength())
    finally:
        model.ClearSelection2(True)
        sk.Insert3DSketch(True)  # close the 3D sketch, also when a point is rejected
    path = next((feature for feature in s._iter_features()
                 if feature.Name not in before
                 and feature.GetTypeName2() in ("3DProfileFeature", "3DSketch")), None)
    if path is None:
        raise SolidWorksError("Could not find the 3D path sketch after drawing it.")
    return path.Name, {"path_length_mm": round(length, 4), "fully_defined": False}


def _draw_spline_path_on_front(s, model, path_mm) -> tuple:
    """Draw an open spline through path_mm on the Front plane, fixed (its
    points are the design). Returns (the sketch's name, its fix result with
    the path's length)."""
    pts = [(float(p[0]), float(p[1])) for p in path_mm]
    if len(pts) < 2 or len({p for p in pts}) != len(pts):
        raise SolidWorksError(f"A smooth path needs 2 or more distinct points (got {path_mm}).")
    plane = s._first_ref_plane()
    if plane is None or not plane.Select2(False, 0):
        raise SolidWorksError("Could not select the Front plane for the path.")
    before = s._profile_feature_names()
    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sk.InsertSketch(True)
    try:
        coords = [mm_to_m(c) for x, y in pts for c in (x, y, 0.0)]
        sk.AddToDB = True
        try:
            spline = sk.CreateSpline2(win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, coords), False)
        finally:
            sk.AddToDB = False
        if not spline:
            raise SolidWorksError("Spline path failed: CreateSpline2 returned nothing.")
        length = m_to_mm(binding.wrap(spline, s._mod.ISketchSegment).GetLength())
        fixed = s._fix_sketch(sk, [spline])
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)
    new_names = s._profile_feature_names() - before
    if len(new_names) != 1:
        raise SolidWorksError(f"Could not identify the path just drawn (found {len(new_names)} new sketches).")
    return new_names.pop(), {**fixed, "path_length_mm": round(length, 4)}


def add_swept_profile(s, profile_mm: list, path_mm: list,
                      bend_radius_mm: float = 0.0, name: str = "Sweep",
                      corner_radii_mm=None) -> dict:
    """Sweep an arbitrary closed PROFILE (cross-section) along a 2D PATH.

    profile_mm = [[u, v], ...] in mm: the closed cross-section, drawn on the
    Right plane (u along world -Z, v along world +Y), centred near the origin.
    path_mm = [[x, y], ...] in mm on the Front plane; it MUST start at the
    origin heading +X (so the profile is perpendicular to the path there).
    Interior path corners are rounded with bend_radius_mm; corner_radii_mm
    rounds the profile's corners as for add_extruded_profile. Volume =
    profile_area * path_length (Pappus). For non-round extrusions along a path
    (rails, gaskets, trim, channels). Returns mass properties. Use new_part first.
    """
    model = s._require_model()
    prof = s._clean_polygon(profile_mm)  # >= 3 distinct points
    corners = s._profile_corners(prof, corner_radii_mm)
    s._require_path_starts_along_x(path_mm)

    right = s._default_plane("right")

    # profile (cross-section) on the Right plane, perpendicular to the +X start
    if not right.Select2(False, 0):
        raise SolidWorksError("Could not select the Right plane.")
    before = s._profile_feature_names()
    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sk.InsertSketch(True)
    try:
        profile = s._draw_defined_polygon(sk, [(mm_to_m(u), mm_to_m(v)) for u, v in prof], corners)
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)
    profile_names = s._profile_feature_names() - before
    if len(profile_names) != 1:
        raise SolidWorksError("Could not identify the profile after drawing it.")
    profile_name = profile_names.pop()

    # path on the Front plane (reuses the rounded-polyline path builder)
    path_name, path = s._draw_path_on_front(model, path_mm, bend_radius_mm)

    model.ClearSelection2(True)
    ext = binding.wrap(model.Extension, s._mod.IModelDocExtension)
    if not ext.SelectByID2(profile_name, "SKETCH", 0.0, 0.0, 0.0, False, 1, None, 0):  # mark 1 = profile
        raise SolidWorksError(f"Could not select the profile '{profile_name}'.")
    if not ext.SelectByID2(path_name, "SKETCH", 0.0, 0.0, 0.0, True, 4, None, 0):  # mark 4 = path
        raise SolidWorksError(f"Could not select the path '{path_name}'.")

    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    sweep = feat_mgr.InsertProtrusionSwept4(
        False,     # Propagate
        False,     # Alignment
        0,         # TwistCtrlOption
        False,     # KeepTangency
        False,     # BAdvancedSmoothing
        0, 0,      # Start/EndMatchingType
        False,     # IsThinBody
        0.0, 0.0, 0,  # Thickness1, Thickness2, ThinType
        0,         # PathAlign
        True,      # Merge
        True,      # UseFeatScope
        True,      # UseAutoSelect
        0.0,       # TwistAngle
        True,      # BMergeSmoothFaces
        False,     # CircularProfile (use the selected profile sketch)
        0.0,       # CircularProfileDiameter
        0,         # Direction
    )
    if sweep is None:
        raise SolidWorksError(
            "InsertProtrusionSwept4 failed (None). Is the profile on the Right plane "
            "and does the path start at the origin along +X?"
        )
    return s._finish_feature(sweep, name, dimensions=profile["dimensions"],
                                fully_defined=profile["fully_defined"] and path["fully_defined"])


def add_lofted_solid(s, profiles_mm: list, heights_mm: list, name: str = "Loft") -> dict:
    """Loft (blend) 2+ closed profiles on parallel planes stacked along +Z.

    profiles_mm: a list of profiles, each a list of [x, y] vertices (mm) in the
    Front-plane coordinate system (same convention as add_extruded_profile),
    or a round section {"center_mm": [x, y], "diameter_mm": d}: thick at the
    knee, thin towards the foot, the centres free to wander. heights_mm: the
    +Z offset (mm) of each profile's plane; same length as profiles_mm,
    strictly increasing, starting at 0. A 2-profile loft is a ruled
    transition; 3+ profiles blend smoothly through the intermediate ones.
    Each profile starts at its first vertex (a round one on +x), so give
    polygons in a consistent vertex order/orientation to avoid a twisted
    blend. Returns mass properties. Use new_part first.
    """
    model = s._require_model()
    if len(profiles_mm) != len(heights_mm):
        raise SolidWorksError("profiles_mm and heights_mm must have the same length.")
    if len(profiles_mm) < 2:
        raise SolidWorksError("A loft needs at least 2 profiles.")
    if heights_mm[0] != 0:
        raise SolidWorksError("heights_mm[0] must be 0 (the first profile sits on the Front plane).")
    for lo, hi in zip(heights_mm, heights_mm[1:]):
        if hi <= lo:
            raise SolidWorksError("heights_mm must be strictly increasing.")
    cleaned = [s._loft_section(p) for p in profiles_mm]  # a circle, or >= 3 distinct points

    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)

    sketch_names = []
    helper_planes = []
    dimensions, fully_defined = {}, True
    for k, (poly, height) in enumerate(zip(cleaned, heights_mm)):
        plane, created = s._plane_at("front", height)
        if created:
            helper_planes.append(plane)
            dimensions[f"profile{k}_height"] = s._first_dimension_name(plane)
        model.ClearSelection2(True)
        if not plane.Select2(False, 0):
            raise SolidWorksError(f"Could not select the plane at z={height}.")
        before = s._profile_feature_names()
        sk.InsertSketch(True)
        try:
            if isinstance(poly, dict):
                (cx, cy), diameter = poly["center_mm"], poly["diameter_mm"]
                circle = s._draw_circle(sk, mm_to_m(cx), mm_to_m(cy), mm_to_m(diameter / 2))
                defined = s._define_sketch(sk, circles=[circle], names={
                    ("x", 0): "x", ("y", 0): "y", ("diameter", 0): "diameter"})
            else:
                defined = s._define_sketch(sk, s._draw_polyline(sk, [(mm_to_m(x), mm_to_m(y)) for x, y in poly]))
        finally:
            model.ClearSelection2(True)
            sk.InsertSketch(True)
        dimensions.update({f"profile{k}_{role}": dim for role, dim in defined["dimensions"].items()})
        fully_defined = fully_defined and defined["fully_defined"]
        new_names = s._profile_feature_names() - before
        if len(new_names) != 1:
            raise SolidWorksError(f"Could not identify the profile at z={height}.")
        sketch_names.append(new_names.pop())

    model.ClearSelection2(True)
    ext = binding.wrap(model.Extension, s._mod.IModelDocExtension)
    for sketch_name, poly, height in zip(sketch_names, cleaned, heights_mm):
        # The pick point is the profile's start point: each on +x of its circle
        # (or each first vertex) keeps the loft from twisting (verified)
        x, y = s._loft_start(poly)
        if not ext.SelectByID2(sketch_name, "SKETCH", mm_to_m(x), mm_to_m(y), mm_to_m(height),
                               True, 1, None, 0):  # mark 1, append
            raise SolidWorksError(f"Could not select profile '{sketch_name}'.")

    loft = feat_mgr.InsertProtrusionBlend(
        False,        # Closed
        False,        # KeepTangency
        False,        # ForceNonRational
        1.0,          # TessToleranceFactor
        0, 0,         # Start/EndMatchingType
        0.0, 0.0,     # Start/EndTangentLength
        False, False, # Start/EndTangentDir
        False,        # IsThinBody
        0.0, 0.0, 0,  # Thickness1, Thickness2, ThinType
        True,         # Merge
        True,         # UseFeatScope
        True,         # UseAutoSelect
    )
    if loft is None:
        raise SolidWorksError(
            "InsertProtrusionBlend failed (None). Are the profiles stacked validly?"
        )
    # The offset planes are construction geometry; hide them so they don't
    # clutter screenshots.
    for plane in helper_planes:
        if plane.Select2(False, 0):
            model.BlankRefGeom()
    model.ClearSelection2(True)
    return s._finish_feature(loft, name, dimensions=dimensions, fully_defined=fully_defined)


def loft_sketches(s, sketches: list, name: str = "Loft") -> dict:
    """Loft through 2+ closed sketches of the part, by name, in order: on
    any planes (add_plane, add_sketch), so a loft runs in any direction.
    Each sketch is picked at its first segment's start (a circle on its
    sketch x axis): start the sketches at matching corners to keep the
    loft from twisting. Their dimensions come back. Returns mass properties."""
    if len(sketches) < 2:
        raise SolidWorksError("A loft needs at least 2 sketches.")
    model = s._require_model()
    s._require_part()
    picks = [(sketch, s._loft_pick_point(sketch)) for sketch in sketches]
    model.ClearSelection2(True)
    ext = binding.wrap(model.Extension, s._mod.IModelDocExtension)
    for sketch, (x, y, z) in picks:
        if not ext.SelectByID2(sketch, "SKETCH", mm_to_m(x), mm_to_m(y), mm_to_m(z), True, 1, None, 0):
            raise SolidWorksError(f"Could not select the sketch '{sketch}'.")
    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    loft = feat_mgr.InsertProtrusionBlend(False, False, False, 1.0, 0, 0, 0.0, 0.0, False, False,
                                          False, 0.0, 0.0, 0, True, True, True)
    model.ClearSelection2(True)
    if loft is None:
        raise SolidWorksError(f"SolidWorks could not loft through {', '.join(sketches)}: is each sketch one "
                              "closed outline, and do they lie apart from each other?")
    dimensions = {f"{d['name']}": d["name"] for s in sketches for d in s._dimension_entries(s._sketch_by_name(s))}
    return s._finish_feature(loft, name, dimensions=dimensions)


def _loft_pick_point(s, name: str) -> list:
    """Where a loft picks the sketch `name`, in model mm: the start of its
    first segment, or a circle's point on the sketch's x axis."""
    sketch = binding.wrap(s._sketch_by_name(name).GetSpecificFeature2(), s._mod.ISketch)
    to_model = binding.wrap(binding.wrap(sketch.ModelToSketchTransform, s._mod.IMathTransform).Inverse(),
                            s._mod.IMathTransform)
    for dispatch in sketch.GetSketchSegments() or ():
        segment = binding.wrap(dispatch, s._mod.ISketchSegment)
        if segment.ConstructionGeometry:
            continue
        if segment.GetType() == SW_SKETCH_LINE:
            start = binding.wrap(binding.wrap(dispatch, s._mod.ISketchLine).GetStartPoint2(), s._mod.ISketchPoint)
            return s._to_model_mm(to_model, start.X, start.Y, start.Z)
        if segment.GetType() == SW_SKETCH_ARC:
            arc = binding.wrap(dispatch, s._mod.ISketchArc)
            if arc.IsCircle():
                centre = binding.wrap(arc.GetCenterPoint2(), s._mod.ISketchPoint)
                return s._to_model_mm(to_model, centre.X + arc.GetRadius(), centre.Y, centre.Z)
            start = binding.wrap(arc.GetStartPoint2(), s._mod.ISketchPoint)
            return s._to_model_mm(to_model, start.X, start.Y, start.Z)
        break
    raise SolidWorksError(f"The sketch '{name}' starts with no line or arc to loft from.")
