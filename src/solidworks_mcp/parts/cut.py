"""Pockets, slots and other cuts."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session
import math
from .. import binding
from ..constants import SW_END_COND_BLIND, SW_END_COND_MID_PLANE, SW_END_COND_THROUGH_ALL, SW_FULLY_CONSTRAINED, SW_SKETCH_ARC, SW_SKETCH_LINE, SW_SLOT_CREATION_LINE, SW_SLOT_LENGTH_CENTER, SW_START_SKETCH_PLANE
from ..errors import SolidWorksError
from ..units import deg_to_rad, mm_to_m


@tool(domain="parts.cut")
async def cut_profile(points_mm: list, depth_mm: float | None = None, name: str = "Cut",
                      corner_radii_mm: float | list | None = None, rotate_deg: float = 0.0,
                      about_mm: list | None = None) -> dict:
    """Cut a polygonal pocket/slot from the +Z face: points_mm = [[x,y], ...] in mm.

    Auto-closed polygon, cut blind by depth_mm or all the way through when depth_mm
    is omitted. For pockets, slots, cutouts. corner_radii_mm rounds the corners
    and rotate_deg turns the profile about about_mm, as for add_extruded_profile
    (notches at +/-60 degrees around a pivot). Returns mass properties.
    """
    return await _call(_session.cut_profile, points_mm, depth_mm, name, corner_radii_mm, rotate_deg, about_mm)


@tool(domain="parts.cut")
async def cut_profile_on_face(points_mm: list, face: str,
                             depth_mm: float | None = None, name: str = "Cut",
                             corner_radii_mm: float | list | None = None) -> dict:
    """Cut a polygon pocket/slot on ANY planar face: points_mm = [[x,y,z], ...] in mm.

    The 3D points must lie on one face facing `face` ("+x"/"-x"/...), which is
    found through them; cut blind by depth_mm or through when omitted. For side
    pockets/cutouts. corner_radii_mm rounds the corners as for
    add_extruded_profile. Returns mass properties.
    """
    return await _call(_session.cut_profile_on_face, points_mm, face, depth_mm, name, corner_radii_mm)


@tool(domain="parts.cut")
async def cut_offset_pocket(face: str, x_mm: float, y_mm: float, z_mm: float, rim_mm: float,
                            depth_mm: float | None = None, name: str = "Pocket") -> dict:
    """Pocket a planar face, leaving a rim rim_mm wide along its outline.

    The recessed web of an I-beam that follows a curved link, a tray, or a frame
    (depth_mm omitted: through all). The face is the one facing `face`
    ('+z', ...) through the point (x, y, z). The rim follows the outline, arcs
    and splines included; holes in the face stay holes. rim and depth come back
    as dimensions, and the pocket follows the outline when it changes. Returns
    mass properties.
    """
    return await _call(_session.cut_offset_pocket, face, x_mm, y_mm, z_mm, rim_mm, depth_mm, name)


@tool(domain="parts.cut")
async def cut_slot(length_mm: float, width_mm: float, x_mm: float, y_mm: float,
                   angle_deg: float = 0.0, depth_mm: float | None = None,
                   name: str = "Slot") -> dict:
    """Cut a straight slotted hole (obround) on the +Z face.

    Centred at (x_mm, y_mm); length_mm is centre-to-centre of the rounded ends,
    width_mm the slot width, angle_deg its orientation in the +Z plane (0 = +X).
    Cut blind by depth_mm or through when omitted. Returns mass properties.
    """
    return await _call(_session.cut_slot, length_mm, width_mm, x_mm, y_mm,
                       angle_deg, depth_mm, name)


@tool(domain="parts.cut")
async def add_extruded_slot(start_mm: list, end_mm: list, width_mm: float, depth_mm: float,
                            name: str = "Slot") -> dict:
    """Extrude a stadium (rounded tab, lug or link) from point start_mm to end_mm ([x, y] mm).

    The half-round ends are centred on the two points themselves; width_mm is
    the tab's width, depth_mm the extrusion along +Z. Volume = (width * length
    + pi * (width/2)^2) * depth. Returns mass properties.
    """
    return await _call(_session.add_extruded_slot, start_mm, end_mm, width_mm, depth_mm, name)

# --- session operations -----------------------------------------------------

def cut_profile(s, points_mm: list, depth_mm: float | None = None,
                name: str = "Cut", corner_radii_mm=None, rotate_deg: float = 0.0,
                about_mm: list | None = None) -> dict:
    """Cut a polygonal pocket/slot from the +Z face, blind or through.

    points_mm is a list of [x, y] vertices (mm) in add_box coordinates. The
    polygon is auto-closed and cut into the part: blind by depth_mm, or all
    the way through when depth_mm is None. corner_radii_mm rounds the
    corners as for add_extruded_profile; rotate_deg turns the profile about
    about_mm first, as there. Returns mass properties.
    """
    model = s._require_model()
    if not points_mm:
        raise SolidWorksError("No profile points given.")
    points_mm = s._turned_points(points_mm, rotate_deg, about_mm)
    if depth_mm is not None and depth_mm <= 0:
        raise SolidWorksError(f"depth must be > 0 (got {depth_mm}).")

    body = s._solid_body()
    s._select_planar_face(body, (0.0, 0.0, 1.0), "+Z")
    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sketch = s._sketch_closed_polygon(sk, points_mm, corner_radii_mm)

    if depth_mm is None:
        t1, d1 = SW_END_COND_THROUGH_ALL, 0.0
    else:
        t1, d1 = SW_END_COND_BLIND, mm_to_m(depth_mm)

    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    cut = feat_mgr.FeatureCut4(
        True, False, False, t1, 0, d1, 0.0,
        False, False, False, False, 0.0, 0.0,
        False, False, False, False, False,
        True, True, False, False, False,
        SW_START_SKETCH_PLANE, 0.0, False, False,
    )
    if cut is None:
        raise SolidWorksError("FeatureCut4 failed (None). Is the profile on the +Z face?")
    return s._with_depth(s._finish_feature(cut, name, **sketch), depth_mm)


def cut_profile_on_face(s, points_mm: list, face: str,
                        depth_mm: float | None = None, name: str = "Cut",
                        corner_radii_mm=None) -> dict:
    """Cut a polygon pocket/slot on ANY planar face, blind or through.

    points_mm is a list of 3D [x, y, z] vertices (mm) that lie on one face
    facing `face` ('+x'/'-x'/...): the face through them is used, as for
    add_hole_on_face. Each is mapped into the face-sketch via the
    model->sketch transform. The polygon is auto-closed; cut blind by depth_mm
    or through when depth_mm is None. corner_radii_mm rounds the corners as
    for add_extruded_profile. Returns mass properties.
    """
    model = s._require_model()
    if depth_mm is not None and depth_mm <= 0:
        raise SolidWorksError(f"depth must be > 0 (got {depth_mm}).")
    defined = s._sketch_polygon_on_face(face, points_mm, corner_radii_mm)

    if depth_mm is None:
        t1, d1 = SW_END_COND_THROUGH_ALL, 0.0
    else:
        t1, d1 = SW_END_COND_BLIND, mm_to_m(depth_mm)

    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    cut = feat_mgr.FeatureCut4(
        True, False, False, t1, 0, d1, 0.0,
        False, False, False, False, 0.0, 0.0,
        False, False, False, False, False,
        True, True, False, False, False,
        SW_START_SKETCH_PLANE, 0.0, False, False,
    )
    if cut is None:
        raise SolidWorksError(f"FeatureCut4 failed (None). Are the points on the {face} face?")
    return s._with_depth(s._finish_feature(cut, name, **defined), depth_mm)


def cut_offset_pocket(s, face: str, x_mm: float, y_mm: float, z_mm: float, rim_mm: float,
                      depth_mm: float | None = None, name: str = "Pocket") -> dict:
    """Pocket a planar face, leaving a rim rim_mm wide along its outline.

    The recessed web of an I-beam that follows a curved link, a tray, or a
    frame (depth_mm None: through all). The face is the one facing `face`
    through (x, y, z), as for the *_on_face tools. The rim follows the
    outline, arcs and splines included; holes in the face stay holes. The
    pocket's edge is the outline offset inwards, tied to it, so rim and
    depth are dimensions and the pocket follows the outline when it changes.
    """
    if rim_mm <= 0:
        raise SolidWorksError(f"rim must be > 0 (got {rim_mm}).")
    if depth_mm is not None and depth_mm <= 0:
        raise SolidWorksError(f"depth must be > 0 (got {depth_mm}).")
    model = s._require_model()
    normal, side = s._parse_face_selector(face, default_side=None)
    target = s._select_face_through(s._solid_body(), normal, side, (x_mm, y_mm, z_mm), face)
    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sketch = s._open_face_sketch(sk, face)
    try:
        fully_defined = s._offset_outline(sketch, target, rim_mm, face)
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)
    dimensions = {"rim": s._rename_first_dimension(s._history()[-1], "rim")}
    model.ClearSelection2(True)
    if not s._history()[-1].Select2(False, 0):
        raise SolidWorksError("Could not select the pocket's sketch.")
    t1, d1 = (SW_END_COND_THROUGH_ALL, 0.0) if depth_mm is None else (SW_END_COND_BLIND, mm_to_m(depth_mm))
    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    cut = feat_mgr.FeatureCut4(
        True, False, False, t1, 0, d1, 0.0,
        False, False, False, False, 0.0, 0.0,
        False, False, False, False, False,
        True, True, False, False, False,
        SW_START_SKETCH_PLANE, 0.0, False, False,
    )
    if cut is None:
        raise SolidWorksError(f"FeatureCut4 failed (None) for the pocket in the {face} face.")
    return s._with_depth(s._finish_feature(cut, name, dimensions=dimensions, fully_defined=fully_defined),
                            depth_mm)


def _offset_outline(s, sketch, face, offset_mm: float, label: str) -> bool:
    """Draw the face's outer loop offset offset_mm inwards in the open sketch
    (Offset Entities: tied to the edges by one dimension); whether the
    sketch is then fully defined."""
    loops = [binding.wrap(loop, s._mod.ILoop2) for loop in binding.wrap(face, s._mod.IFace2).GetLoops() or ()]
    outer = next((loop for loop in loops if loop.IsOuter()), None)
    if outer is None:
        raise SolidWorksError(f"The {label} face has no outer loop.")
    s._model.ClearSelection2(True)
    for edge in outer.GetEdges() or ():
        if not binding.wrap(edge, s._mod.IEntity).Select4(True, None):
            raise SolidWorksError(f"Could not select the outline of the {label} face.")
    # a negative offset runs inwards from a face's outer loop (verified)
    if not s._model.SketchOffsetEntities2(-mm_to_m(offset_mm), False, True):
        raise SolidWorksError(f"SolidWorks could not offset the {label} face's outline by {offset_mm:g} mm: "
                              "is the rim wider than half the face?")
    return sketch.GetConstrainedStatus() == SW_FULLY_CONSTRAINED


def _rename_first_dimension(s, feature, role: str) -> str:
    """Give the feature's first dimension the name `role`; returns the name
    set_dimension takes, e.g. 'rim@Sketch2'."""
    display = binding.wrap(feature.GetFirstDisplayDimension(), s._mod.IDisplayDimension)
    if display is None:
        raise SolidWorksError(f"'{feature.Name}' has no dimension to name '{role}'.")
    dim = binding.wrap(display.GetDimension2(0), s._mod.IDimension)
    dim.Name = role
    return dim.GetNameForSelection()


def cut_profile_through_plane(s, points_mm: list, plane: str,
                              depth_mm: float | None = None, name: str = "Cut",
                              corner_radii_mm=None, keep_inside: bool = False) -> dict:
    """Cut a polygon sketched on a reference plane, symmetric about it.

    plane: 'front' (z = 0), 'top' (y = 0), 'right' (x = 0) or the name of
    another plane in the part (e.g. 'Plane1'). points_mm are 3D [x, y, z]
    vertices ON that plane (e.g. x = 0 for 'right'), or all [u, v] in the
    plane's own frame. The cut runs
    through all in both directions (depth_mm None), or depth_mm in total,
    centred on the plane. For shapes seen from the side: wedges, windows and
    recesses symmetric about the plane. corner_radii_mm rounds the corners
    as for add_extruded_profile. keep_inside=True cuts away everything
    OUTSIDE the profile instead (through all): the part becomes what it has
    in common with the profile seen from that side, so a front view
    extruded and a side view cut this way give a 3D shape. Returns mass
    properties.
    """
    if depth_mm is not None and depth_mm <= 0:
        raise SolidWorksError(f"depth must be > 0 (got {depth_mm}).")
    if keep_inside and depth_mm is not None:
        raise SolidWorksError("keep_inside cuts through all: leave depth_mm out.")
    if not points_mm:
        raise SolidWorksError("No profile points given.")
    in_plane = s._plane_point_size(points_mm) == 2
    model = s._require_model()
    corners = s._profile_corners(points_mm, corner_radii_mm)

    ref, label = s._named_plane(plane)
    model.ClearSelection2(True)
    if not ref.Select2(False, 0):
        raise SolidWorksError(f"Could not select the {label}.")
    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sketch = s._open_face_sketch(sk, label)
    try:
        if in_plane and str(plane).lower() in ("front", "top", "right"):
            # [u, v] on a default plane are model coordinates in that plane:
            # front (x, y), top (x, z), right (y, z). The sketch's own frame
            # may run v the other way (the Top plane's v is -Z), so map the
            # model point instead of taking [u, v] as the sketch's (u, v).
            key = str(plane).lower()
            model_points = ([[u, v, 0.0] for u, v in points_mm] if key == "front" else
                            [[u, 0.0, v] for u, v in points_mm] if key == "top" else
                            [[0.0, u, v] for u, v in points_mm])
            uv_m = [s._model_to_sketch_uv(sketch, *(mm_to_m(c) for c in point), label)
                    for point in model_points]
        else:
            uv_m = s._plane_points_uv(sketch, points_mm, in_plane, label)
        defined = s._draw_defined_polygon(sk, s._clean_polygon(uv_m), corners)
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)  # close the sketch, also when a point is rejected

    if depth_mm is None:
        single, t1, t2, d1 = False, SW_END_COND_THROUGH_ALL, SW_END_COND_THROUGH_ALL, 0.0
    else:
        single, t1, t2, d1 = True, SW_END_COND_MID_PLANE, 0, mm_to_m(depth_mm)
    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    cut = feat_mgr.FeatureCut4(
        single, bool(keep_inside), False, t1, t2, d1, 0.0,  # Flip: cut away the outside
        False, False, False, False, 0.0, 0.0,
        False, False, False, False, False,
        True, True, False, False, False,
        SW_START_SKETCH_PLANE, 0.0, False, False,
    )
    if cut is None:
        raise SolidWorksError(
            f"FeatureCut4 failed (None). Does the profile on the {label} cross the part?"
        )
    return s._with_depth(s._finish_feature(cut, name, **defined), depth_mm)


def _define_slot(s, sk) -> dict:
    """Define an open straight-slot sketch by its end-arc centres and width.

    Only the construction centreline and one end arc get constraints: the
    slot's own relations tie its straight edges and other arc to them.
    """
    sketch = binding.wrap(sk.ActiveSketch, s._mod.ISketch)
    segments = [binding.wrap(s, s._mod.ISketchSegment) for s in (sketch.GetSketchSegments() or ())]
    centreline = next((s for s in segments if s.GetType() == SW_SKETCH_LINE and s.ConstructionGeometry), None)
    arc = next((s for s in segments if s.GetType() == SW_SKETCH_ARC), None)
    if centreline is None or arc is None:
        raise SolidWorksError("The slot sketch has no centreline or end arc to dimension.")
    names = {("x", 0): "end1_x", ("y", 0): "end1_y", ("x", 1): "end2_x", ("y", 1): "end2_y",
             ("diameter", 0): "width"}
    return s._define_sketch(sk, [centreline], [arc], names=names)


def _sketch_slot(s, sk, c1, c2, width_mm: float) -> dict:
    """Draw a straight slot in the open sketch between end-arc centres c1 and
    c2 ([x, y] mm) and define it; returns the _define_slot result."""
    dx, dy = c2[0] - c1[0], c2[1] - c1[1]
    length = math.hypot(dx, dy)
    if length < 1e-9:
        raise SolidWorksError("The slot's two ends coincide; give two different points.")
    px, py = -dy / length, dx / length  # perpendicular: CreateSketchSlot takes a point on a side
    edge = ((c1[0] + c2[0]) / 2 + width_mm / 2 * px, (c1[1] + c2[1]) / 2 + width_mm / 2 * py)
    seg = sk.CreateSketchSlot(
        SW_SLOT_CREATION_LINE, SW_SLOT_LENGTH_CENTER, mm_to_m(width_mm),
        mm_to_m(c1[0]), mm_to_m(c1[1]), 0.0,
        mm_to_m(c2[0]), mm_to_m(c2[1]), 0.0,
        mm_to_m(edge[0]), mm_to_m(edge[1]), 0.0,
        1, False,
    )
    if not seg:
        raise SolidWorksError("Slot sketch failed: CreateSketchSlot returned nothing.")
    return s._define_slot(sk)


def add_extruded_slot(s, start_mm: list, end_mm: list, width_mm: float, depth_mm: float,
                      name: str = "Slot") -> dict:
    """Extrude a stadium on the first plane: half circles of diameter width_mm
    centred on start_mm and end_mm ([x, y] mm), joined by straight sides.

    A rounded tab, lug or link between two points, with the points themselves
    as the arc centres (end1_x ... end2_y and width are its dimensions).
    Volume = (width * length + pi * (width / 2)^2) * depth.
    """
    model = s._require_model()
    if width_mm <= 0 or depth_mm <= 0:
        raise SolidWorksError(f"width and depth must be > 0 (got {width_mm}, {depth_mm}).")
    plane = s._first_ref_plane()
    if plane is None or not plane.Select2(False, 0):
        raise SolidWorksError("Could not select the Front plane.")
    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sk.InsertSketch(True)
    try:
        sketch = s._sketch_slot(sk, (float(start_mm[0]), float(start_mm[1])),
                                   (float(end_mm[0]), float(end_mm[1])), width_mm)
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)
    return s._extrude_sketch(depth_mm, name, sketch, "Is the slot valid?")


def cut_slot(s, length_mm: float, width_mm: float, x_mm: float, y_mm: float,
             angle_deg: float = 0.0, depth_mm: float | None = None, name: str = "Slot") -> dict:
    """Cut a straight slotted hole (obround) on the +Z face, blind or through.

    Centred at (x_mm, y_mm); length_mm is centre-to-centre of the end arcs,
    width_mm the slot width, angle_deg the orientation in the +Z plane. Cut
    blind by depth_mm or through (None). Returns mass properties.
    """
    model = s._require_model()
    if length_mm <= 0 or width_mm <= 0:
        raise SolidWorksError("length and width must be > 0.")

    rad = deg_to_rad(angle_deg)
    ax, ay = math.cos(rad), math.sin(rad)      # slot axis direction
    half = length_mm / 2.0
    c1 = (x_mm - half * ax, y_mm - half * ay)
    c2 = (x_mm + half * ax, y_mm + half * ay)

    body = s._solid_body()
    s._select_planar_face(body, (0.0, 0.0, 1.0), "+Z")
    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sk.InsertSketch(True)
    try:
        sketch = s._sketch_slot(sk, c1, c2, width_mm)
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)

    if depth_mm is None:
        t1, d1 = SW_END_COND_THROUGH_ALL, 0.0
    else:
        if depth_mm <= 0:
            raise SolidWorksError(f"depth must be > 0 (got {depth_mm}).")
        t1, d1 = SW_END_COND_BLIND, mm_to_m(depth_mm)

    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    cut = feat_mgr.FeatureCut4(
        True, False, False, t1, 0, d1, 0.0,
        False, False, False, False, 0.0, 0.0,
        False, False, False, False, False,
        True, True, False, False, False,
        SW_START_SKETCH_PLANE, 0.0, False, False,
    )
    if cut is None:
        raise SolidWorksError("FeatureCut4 failed (None). Does the slot fit on the +Z face?")
    return s._with_depth(s._finish_feature(cut, name, **sketch), depth_mm)
