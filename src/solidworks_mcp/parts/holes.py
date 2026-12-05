"""Holes, bosses, threads, ribs and text."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session
import math
import re
try:
    import pythoncom
    import win32com.client
    import win32gui
except ImportError:  # off Windows the server still lists its tools
    pythoncom = win32com = win32gui = None
from .. import binding
from ..constants import SCREW_FITS, SW_END_COND_BLIND, SW_END_COND_THROUGH_ALL, SW_FM_SWEEP_THREAD, SW_SEL_FACES, SW_START_SKETCH_PLANE, SW_TEXT_JUSTIFY_LEFT, SW_THREAD_END_BLIND, SW_THREAD_METHOD_CUT, SW_WZD_STANDARD_ISO, THREAD_PROFILE_EXTERNAL, THREAD_PROFILE_INTERNAL
from ..errors import SolidWorksError
from ..units import m_to_mm, mm_to_m


@tool(domain="parts.holes")
async def add_thread(size: str, x_mm: float, y_mm: float, z_mm: float, length_mm: float,
                     internal: bool = False, name: str = "Thread") -> dict:
    """Cut a real, printable ISO metric thread (SolidWorks' own Thread feature).

    size: e.g. 'M10x1.5', 'M3x0.5', 'M10x1.0' -- checked against SolidWorks'
    thread profiles. (x_mm, y_mm, z_mm) = centre of the circular edge where the
    thread starts: the end face of a rod, or the mouth of a hole (internal=True).
    It runs length_mm into the material, right-handed. External: the rod must
    have the nominal diameter (M10 -> Ø10). Internal: drill the ISO basic minor
    diameter first, D - 1.0825*P (M10x1.5 -> Ø8.376). Returns mass properties
    and the thread's size, pitch and diameters.
    """
    return await _call(_session.add_thread, size, x_mm, y_mm, z_mm, length_mm, internal, name)


@tool(domain="parts.holes")
async def add_rib(start_mm: list, end_mm: list, toward_mm: list, thickness_mm: float,
                  z_mm: float, name: str = "Rib") -> dict:
    """Add a straight stiffening rib / gusset in a plane parallel to the Front plane.

    start_mm/end_mm = [x, y] ends of the rib's free edge (add_extruded_profile
    coordinates); the plane sits at height z_mm. The rib grows toward toward_mm
    (any [x, y] point on the side to fill, e.g. the inner corner of an L-bracket)
    until it meets the part, thickness_mm thick, centred on the plane. Returns mass
    properties: a triangular gusset with legs a and b adds a*b/2 * thickness.
    """
    return await _call(_session.add_rib, start_mm, end_mm, toward_mm, thickness_mm, z_mm, name)


@tool(domain="parts.holes")
async def add_hole(diameter_mm: float, x_mm: float, y_mm: float, name: str = "Hole") -> dict:
    """Cut a circular through-hole at (x_mm, y_mm), through the part's depth axis.

    The hole runs straight through the thickness (the add_box extrude direction),
    perpendicular to the width x height profile face. Coordinates share add_box's
    system (the centre of a 40x20 profile is x=20, y=10). Returns mass properties.
    """
    return await _call(_session.add_hole, diameter_mm, x_mm, y_mm, name)


@tool(domain="parts.holes")
async def add_counterbore_hole(clearance_diameter_mm: float, cbore_diameter_mm: float,
                               cbore_depth_mm: float, x_mm: float, y_mm: float,
                               name: str = "Counterbore") -> dict:
    """Cut a counterbored screw hole on the +Z face at (x_mm, y_mm).

    A clearance shank through the thickness plus a larger coaxial flat-bottom
    pocket of cbore_depth_mm from the top — so a cap-head screw or heat-set insert
    sits flush/recessed (common for 3D-printed parts). cbore_diameter must exceed
    clearance_diameter. Coordinates share add_box's system. Returns mass properties.
    """
    return await _call(_session.add_counterbore_hole, clearance_diameter_mm,
                       cbore_diameter_mm, cbore_depth_mm, x_mm, y_mm, name)


@tool(domain="parts.holes")
async def add_hole_on_face(diameter_mm: float, face: str, x_mm: float, y_mm: float, z_mm: float,
                           depth_mm: float | None = None, name: str = "Hole", from_edges: bool = False) -> dict:
    """Drill a round hole on ANY planar face, centred at 3D point (x, y, z) mm.

    face is "+x"/"-x"/"+y"/"-y"/"+z"/"-z": the face facing that way through the
    point is drilled, so a pocket floor or a step works too. Through all, or
    depth_mm deep (blind: heat-set inserts, screw pilots). Returns mass
    properties and `dimensions` (diameter, x, y, depth). from_edges=True
    measures x and y from the face's nearest straight edges instead of the
    origin, so the hole keeps its distance to them when the part changes
    (`measured_from` names the edges): use it where the design means it.
    """
    return await _call(_session.add_hole_on_face, diameter_mm, face, x_mm, y_mm, z_mm, depth_mm, name, from_edges)


@tool(domain="parts.holes")
async def add_hole_wizard(kind: str, size: str, face: str, x_mm: float, y_mm: float, z_mm: float,
                          depth_mm: float | None = None, fit: str = "normal", thread: str = "cosmetic",
                          name: str | None = None) -> dict:
    """An ISO hole from SolidWorks' Hole Wizard, sized by its standard tables.

    kind: 'clearance' (ISO 273), 'counterbore' (socket head cap screw),
    'countersink' (socket countersunk screw) or 'tapped'; size e.g. 'M3'.
    Centred at (x, y, z) mm on the face through that point; through all, or
    depth_mm deep. fit: 'close' / 'normal' / 'loose'. For tapped holes
    thread='modeled' cuts a real, printable ISO thread instead of SolidWorks'
    cosmetic one. Returns the standard's sizes in `hole` and mass properties.
    """
    return await _call(_session.add_hole_wizard, kind, size, face, x_mm, y_mm, z_mm,
                       depth_mm, fit, thread, name)


@tool(domain="parts.holes")
async def add_boss_on_face(diameter_mm: float, face: str, x_mm: float, y_mm: float, z_mm: float,
                           height_mm: float, name: str = "Boss", from_edges: bool = False) -> dict:
    """Grow a round boss (standoff, peg) height_mm out of ANY planar face, centred at (x, y, z) mm.

    The face is found as for add_hole_on_face. For a PCB standoff, add a blind
    hole in its top. from_edges works as for add_hole_on_face. Returns mass
    properties and `dimensions`.
    """
    return await _call(_session.add_boss_on_face, diameter_mm, face, x_mm, y_mm, z_mm, height_mm, name,
                       from_edges)


@tool(domain="parts.holes")
async def add_extruded_profile_on_face(points_mm: list, face: str, depth_mm: float,
                                       name: str = "Boss", corner_radii_mm: float | list | None = None) -> dict:
    """Grow a polygon boss depth_mm out of ANY planar face: points_mm = [[x,y,z], ...] in mm.

    The 3D points lie on the face (found as for add_hole_on_face). For pads,
    ledges and mounting blocks on an existing part. corner_radii_mm rounds the
    corners as for add_extruded_profile. Returns mass properties.
    """
    return await _call(_session.add_extruded_profile_on_face, points_mm, face, depth_mm, name, corner_radii_mm)


@tool(domain="parts.holes")
async def add_text_on_face(text: str, face: str, x_mm: float, y_mm: float, z_mm: float,
                           height_mm: float, depth_mm: float, emboss: bool = False,
                           font: str | None = None, name: str = "Text") -> dict:
    """Engrave text into ANY planar face, or emboss it with emboss=True (labels, version numbers).

    (x, y, z) is the text's lower-left corner on the face; the text runs along
    the face sketch's horizontal axis: upright along +x on the top (+z) and
    front (-y) faces, turned on the others (vertical on +/-x, upside down on
    +y), so put labels on the top or front. height_mm is the
    character height, depth_mm the engraving depth or embossing height. The
    position is two dimensions ('x', 'y'); font must be installed (default:
    SolidWorks' own). Returns text_area_mm2, since letters have no hand calculation.
    """
    return await _call(_session.add_text_on_face, text, face, x_mm, y_mm, z_mm,
                       height_mm, depth_mm, emboss, font, name)

# --- session operations -----------------------------------------------------

def add_rib(s, start_mm: list, end_mm: list, toward_mm: list, thickness_mm: float,
            z_mm: float, name: str = "Rib") -> dict:
    """Add a straight rib (gusset) in a plane parallel to the Front plane at z_mm.

    The rib's free edge runs start_mm -> end_mm ([x, y], the same Front-plane
    coordinates as add_extruded_profile). SolidWorks grows it toward toward_mm
    (any point on the side to fill, e.g. an L-bracket's inner corner) until it
    meets the part, thickness_mm thick and centred on the plane. Returns mass
    properties: a triangular gusset with legs a and b adds a*b/2 * thickness.
    """
    model = s._require_model()
    if thickness_mm <= 0:
        raise SolidWorksError(f"thickness_mm must be > 0 (got {thickness_mm}).")
    if z_mm < 0:
        raise SolidWorksError(f"z_mm must be >= 0 (got {z_mm}); planes are offset from the Front plane toward +Z.")
    reverse = s._rib_material_reversed(start_mm, end_mm, toward_mm)

    plane, created = s._plane_at("front", z_mm)
    helper_plane = plane if created else None
    model.ClearSelection2(True)
    if not plane.Select2(False, 0):
        raise SolidWorksError(f"Could not select the plane at z={z_mm}.")
    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    try:
        sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
        sk.InsertSketch(True)
        try:
            line = s._draw_polyline(sk, [(mm_to_m(start_mm[0]), mm_to_m(start_mm[1])),
                                            (mm_to_m(end_mm[0]), mm_to_m(end_mm[1]))], closed=False)
            sketch = s._define_sketch(sk, line)
        finally:
            model.ClearSelection2(True)
            sk.InsertSketch(True)  # close the sketch; it stays selected for the rib
        before = {f.Name for f in s._iter_features()}
        # InsertRib returns nothing, so the new feature is taken from the tree.
        feat_mgr.InsertRib(True, False, mm_to_m(thickness_mm), 0, reverse,
                           False, False, 0.0, False, False)
        rib = next((f for f in s._iter_features()
                    if f.Name not in before and f.GetTypeName2() == "Rib"), None)
    finally:
        if helper_plane is not None and helper_plane.Select2(False, 0):
            model.BlankRefGeom()  # construction geometry; keep screenshots clean
        model.ClearSelection2(True)
    if rib is None:
        raise SolidWorksError(
            "Rib not created: on the toward_mm side the rib meets no material. "
            "Pick toward_mm on the side where the part is (e.g. the inner corner)."
        )
    return s._finish_feature(rib, name, **sketch)


def _cut_circle_on_z(s, model, diameter_mm: float, x_mm: float, y_mm: float,
                     through: bool, depth_mm: float = 0.0):
    """Cut one circle on the +Z face -- through-all or blind to depth_mm.

    Returns (the sketch's _define_sketch result, the raw FeatureCut4 feature
    or None on failure) so callers attach their own error message. Shared
    by add_hole and add_counterbore_hole; sketching on the selected +Z face is
    what makes the cut direction unambiguous. (x_mm, y_mm) are in add_box
    coordinates.
    """
    body = s._solid_body()
    s._select_planar_face(body, (0.0, 0.0, 1.0), "+Z")
    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sk.InsertSketch(True)  # the sketch is created on the selected face
    try:
        circle = s._draw_circle(sk, mm_to_m(x_mm), mm_to_m(y_mm), mm_to_m(diameter_mm / 2.0))
        sketch = s._define_sketch(sk, circles=[circle], names={("x", 0): "x", ("y", 0): "y"})
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)  # close the sketch

    t1 = SW_END_COND_THROUGH_ALL if through else SW_END_COND_BLIND
    d1 = 0.0 if through else mm_to_m(depth_mm)
    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    return sketch, feat_mgr.FeatureCut4(
        True, False, False,                # Sd, Flip, Dir
        t1, 0,                             # T1 (end condition), T2
        d1, 0.0,                           # D1 (depth, 0 for through-all), D2
        False, False,                      # Dchk1, Dchk2
        False, False,                      # Ddir1, Ddir2
        0.0, 0.0,                          # Dang1, Dang2
        False, False,                      # OffsetReverse1, OffsetReverse2
        False, False,                      # TranslateSurface1, TranslateSurface2
        False,                             # NormalCut
        True,                              # UseFeatScope
        True,                              # UseAutoSelect
        False,                             # AssemblyFeatureScope
        False,                             # AutoSelectComponents
        False,                             # PropagateFeatureToParts
        SW_START_SKETCH_PLANE,             # T0 (start condition)
        0.0,                               # StartOffset
        False,                             # FlipStartOffset
        False,                             # OptimizeGeometry
    )


def add_hole(s, diameter_mm: float, x_mm: float, y_mm: float,
             name: str = "Hole") -> dict:
    """Cut a circular through-hole at (x, y), straight through the depth axis.

    Selects the +Z face (the face parallel to add_box's width x height
    profile) and cuts through all material to the opposite face -- i.e. a hole
    through a plate's thickness, along the extrude direction. (x_mm, y_mm) are
    in add_box's coordinate system, so the centre of a 40x20 profile is x=20,
    y=10. Returns the resulting mass properties.
    """
    model = s._require_model()
    if diameter_mm <= 0:
        raise SolidWorksError(f"diameter must be > 0 (got {diameter_mm}).")
    sketch, cut = s._cut_circle_on_z(model, diameter_mm, x_mm, y_mm, through=True)
    if cut is None:
        raise SolidWorksError(
            "FeatureCut4 failed (None). Is (x, y) inside the part's material?"
        )
    return s._finish_feature(cut, name, **sketch)


def add_counterbore_hole(s, clearance_diameter_mm: float, cbore_diameter_mm: float,
                         cbore_depth_mm: float, x_mm: float, y_mm: float,
                         name: str = "Counterbore") -> dict:
    """Cut a counterbored screw hole on the +Z face at (x, y).

    A clearance shank cut THROUGH_ALL, plus a larger coaxial flat-bottom pocket
    cut BLIND to cbore_depth_mm from +Z -- so a cap-head screw (or heat-set
    insert) sits flush/recessed. Volume removed =
    pi*r_clear^2*thickness + pi*(R_cbore^2 - r_clear^2)*cbore_depth.
    Returns mass properties. Use after building a plate (e.g. add_box).
    """
    model = s._require_model()
    if clearance_diameter_mm <= 0 or cbore_diameter_mm <= 0:
        raise SolidWorksError("diameters must be > 0.")
    if cbore_diameter_mm <= clearance_diameter_mm:
        raise SolidWorksError("cbore_diameter must be larger than clearance_diameter.")
    if cbore_depth_mm <= 0:
        raise SolidWorksError(f"cbore_depth must be > 0 (got {cbore_depth_mm}).")

    # Through clearance shank first (clean +Z face), then the blind pocket: the
    # pocket removes the annular ring around the already-cut shank.
    shank_sketch, shank = s._cut_circle_on_z(model, clearance_diameter_mm, x_mm, y_mm, through=True)
    if shank is None:
        raise SolidWorksError(
            "Clearance hole (FeatureCut4) failed (None). Is (x, y) inside the material?"
        )
    cbore_sketch, cbore = s._cut_circle_on_z(model, cbore_diameter_mm, x_mm, y_mm,
                                                through=False, depth_mm=cbore_depth_mm)
    if cbore is None:
        raise SolidWorksError("Counterbore pocket (FeatureCut4) failed (None).")
    # two sketches, one per cut: the pocket's position is its own, set it along
    # (a centre on an origin axis has a relation there, not a dimension)
    dimensions = {("clearance_diameter" if role == "diameter" else role): dim
                  for role, dim in shank_sketch["dimensions"].items()}
    dimensions.update({f"cbore_{role}": dim for role, dim in cbore_sketch["dimensions"].items()})
    result = s._finish_feature(cbore, name, dimensions=dimensions,
                                  fully_defined=shank_sketch["fully_defined"] and cbore_sketch["fully_defined"])
    dimensions["cbore_depth"] = f"D1@{result['feature']}"
    return result


def _circular_edges_at(s, x_mm, y_mm, z_mm) -> list:
    """(raw edge, radius in mm) of every circular edge centred on (x, y, z) mm."""
    edges = s._solid_body().GetEdges() or ()
    if not isinstance(edges, (list, tuple)):
        edges = [edges]
    found = []
    for edge_dispatch in edges:
        curve = binding.wrap(binding.wrap(edge_dispatch, s._mod.IEdge).GetCurve(), s._mod.ICurve)
        if curve is None or not curve.IsCircle():
            continue
        params = curve.CircleParams  # centre xyz, axis xyz, radius (m)
        centre = [m_to_mm(v) for v in params[0:3]]
        if math.dist(centre, (x_mm, y_mm, z_mm)) < s._EDGE_POINT_TOLERANCE_MM:
            found.append((edge_dispatch, m_to_mm(params[6])))
    return found


def add_thread(s, size: str, x_mm: float, y_mm: float, z_mm: float,
               length_mm: float, internal: bool = False, name: str = "Thread") -> dict:
    """Cut a real (printable) ISO metric thread with SolidWorks' Thread feature.

    size: ISO metric as SolidWorks names it, e.g. 'M10x1.5', 'M3x0.5', 'M10x1.0'.
    (x_mm, y_mm, z_mm): centre of the circular edge where the thread starts --
    the end face of a rod (external) or the mouth of a hole (internal); the
    thread runs length_mm into the material, right-handed.
    External: the rod must have the nominal diameter (M10 -> Ø10).
    Internal: the hole must have the ISO basic minor diameter D - 1.0825*P
    (M10x1.5 -> Ø8.376). SolidWorks shifts a tapped thread with the hole, so
    any other hole would give a wrong thread and is refused.
    """
    model = s._require_model()
    if length_mm <= 0:
        raise SolidWorksError(f"length_mm must be > 0 (got {length_mm}).")
    diameter, pitch = s._parse_thread_size(size)
    needed = s._thread_minor_diameter(diameter, pitch) if internal else diameter
    what = "hole" if internal else "rod"

    edges = s._circular_edges_at(x_mm, y_mm, z_mm)
    if not edges:
        raise SolidWorksError(
            f"No circular edge centred on ({x_mm:g}, {y_mm:g}, {z_mm:g}) mm. Give the centre "
            f"of the {what}'s edge on the face where the thread starts."
        )
    edge, radius = min(edges, key=lambda e: abs(2 * e[1] - needed))
    if abs(2 * radius - needed) > s._THREAD_DIAMETER_TOLERANCE_MM:
        hint = " Drill that ISO basic minor diameter first." if internal else ""
        raise SolidWorksError(
            f"An {'internal' if internal else 'external'} {size} thread needs a Ø{needed:.3f} "
            f"{what}, but the edge at ({x_mm:g}, {y_mm:g}, {z_mm:g}) is Ø{2 * radius:.3f}.{hint}"
        )

    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    data = binding.wrap(feat_mgr.CreateDefinition(SW_FM_SWEEP_THREAD), s._mod.IThreadFeatureData)
    if data is None:
        raise SolidWorksError("CreateDefinition gave no thread definition (needs SOLIDWORKS 2016 or later).")
    data.InitializeThreadData()
    profile = THREAD_PROFILE_INTERNAL if internal else THREAD_PROFILE_EXTERNAL
    data.Type = profile
    library = data.Type  # SolidWorks resolves the name to its .sldlfp file, or '' if missing
    if not library:
        raise SolidWorksError(
            f"Thread profile library '{profile}' not found "
            "(Tools > Options > File Locations > Thread Profiles)."
        )
    # SolidWorks accepts ANY size string and silently cuts garbage for an unknown
    # one, so check it against the library's configurations (one per size).
    sizes = list(s._sw.GetConfigurationNames(library) or ())
    if size not in sizes:
        same = [s for s in sizes if s.startswith(f"M{diameter:g}x")]
        raise SolidWorksError(
            f"'{size}' is not a {profile} size. "
            + (f"Valid M{diameter:g} sizes: {same}." if same else f"Valid sizes: {sizes}.")
        )
    data.Edge = edge
    data.ThreadMethod = SW_THREAD_METHOD_CUT
    data.Size = size
    data.EndCondition = SW_THREAD_END_BLIND
    data.BlindDepth = mm_to_m(length_mm)
    data.RightHanded = True
    thread = binding.wrap(feat_mgr.CreateFeature(data), s._mod.IFeature)
    if thread is None:
        raise SolidWorksError(
            f"The thread feature failed (CreateFeature returned None). Is there "
            f"{length_mm:g} mm of material behind the edge?"
        )
    return s._finish_feature(thread, name, thread={
        "size": size,
        "pitch_mm": pitch,
        "major_diameter_mm": diameter,
        "minor_diameter_mm": round(s._thread_minor_diameter(diameter, pitch), 4),
        "length_mm": length_mm,
        "internal": internal,
        "right_handed": True,
    })


def _coarse_thread_size(s, size: str) -> str:
    """'M3' -> 'M3x0.5': the coarse (largest) pitch the Metric Tap library has."""
    if not re.fullmatch(r"M\d+(?:\.\d+)?", str(size)):
        raise SolidWorksError(f"A modeled thread needs an ISO metric size like 'M3' (got '{size}').")
    feat_mgr = binding.wrap(s._model.FeatureManager, s._mod.IFeatureManager)
    data = binding.wrap(feat_mgr.CreateDefinition(SW_FM_SWEEP_THREAD), s._mod.IThreadFeatureData)
    if data is None:
        raise SolidWorksError("CreateDefinition gave no thread definition (needs SOLIDWORKS 2016 or later).")
    data.InitializeThreadData()
    data.Type = THREAD_PROFILE_INTERNAL
    sizes = [s for s in (s._sw.GetConfigurationNames(data.Type) or ()) if s.startswith(f"{size}x")]
    if not sizes:
        raise SolidWorksError(f"The '{THREAD_PROFILE_INTERNAL}' thread library has no {size} size.")
    return max(sizes, key=lambda s: s._parse_thread_size(s)[1])


def _through_length(s, point_mm, normal, radius_mm: float) -> float:
    """How far a hole of radius_mm entering at point_mm runs along -normal, to its far edge."""
    edges = s._solid_body().GetEdges() or ()
    if not isinstance(edges, (list, tuple)):
        edges = [edges]
    length = 0.0
    for edge_dispatch in edges:
        curve = binding.wrap(binding.wrap(edge_dispatch, s._mod.IEdge).GetCurve(), s._mod.ICurve)
        if curve is None or not curve.IsCircle():
            continue
        params = curve.CircleParams  # centre xyz, axis xyz, radius (m)
        if abs(m_to_mm(params[6]) - radius_mm) > s._THREAD_DIAMETER_TOLERANCE_MM:
            continue
        offset = [m_to_mm(c) - p for c, p in zip(params[0:3], point_mm)]
        depth = -sum(o * n for o, n in zip(offset, normal))
        off_axis = math.dist(offset, [-depth * n for n in normal])
        if off_axis < s._EDGE_POINT_TOLERANCE_MM:
            length = max(length, depth)
    if length <= 0:
        raise SolidWorksError("Could not find where the through hole leaves the part.")
    return length


def _pin_wizard_position(s, feat, point_mm) -> tuple:
    """Fully define a wizard hole's position sketch, AT point_mm.

    The Hole Wizard puts its hole where the face was picked, which lands some
    0.04 mm off, in an under-defined sketch. Its point gets dimensions from the
    origin that carry the exact coordinates. Returns (dimensions, fully_defined).
    """
    model = s._model
    position = next((s for s in s._sub_features(feat) if s.GetTypeName2() == "ProfileFeature"
                     and len(binding.wrap(s.GetSpecificFeature2(), s._mod.ISketch).GetSketchPoints2() or ()) == 1
                     and not binding.wrap(s.GetSpecificFeature2(), s._mod.ISketch).GetSketchSegments()), None)
    if position is None:
        raise SolidWorksError(f"The Hole Wizard hole '{feat.Name}' has no position sketch to define.")
    model.ClearSelection2(True)
    if not position.Select2(False, 0):
        raise SolidWorksError(f"Could not select the position sketch of '{feat.Name}'.")
    model.EditSketch()
    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    try:
        sketch, definer = s._open_sketch_definer(sk)
        point = binding.wrap(sketch.GetSketchPoints2()[0], s._mod.ISketchPoint)
        u, v, _ = s._sketch_coords(sketch, *(mm_to_m(c) for c in point_mm))
        u0, v0, _ = s._sketch_coords(sketch, 0.0, 0.0, 0.0)
        # x/y are the face sketch's own horizontal/vertical directions
        dims = definer.place_point(point, (m_to_mm(u - u0), m_to_mm(v - v0)))
        return dims, definer.fully_defined()
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)  # leave the position sketch


def _wizard_hole_info(s, feat, kind: str, size: str, fit: str) -> dict:
    """The sizes SolidWorks took from its standard table for this hole (mm, degrees)."""
    data = binding.wrap(feat.GetDefinition(), s._mod.IWizardHoleFeatureData2)
    mm = lambda v: round(m_to_mm(v), 4)
    info = {"standard": "ISO", "kind": kind, "size": size}
    if kind == "tapped":
        info.update(tap_drill_diameter_mm=mm(data.TapDrillDiameter or data.ThruTapDrillDiameter),
                    thread_diameter_mm=mm(data.ThreadDiameter),
                    thread_depth_mm=mm(data.ThreadDepth), cosmetic_thread=data.CosmeticThreadType > 0)
    else:
        info.update(fit=fit, diameter_mm=mm(data.ThruHoleDiameter or data.HoleDiameter))
    if kind == "counterbore":
        info.update(cbore_diameter_mm=mm(data.CounterBoreDiameter), cbore_depth_mm=mm(data.CounterBoreDepth))
    if kind == "countersink":
        info.update(csink_diameter_mm=mm(data.CounterSinkDiameter),
                    csink_angle_deg=round(math.degrees(data.CounterSinkAngle), 3))
    return info


def add_hole_wizard(s, kind: str, size: str, face: str, x_mm: float, y_mm: float, z_mm: float,
                    depth_mm: float | None = None, fit: str = "normal", thread: str = "cosmetic",
                    name: str | None = None) -> dict:
    """An ISO hole from SolidWorks' Hole Wizard, sized by its standard tables.

    kind: 'clearance' (ISO 273), 'counterbore' (socket head cap screw,
    ISO 4762), 'countersink' (socket countersunk screw, ISO 10642) or
    'tapped'. size: ISO metric, e.g. 'M3'. Centred at 3D point (x, y, z) on
    the face through it (as add_hole_on_face); through all, or depth_mm deep
    (a blind hole ends in a 118 degree drill point). fit: 'close', 'normal'
    or 'loose' (not for tapped). thread (tapped only): 'cosmetic' drills the
    ISO tap drill and adds SolidWorks' cosmetic thread; 'modeled' drills the
    ISO basic minor diameter and cuts a real, printable thread over the
    standard thread depth (all the way through a through hole). Returns the
    standard's sizes in `hole`, and the position as dimensions x/y.
    """
    model = s._require_model()
    if kind not in s._WIZARD_KINDS:
        raise SolidWorksError(f"Unknown hole kind '{kind}'. Use one of {sorted(s._WIZARD_KINDS)}.")
    if fit not in SCREW_FITS:
        raise SolidWorksError(f"Unknown fit '{fit}'. Use one of {sorted(SCREW_FITS)}.")
    if thread not in s._WIZARD_THREADS:
        raise SolidWorksError(f"Unknown thread '{thread}'. Use 'cosmetic' or 'modeled'.")
    if thread == "modeled" and kind != "tapped":
        raise SolidWorksError("A modeled thread needs kind='tapped'.")
    if depth_mm is not None and depth_mm <= 0:
        raise SolidWorksError(f"depth must be > 0 (got {depth_mm}).")
    point = (x_mm, y_mm, z_mm)
    coarse = s._coarse_thread_size(size) if thread == "modeled" else None
    diameter_m = -1.0  # from the standard
    if coarse:
        major, pitch = s._parse_thread_size(coarse)
        diameter_m = mm_to_m(s._thread_minor_diameter(major, pitch))

    normal, side = s._parse_face_selector(face, default_side=None)
    target = s._select_face_through(s._solid_body(), normal, side, point, face)
    off = s._off_face_mm(target, point)
    if off > s._ON_FACE_TOLERANCE_MM:  # the pick would land on whatever lies there, e.g. a countersink
        raise SolidWorksError(
            f"({x_mm:g}, {y_mm:g}, {z_mm:g}) mm is not on the {face} face but {off:.3g} mm off it: "
            f"beyond its edge, or over an opening such as an earlier hole. Give a point on the face."
        )
    model.ClearSelection2(True)
    ext = binding.wrap(model.Extension, s._mod.IModelDocExtension)
    # The wizard drills where the face is picked. SelectByID2 picks what the
    # view shows first at that spot (in a side view: another face, or none),
    # so a ray from just above the point straight into the face picks it.
    start = [mm_to_m(c + n * s._PICK_ABOVE_MM) for c, n in zip(point, normal)]
    if not ext.SelectByRay(*start, *(-n for n in normal), mm_to_m(s._ON_FACE_TOLERANCE_MM),
                           SW_SEL_FACES, False, 0, 0):
        raise SolidWorksError(f"Could not pick the {face} face at ({x_mm:g}, {y_mm:g}, {z_mm:g}) mm.")
    hole_type, fastener = s._WIZARD_KINDS[kind]
    through = depth_mm is None
    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    feat = feat_mgr.HoleWizard5(
        hole_type, SW_WZD_STANDARD_ISO, fastener, size,
        SW_END_COND_THROUGH_ALL if through else SW_END_COND_BLIND,
        diameter_m, -1.0 if through else mm_to_m(depth_mm), -1.0,  # Diameter, Depth, Length (slots)
        *s._wizard_values(kind, SCREW_FITS[fit], through),
        "", False, False, True, False, False, False,  # ThreadClass (inch only), RevDir, scope flags
    )
    if feat is None:
        raise SolidWorksError(
            f"The Hole Wizard made no {kind} hole of size '{size}'. Is it an ISO metric size "
            f"in SolidWorks' table (e.g. 'M3', 'M4', 'M10'), with material at the point?"
        )
    feat = binding.wrap(feat, s._mod.IFeature)
    dims, fully_defined = s._pin_wizard_position(feat, point)
    info = s._wizard_hole_info(feat, kind, size, fit)
    result = s._finish_feature(feat, name or feat.Name, dimensions=dims,
                                  fully_defined=fully_defined, hole=info)
    if coarse:
        radius = m_to_mm(diameter_m) / 2
        length = s._through_length(point, normal, radius) if through else info["thread_depth_mm"]
        threaded = s.add_thread(coarse, x_mm, y_mm, z_mm, length, internal=True,
                                   name=f"{result['feature']} Thread")
        result.update(thread=threaded["thread"], mass_properties=threaded["mass_properties"])
    return result


def add_hole_on_face(s, diameter_mm: float, face: str, x_mm: float, y_mm: float, z_mm: float,
                     depth_mm: float | None = None, name: str = "Hole", from_edges: bool = False) -> dict:
    """Drill a round hole on any planar face, centred at 3D point (x, y, z).

    face is a direction '+x'/'-x'/'+y'/'-y'/'+z'/'-z'; the planar face facing
    that way THROUGH the point is used, so a pocket floor or a step works too
    (':outer'/':inner' force the outermost/innermost face). The hole runs
    through all material along the face normal, or depth_mm deep: a blind
    hole for a heat-set insert or a screw pilot. (add_hole is the +Z 2D
    convenience version of this.) from_edges=True dimensions the centre
    from the face's nearest straight edges, not the origin, so the hole
    keeps its distance to them when the part changes (`measured_from`).
    """
    model = s._require_model()
    if diameter_mm <= 0:
        raise SolidWorksError(f"diameter must be > 0 (got {diameter_mm}).")
    if depth_mm is not None and depth_mm <= 0:
        raise SolidWorksError(f"depth must be > 0 (got {depth_mm}).")
    defined = s._sketch_circle_on_face(face, diameter_mm, x_mm, y_mm, z_mm, from_edges)

    t1, d1 = (SW_END_COND_THROUGH_ALL, 0.0) if depth_mm is None else (SW_END_COND_BLIND, mm_to_m(depth_mm))
    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    cut = feat_mgr.FeatureCut4(
        True, False, False, t1, 0, d1, 0.0,
        False, False, False, False, 0.0, 0.0,
        False, False, False, False, False, True, True, False, False, False,
        SW_START_SKETCH_PLANE, 0.0, False, False,
    )
    if cut is None:
        raise SolidWorksError(
            f"FeatureCut4 failed (None). Is ({x_mm}, {y_mm}, {z_mm}) on the {face} face?"
        )
    return s._with_depth(s._finish_feature(cut, name, **defined), depth_mm)


def add_boss_on_face(s, diameter_mm: float, face: str, x_mm: float, y_mm: float, z_mm: float,
                     height_mm: float, name: str = "Boss", from_edges: bool = False) -> dict:
    """Grow a round boss (standoff, peg) height_mm out of any planar face.

    Centred at 3D point (x, y, z) on the face; the face is found as for
    add_hole_on_face, and from_edges works as there. Add a blind hole in
    its top for a heat-set insert. Volume added = pi * (d/2)^2 * height.
    """
    s._require_model()
    if diameter_mm <= 0 or height_mm <= 0:
        raise SolidWorksError(f"diameter and height must be > 0 (got {diameter_mm}, {height_mm}).")
    defined = s._sketch_circle_on_face(face, diameter_mm, x_mm, y_mm, z_mm, from_edges)
    return s._extrude_sketch(height_mm, name, defined, "Is the circle on the face?", role="height")


def add_extruded_profile_on_face(s, points_mm: list, face: str, depth_mm: float,
                                 name: str = "Boss", corner_radii_mm=None) -> dict:
    """Grow a polygon boss depth_mm out of any planar face.

    points_mm are 3D [x, y, z] vertices on the face (auto-closed); the face is
    found as for add_hole_on_face. For pads, ledges and mounting blocks on an
    existing part. corner_radii_mm rounds the corners as for
    add_extruded_profile. Volume added = polygon area * depth.
    """
    s._require_model()
    if depth_mm <= 0:
        raise SolidWorksError(f"depth must be > 0 (got {depth_mm}).")
    defined = s._sketch_polygon_on_face(face, points_mm, corner_radii_mm)
    return s._extrude_sketch(depth_mm, name, defined, "Is the profile closed and on the face?")


def _require_installed_font(font: str) -> None:
    """Windows draws an unknown font in another one, silently, and SolidWorks
    still reports the name it was given: so check the installed families."""
    families = set()

    def collect(logfont, *_):
        families.add(logfont.lfFaceName.lower())
        return 1

    screen = win32gui.GetDC(0)
    try:
        win32gui.EnumFontFamilies(screen, None, collect, None)
    finally:
        win32gui.ReleaseDC(0, screen)
    if font.lower() not in families:
        raise SolidWorksError(f"Font '{font}' is not installed; leave font out for SolidWorks' own.")


def add_text_on_face(s, text: str, face: str, x_mm: float, y_mm: float, z_mm: float,
                     height_mm: float, depth_mm: float, emboss: bool = False,
                     font: str | None = None, name: str = "Text") -> dict:
    """Engrave text into any planar face, or emboss it (emboss=True).

    (x, y, z) is the lower-left corner of the text, on the face (found as
    for add_hole_on_face); the text runs along the face sketch's horizontal
    axis: upright along +x on the +z and -y faces, turned on the others
    (see Docs/PROGRESS.md). height_mm is the character height, depth_mm how
    deep the letters go or how high they stand. The position is two
    dimensions from the origin ('x', 'y') and the depth a third; font is an
    installed font (default SolidWorks' own). Letters have no hand
    calculation, so the result gives text_area_mm2 = volume change / depth.
    """
    if not str(text).strip():
        raise SolidWorksError("No text given.")
    if height_mm <= 0 or depth_mm <= 0:
        raise SolidWorksError(f"height and depth must be > 0 (got {height_mm}, {depth_mm}).")
    model = s._require_model()
    if font is not None:
        s._require_installed_font(font)
    before_volume = s.get_mass_properties()["mass_properties"]["volume_mm3"]
    sk, sketch = s._open_sketch_on_face(face, (x_mm, y_mm, z_mm))
    try:
        u, v = s._model_to_sketch_uv(sketch, mm_to_m(x_mm), mm_to_m(y_mm), mm_to_m(z_mm), face)
        sketch_text = binding.wrap(model.InsertSketchText(u, v, 0.0, str(text), SW_TEXT_JUSTIFY_LEFT, 0, 0, 100, 100),
                                   s._mod.ISketchText)
        if sketch_text is None:
            raise SolidWorksError("InsertSketchText failed (None).")
        text_format = binding.wrap(sketch_text.GetTextFormat(), s._mod.ITextFormat)
        text_format.CharHeight = mm_to_m(height_mm)
        if font is not None:
            text_format.TypeFaceName = font
        if not sketch_text.SetTextFormat(False, text_format):
            raise SolidWorksError("Could not set the text's height and font.")
        points = sketch.GetSketchPoints2() or ()
        if len(points) != 1:
            raise SolidWorksError(f"Expected one insertion point in the text sketch, found {len(points)}.")
        _, definer = s._open_sketch_definer(sk)
        u0, v0, _ = s._sketch_coords(sketch, 0.0, 0.0, 0.0)  # the origin, projected
        dims = definer.place_point(binding.wrap(points[0], s._mod.ISketchPoint),
                                   (m_to_mm(u - u0), m_to_mm(v - v0)), {("x", 0): "x", ("y", 0): "y"})
        defined = {"dimensions": dims, "fully_defined": definer.fully_defined()}
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)  # close the sketch, also when the text was refused

    if emboss:
        result = s._extrude_sketch(depth_mm, name, defined, f"Is ({x_mm}, {y_mm}, {z_mm}) on the {face} face?")
    else:
        feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
        cut = feat_mgr.FeatureCut4(
            True, False, False, SW_END_COND_BLIND, 0, mm_to_m(depth_mm), 0.0,
            False, False, False, False, 0.0, 0.0,
            False, False, False, False, False, True, True, False, False, False,
            SW_START_SKETCH_PLANE, 0.0, False, False,
        )
        if cut is None:
            raise SolidWorksError(f"FeatureCut4 failed (None). Is ({x_mm}, {y_mm}, {z_mm}) on the {face} face?")
        result = s._with_depth(s._finish_feature(cut, name, **defined), depth_mm)
    change = abs(result["mass_properties"]["volume_mm3"] - before_volume)
    if change < 1e-6:
        raise SolidWorksError("The text changed nothing; is its point inside the face?")  # run_guarded cleans up
    result["text_area_mm2"] = round(change / depth_mm, 4)
    return result
