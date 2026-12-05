"""Assembly mates."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session
import math
try:
    import pythoncom
    import win32com.client
    import win32gui
except ImportError:  # off Windows the server still lists its tools
    pythoncom = win32com = win32gui = None
from .. import binding
from ..constants import MATE_TYPES, SW_ADD_MATE_NO_ERROR, SW_DELETE_ABSORBED, SW_MATE_ALIGN_CLOSEST, SW_SUPPRESS_FEATURE, SW_THIS_CONFIGURATION, SW_UNSUPPRESS_DEPENDENT
from ..errors import SolidWorksError
from ..units import m_to_mm, mm_to_m


@tool(domain="assemblies.mates")
async def delete_mate(name: str) -> dict:
    """Delete a mate of the current assembly by name (list_components, or add_mate's 'mate').

    Its components are free to move again. Returns the mates left.
    """
    return await _call(_session.delete_mate, name)


@tool(domain="assemblies.mates")
async def suppress_mate(name: str, suppress: bool = True) -> dict:
    """Suppress a mate so it stops holding its components (it stays in the tree), or bring it back.

    suppress=False brings it back. Returns whether it is suppressed now.
    """
    return await _call(_session.suppress_mate, name, suppress)


@tool(domain="assemblies.mates")
async def add_mate(comp_a: str, face_a: str, comp_b: str, face_b: str,
                   mate_type: str = "coincident", distance_mm: float = 0.0,
                   angle_deg: float = 0.0, flip: bool = False) -> dict:
    """Mate a face of one component to a face of another.

    comp_a/comp_b are component names ('Bed' or 'Bed-1'; 'Leg-1/Thigh-1' inside
    a sub-assembly). face_a/face_b select a face in that component's OWN frame:
    by direction "+x"/"-x"/"+y"/... (optionally "+y:inner" for the cavity side
    of a hollow part), by its list_faces(component=...) index, "#5", or by a
    point on it, "@x,y,z" (a hole's wall: its centre plus the radius along x).
    mate_type between planar faces:
    "coincident", "distance" (distance_mm), "parallel", "perpendicular" or
    "angle" (angle_deg between the faces' normals, 0..180); "concentric" between
    two cylindrical faces (a pin in a hole, a hinge axis), leaving the turn
    about the axis free. flip takes the other solution: the mirror side of a
    distance, the other turning direction of an angle. A distance or angle
    mate returns its `dimension`: drive it with
    set_dimension, or step it with check_motion. An angle mate's dimension
    then turns the joint the whole way round, past 180 and below 0 (-30 is 30
    the other way, the same turn as 330). The result is measured back
    after the rebuild; a mate that does not hold is removed and the components
    are put back.
    """
    return await _call(_session.add_mate, comp_a, face_a, comp_b, face_b,
                       mate_type, distance_mm, angle_deg, flip)

# --- session operations -----------------------------------------------------

def _mate_entry(s, mate) -> dict:
    entry = {"name": mate.Name, "type": mate.GetTypeName2()}
    dimensions = s._dimension_entries(mate)
    if dimensions:
        entry["dimensions"] = [{key: d[key] for key in ("name", "value", "unit")} for d in dimensions]
    trouble = s._mate_trouble(mate)
    if trouble:
        entry["error"] = trouble
    return entry


def _mate_trouble(s, mate) -> dict | None:
    """What is wrong with a mate: the error SolidWorks flags, or a face or
    edge it lost without one (a mate entity left without its reference)."""
    code, warning = mate.GetErrorCode2()
    if code:
        return s._error_entry(code, warning)
    details = binding.wrap(mate.GetSpecificFeature2(), s._mod.IMate2)
    if details is None or mate.IsSuppressed():  # suppressed, it holds nothing on purpose
        return None
    entities = [binding.wrap(details.MateEntity(i), s._mod.IMateEntity2) for i in range(details.GetMateEntityCount())]
    if any(entity is None or entity.Reference is None for entity in entities):
        return {"code": None, "warning": False, "cause": "broken: a face or edge it used is gone"}
    return None


def _refuse_broken_mates(s) -> None:
    """Stepping a joint while a mate is broken lets the parts it should hold
    drift: a concentric mate on a hole that was made again held nothing,
    and a part slid off its axis through the next one."""
    s._model.ForceRebuild3(False)
    broken = [f"{mate.Name} ({trouble['cause']})" for mate in s._mates()
              if (trouble := s._mate_trouble(mate)) and not trouble["warning"]]
    if broken:
        raise SolidWorksError(f"Mate(s) {', '.join(broken)}: the parts they should hold can drift, so stepping "
                              "the joint means nothing. Repair them, or delete_mate and add them again.")


def _mate_by_name(s, name: str):
    mates = s._mates()
    found = [m for m in mates if m.Name == name] or [m for m in mates if m.Name.lower() == str(name).lower()]
    if len(found) != 1:
        raise SolidWorksError(f"No mate '{name}' (there are: {', '.join(m.Name for m in mates) or 'none'}).")
    return found[0]


def delete_mate(s, name: str) -> dict:
    """Delete a mate of the current assembly by name (list_components, or
    add_mate's 'mate'); its components are free to move again."""
    model = s._require_model()
    asm = s._require_assembly()
    mate = s._mate_by_name(name)
    title = mate.Name
    model.ClearSelection2(True)
    if not mate.Select2(False, 0):
        raise SolidWorksError(f"Could not select mate '{title}'.")
    if not binding.wrap(model.Extension, s._mod.IModelDocExtension).DeleteSelection2(SW_DELETE_ABSORBED):
        raise SolidWorksError(f"SolidWorks refused to delete mate '{title}'.")
    model.ClearSelection2(True)
    asm.EditRebuild()
    return {"ok": True, "deleted": title, "mates": [m.Name for m in s._mates()]}


def suppress_mate(s, name: str, suppress: bool = True) -> dict:
    """Suppress a mate, so it stops holding its components while it stays in
    the tree, or bring it back with suppress=False."""
    s._require_model()
    asm = s._require_assembly()
    mate = s._mate_by_name(name)
    action = SW_SUPPRESS_FEATURE if suppress else SW_UNSUPPRESS_DEPENDENT
    if not mate.SetSuppression2(action, SW_THIS_CONFIGURATION, None):
        raise SolidWorksError(f"SolidWorks refused to {'suppress' if suppress else 'unsuppress'} mate '{mate.Name}'.")
    asm.EditRebuild()
    mate = s._mate_by_name(name)
    return {"ok": True, "mate": mate.Name, "suppressed": s._is_suppressed(mate)}


def _component_faces(s, comp) -> list:
    """Every face of every solid body of the component as (face, part): a
    part component's own faces, or those of every part in a sub-assembly.
    Faces keep their part's coordinates. They come in a fixed order, by
    part, planar first, then centre and area, so an index stays the same
    face while the shape stays: SolidWorks' own order changed between two
    calls in one assembly, after a mate."""
    faces = []
    for part in s._solid_parts(comp):
        for body in s._solid_bodies(part):
            faces.extend((binding.wrap(face, s._mod.IFace2), part) for face in body.GetFaces() or ())
    if not faces:
        raise SolidWorksError(f"Component '{comp.Name2}' has no solid body to pick a face on.")
    return sorted(faces, key=lambda found: (found[1].Name2, *s._face_order(found[0])))


def _face_order(s, face) -> tuple:
    surface = binding.wrap(face.GetSurface(), s._mod.ISurface)
    box = face.GetBox()
    centre = tuple(round(m_to_mm((box[j] + box[j + 3]) / 2), 3) for j in range(3))
    return (0 if surface is not None and surface.IsPlane() else 1, *centre, round(face.GetArea() * 1e6, 3))


def _part_frame_in(s, comp, part) -> tuple:
    """(rotation rows, shift mm) taking `part` coordinates into the coordinates
    of `comp`, the component it sits in (identity for comp itself)."""
    if part.Name2 == comp.Name2:
        return [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]], [0.0, 0.0, 0.0]
    outer, inner = s._frame(comp), s._frame(part)
    rotation, shift = s._relative_frame((outer[0], outer[1]), (inner[0], inner[1]))
    return rotation, [m_to_mm(s) for s in shift]


def _relative_frame(outer, inner) -> tuple:
    """(rotation rows, shift) taking `inner` coordinates into `outer`'s, both
    given as (rotation rows, shift) relative to one root: R_o^T R_i and
    R_o^T (t_i - t_o). Pure, unit-tested."""
    (r_o, t_o), (r_i, t_i) = outer, inner
    rotation = [[sum(r_o[k][row] * r_i[k][col] for k in range(3)) for col in range(3)] for row in range(3)]
    shift = [sum(r_o[k][row] * (t_i[k] - t_o[k]) for k in range(3)) for row in range(3)]
    return rotation, shift


def _component_face(s, comp, selector: str):
    """Face '+x' / '-z:inner' of a component, face '#5' by its
    list_faces(component=...) index, or face '@x,y,z' through that point;
    returns (IFace2, the part it is on).

    The direction is read in the COMPONENT's own coordinate system (verified:
    a component's faces keep part coordinates however the component is
    turned), so '-x' is always the part's own -X face; in a sub-assembly, the
    sub-assembly's -X. ':inner' picks the cavity side of a hollow part -- the
    inside of a room wall, not its skin. An index reaches any face, such as a
    hole for a concentric mate; so does a point on it, in the same coordinates.
    """
    faces = s._component_faces(comp)
    if str(selector).strip().startswith("@"):
        return s._component_face_at(comp, faces, s._point_selector(selector))
    index = s._face_index(selector)
    if index is not None:
        if index >= len(faces):
            raise SolidWorksError(f"Component '{comp.Name2}' has faces #0 to #{len(faces) - 1}; "
                                  "list_faces(component=...) shows them.")
        face, part = faces[index]
        return binding.wrap(face, s._mod.IFace2), part
    normal, side = s._parse_face_selector(selector)
    if side not in s._FACE_SIDES:
        raise SolidWorksError(f"Unknown face side '{side}'. Use 'outer' or 'inner'.")
    facing = []
    for part in {part.Name2: part for _, part in faces}.values():
        rotation, shift = s._part_frame_in(comp, part)
        # the direction as the part sees it, and where its faces lie along it in comp's frame
        target = [sum(rotation[k][i] * normal[k] for k in range(3)) for i in range(3)]
        along = sum(s * n for s, n in zip(shift, normal))
        facing += [(face, position + along, part)
                   for face, position in s._planar_faces_facing([f for f, p in faces if p is part], target)]
    if not facing:
        raise SolidWorksError(
            f"Component '{comp.Name2}' has no planar face pointing {selector}."
        )
    face, _, part = (max if side == "outer" else min)(facing, key=lambda found: found[1])
    return face, part


def _point_selector(selector) -> list:
    """'@0, 0, 20.2' -> [0.0, 0.0, 20.2]; pure, unit-tested."""
    try:
        point = [float(c) for c in str(selector).strip()[1:].split(",")]
    except ValueError:
        point = []
    if len(point) != 3:
        raise SolidWorksError(f"A face by a point on it is '@x,y,z', in mm (got {selector!r}).")
    return point


def _component_face_at(s, comp, faces, point_mm):
    """The component's face through point_mm, in the component's own coordinates."""
    best = None
    for face, part in faces:
        rotation, shift = s._part_frame_in(comp, part)
        local = [sum(rotation[k][i] * (point_mm[k] - shift[k]) for k in range(3)) for i in range(3)]  # R^T
        nearest = face.GetClosestPointOn(*(mm_to_m(c) for c in local))
        gap = math.dist(local, [m_to_mm(c) for c in nearest[:3]])
        if best is None or gap < best[0]:
            best = (gap, face, part)
    gap, face, part = best
    if gap > s._ON_COMPONENT_FACE_MM:
        raise SolidWorksError(f"No face of '{comp.Name2}' goes through ({', '.join(f'{c:g}' for c in point_mm)}) "
                              f"in its own coordinates: the nearest lies {gap:.3g} mm away.")
    return face, part


def _face_plane_in_assembly(s, comp, face):
    """A planar component face as (point on its plane, normal) in ASSEMBLY
    coordinates, in metres.

    The face is reported in component coordinates, so both are pushed through
    the component transform: p' = R*p + t for the point, R*n for the normal
    (R is orthonormal here -- components are never scaled). The point is the
    plane's own root point: the box centre of a slanted face that is not
    symmetric lies off its plane (0.87 mm on a drafted wedge, measured).
    """
    data = s._transform_data(comp)
    rot, trans = data[:9], data[9:12]

    def rotate(v):
        # ArrayData is COLUMN-major: rot[3*col + row] is row `row` of column `col`.
        return [sum(rot[3 * col + row] * v[col] for col in range(3)) for row in range(3)]

    root = rotate(list(binding.wrap(face.GetSurface(), s._mod.ISurface).PlaneParams)[3:6])
    point = [root[i] + trans[i] for i in range(3)]
    return point, rotate(list(face.Normal))


def _measure_mate(s, comp_a, face_a, comp_b, face_b) -> tuple:
    """(perpendicular distance mm, angle between normals deg) after a rebuild.

    The angle is 0..180 degrees: normals pointing the same way are 0 apart."""
    point_a, normal_a = s._face_plane_in_assembly(comp_a, face_a)
    point_b, normal_b = s._face_plane_in_assembly(comp_b, face_b)
    gap = abs(sum((point_b[i] - point_a[i]) * normal_a[i] for i in range(3)))
    dot = sum(normal_a[i] * normal_b[i] for i in range(3))
    return m_to_mm(gap), math.degrees(math.acos(max(-1.0, min(1.0, dot))))


def _axis_in_assembly(s, comp, face):
    """A cylindrical component face's axis as (point, unit direction) in
    ASSEMBLY coordinates, in metres."""
    params = binding.wrap(face.GetSurface(), s._mod.ISurface).CylinderParams
    rotation, shift, scale = s._frame(comp)
    point = [scale * sum(rotation[row][i] * params[i] for i in range(3)) + shift[row] for row in range(3)]
    direction = [sum(rotation[row][i] * params[3 + i] for i in range(3)) for row in range(3)]
    length = math.hypot(*direction)
    return point, [d / length for d in direction]


def _axes_apart(s, comp_a, face_a, comp_b, face_b) -> tuple:
    """(distance mm of b's axis from a's, angle deg between the axes) for two
    cylindrical faces: both 0 when they share one axis."""
    point_a, axis_a = s._axis_in_assembly(comp_a, face_a)
    point_b, axis_b = s._axis_in_assembly(comp_b, face_b)
    offset = [b - a for a, b in zip(point_a, point_b)]
    along = sum(o * d for o, d in zip(offset, axis_a))
    across = math.dist(offset, [along * d for d in axis_a])
    dot = abs(sum(a * b for a, b in zip(axis_a, axis_b)))
    return m_to_mm(across), math.degrees(math.acos(max(-1.0, min(1.0, dot))))


def _check_mate_faces(s, key, faces):
    """Concentric takes cylinders, every other type planar faces."""
    for selector, comp, face in faces:
        surface = binding.wrap(face.GetSurface(), s._mod.ISurface)
        if key == "concentric" and not surface.IsCylinder():
            raise SolidWorksError(f"A concentric mate takes cylindrical faces; {comp.Name2}:{selector} is not "
                                  "one. list_faces(component=...) shows the cylinders with their index.")
        if key != "concentric" and not surface.IsPlane():
            raise SolidWorksError(f"A {key} mate takes planar faces; {comp.Name2}:{selector} is not planar.")


def _mates(s) -> list:
    """The assembly's mates (the MateGroup's sub-features), in tree order."""
    return [mate for feat in s._iter_features() if feat.GetTypeName2() == "MateGroup"
            for mate in s._sub_features(feat)]


def _undo_mate(s, asm, mates_before: set, placements: list) -> None:
    """Delete the mates added since mates_before and put the components back,
    so a refused mate does not stay to fight the next attempt."""
    model = s._model
    extension = binding.wrap(model.Extension, s._mod.IModelDocExtension)
    for mate in [m for m in s._mates() if m.Name not in mates_before]:
        model.ClearSelection2(True)
        if mate.Select2(False, 0):
            extension.DeleteSelection2(0)
    model.ClearSelection2(True)
    for comp, data in placements:
        comp.Transform2 = s._transform_from_data(data)
    asm.EditRebuild()


def _transform_from_data(s, data):
    mathutil = binding.wrap(s._sw.GetMathUtility(), s._mod.IMathUtility)
    coords = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, list(data))
    return binding.wrap(mathutil.CreateTransform(coords), s._mod.IMathTransform)


def _mate_problem(s, key, first, face_1, second, face_2, distance_mm, angle_deg) -> str | None:
    """Why the rebuilt mate does not hold what was asked, or None."""
    where = f"{first.Name2} and {second.Name2}"
    if key == "concentric":
        across_mm, tilt_deg = s._axes_apart(first, face_1, second, face_2)
        if across_mm > s._MATE_DISTANCE_TOLERANCE_MM or tilt_deg > s._MATE_ANGLE_TOLERANCE_DEG:
            return (f"Mate 'concentric' was built but the axes of {where} are {across_mm:.4f} mm and "
                    f"{tilt_deg:.4f} degrees apart. Check whether another mate works against it.")
        return None
    measured_mm, measured_deg = s._measure_mate(first, face_1, second, face_2)
    expected_mm = {"distance": distance_mm, "coincident": 0.0}.get(key)
    if expected_mm is not None and abs(measured_mm - expected_mm) > s._MATE_DISTANCE_TOLERANCE_MM:
        return (f"Mate '{key}' was built but gives {measured_mm:.4f} mm instead of {expected_mm:g} mm "
                f"between {where}. Try flip=True, or check whether another mate works against it.")
    if key in s._MATE_EXPECTED_ANGLE_DEG:
        # parallel and perpendicular hold whichever way the normals point
        apart = min(measured_deg, 180.0 - measured_deg)
        if abs(apart - s._MATE_EXPECTED_ANGLE_DEG[key]) > s._MATE_ANGLE_TOLERANCE_DEG:
            return (f"Mate '{key}' was built but the faces of {where} are {apart:.4f} degrees apart "
                    f"instead of {s._MATE_EXPECTED_ANGLE_DEG[key]:g}.")
    if key == "angle" and abs(measured_deg - angle_deg) > s._MATE_ANGLE_TOLERANCE_DEG:
        return (f"Mate 'angle' was built but the faces of {where} are {measured_deg:.4f} degrees apart "
                f"instead of {angle_deg:g}. Check whether another mate works against it.")
    return None


def _mate_dimension(s, mate) -> str:
    """The name set_dimension takes for a distance or angle mate's value."""
    display = binding.wrap(binding.wrap(mate, s._mod.IMate2).DisplayDimension2(0), s._mod.IDisplayDimension)
    if display is None:
        raise SolidWorksError("The mate has no dimension to drive.")
    return binding.wrap(display.GetDimension2(0), s._mod.IDimension).GetNameForSelection()


def add_mate(s, comp_a: str, face_a: str, comp_b: str, face_b: str,
             mate_type: str = "coincident", distance_mm: float = 0.0,
             angle_deg: float = 0.0, flip: bool = False) -> dict:
    """Mate a face of one component to a face of another.

    comp_a/comp_b are component names ('Bed' or 'Bed-1'); face_a/face_b are
    direction selectors in each component's OWN frame ('+x', '-z', or
    '+y:inner' for the cavity side of a hollow part), or a face index from
    list_faces(component=...) ('#5'). mate_type: 'coincident', 'distance'
    (distance_mm), 'parallel', 'perpendicular' or 'angle' (angle_deg, the
    angle between the faces' normals) between planar faces; 'concentric'
    between two cylindrical faces (a pin in a hole, a hinge), which leaves
    the turn about the axis free. flip takes the other solution: the
    mirror side of a distance, the other turning direction of an angle.

    A distance or angle mate returns its `dimension`, which set_dimension
    and check_motion drive: a joint angle as one number. After the rebuild
    the result is measured back from the geometry; a mate that does not
    hold what was asked is removed again and the components put back.
    """
    key = (mate_type or "").lower().strip()
    if key not in MATE_TYPES:
        raise SolidWorksError(
            f"Unknown mate type '{mate_type}'. Use one of: {sorted(MATE_TYPES)}."
        )
    if key == "distance" and distance_mm < 0:
        raise SolidWorksError(f"distance must be >= 0 (got {distance_mm}).")
    if key == "angle" and not 0.0 < angle_deg < 180.0:
        raise SolidWorksError(f"angle must be between 0 and 180 degrees (got {angle_deg}); "
                              "0 and 180 are a parallel mate.")
    if (comp_a or "").strip().lower() == (comp_b or "").strip().lower():
        raise SolidWorksError("A mate constrains two DIFFERENT components.")
    asm = s._require_assembly()
    model = s._model

    first = s._component_by_name(asm, comp_a)
    second = s._component_by_name(asm, comp_b)
    # a face in a sub-assembly lies on one of its parts, whose transform places it
    face_1, part_1 = s._component_face(first, face_a)
    face_2, part_2 = s._component_face(second, face_b)
    s._check_mate_faces(key, ((face_a, first, face_1), (face_b, second, face_2)))
    placements = [(comp, s._transform_data(comp)) for comp in (first, second)]
    mates_before = {m.Name for m in s._mates()}

    # Both mate entities go in with selection mark 1 (cracked empirically).
    model.ClearSelection2(True)
    selmgr = binding.wrap(model.SelectionManager, s._mod.ISelectionMgr)
    select_data = selmgr.CreateSelectData()
    select_data.Mark = 1
    for entity, comp, selector in ((face_1, first, face_a), (face_2, second, face_b)):
        if not binding.wrap(entity, s._mod.IEntity).Select4(True, select_data):
            raise SolidWorksError(
                f"Could not select face {selector} of component '{comp.Name2}'."
            )

    distance_m = mm_to_m(distance_mm) if key == "distance" else 0.0
    angle_rad = math.radians(angle_deg) if key == "angle" else 0.0
    result = asm.AddMate5(
        MATE_TYPES[key],           # MateTypeFromEnum
        SW_MATE_ALIGN_CLOSEST,     # AlignFromEnum (components are pre-positioned)
        bool(flip),                # Flip
        distance_m,                # Distance
        distance_m, distance_m,    # DistanceAbsUpperLimit, DistanceAbsLowerLimit
        1.0, 1.0,                  # GearRatioNumerator, GearRatioDenominator
        angle_rad,                 # Angle
        angle_rad, angle_rad,      # AngleAbsUpperLimit, AngleAbsLowerLimit
        False,                     # ForPositioningOnly
        False,                     # LockRotation
        0,                         # WidthMateOption
        0,                         # ErrorStatus (out)
    )
    model.ClearSelection2(True)
    mate, status = (result[0], result[-1]) if isinstance(result, tuple) else (result, None)
    if mate is None or (status is not None and int(status) != SW_ADD_MATE_NO_ERROR):
        # An over-defining mate is added all the same, in error, and flags the
        # mates it fights (verified), so name those before it goes again.
        fought = [m.Name for m in s._mates() if m.Name in mates_before and m.GetErrorCode2()[0]]
        s._undo_mate(asm, mates_before, placements)
        raise SolidWorksError(
            f"Mate '{key}' between {first.Name2}:{face_a} and {second.Name2}:{face_b} "
            f"failed (AddMate5 status {status}). "
            + (f"It contradicts {', '.join(fought)}." if fought else
               "Are the faces in a position that allows this mate, without contradicting existing mates?")
        )

    asm.EditRebuild()
    problem = s._mate_problem(key, part_1, face_1, part_2, face_2, distance_mm, angle_deg)
    if problem:
        s._undo_mate(asm, mates_before, placements)
        raise SolidWorksError(problem)
    entry = {
        "ok": True,
        "mate": next((m.Name for m in s._mates() if m.Name not in mates_before), None),
        "mate_type": key,
        "components": [first.Name2, second.Name2],
        "faces": [face_a, face_b],
        "placements": {c.Name2: s._placement(c) for c in (first, second)},
    }
    if key == "concentric":
        entry["axis_offset_mm"] = round(s._axes_apart(part_1, face_1, part_2, face_2)[0], 6)
    else:
        measured_mm, measured_deg = s._measure_mate(part_1, face_1, part_2, face_2)
        entry.update(distance_mm=round(measured_mm, 6), angle_deg=round(measured_deg, 6))
    if key in ("distance", "angle"):
        entry["dimension"] = s._mate_dimension(mate)
    return entry
