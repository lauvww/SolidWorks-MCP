"""Sketches: draw, read, and extrude or cut them."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session
import contextlib
import math
try:
    import pythoncom
    import win32com.client
    import win32gui
except ImportError:  # off Windows the server still lists its tools
    pythoncom = win32com = win32gui = None
from .. import binding, free_sketch
from ..constants import SKETCH_RELATION_TYPES, SKETCH_STATUSES, SW_ANGULAR_DIMENSION, SW_CONSTRAINT_HORIZONTAL_POINTS, SW_CONSTRAINT_VERTICAL_POINTS, SW_DIMENSION_DRIVING, SW_END_COND_BLIND, SW_END_COND_THROUGH_ALL, SW_FULLY_CONSTRAINED, SW_OVER_DEFINED, SW_RELATIONS_ALL, SW_SEL_FACES, SW_SKETCH_ARC, SW_SKETCH_LINE, SW_SKETCH_SPLINE, SW_SKETCH_TEXT, SW_START_SKETCH_PLANE
from ..errors import SolidWorksError
from ..units import m_to_mm, mm_to_m
from ..runtime import _reads_only


@tool(domain="parts.sketch")
async def extrude_sketch(sketch: str, depth_mm: float | None = None, reverse: bool = False,
                         name: str = "Extrude", up_to: str | None = None) -> dict:
    """Extrude an existing sketch of the current part by name, e.g. one a person drew.

    depth_mm along the sketch's normal (reverse=True: the other way), merged
    with the body. Or up_to='next': up to the next face of the part, ending on
    its shape (a post into a curved wall) and following it when it changes;
    or up_to='@x,y,z': up to the face through that point, also where 'next'
    fails (a side of the profile on a face: the refusal names a point ahead).
    The sketch keeps its own dimensions and relations, so the person's design
    stays in charge; read_sketch shows it first. Returns mass properties.
    """
    return await _call(_session.extrude_sketch, sketch, depth_mm, reverse, name, up_to)


@tool(domain="parts.sketch")
async def add_sketch(plane: str, start_mm: list, segments: list, name: str | None = None) -> dict:
    """Draw a sketch of lines, arcs and splines on a plane, fully defined, to extrude or cut.

    plane: "front", "top", "right" or a plane by name (add_plane). Points are
    [u, v] in the plane's own axes, which the result gives (origin_mm + u
    x_axis + v y_axis): front is (x, y), top (x, -z), right (-z, y).
    The outline starts at start_mm; each segment runs on from where the last
    ended: {"line": [u, v]}; {"arc": [u, v], "through": [u, v]} (an arc through
    a middle point); {"arc": [u, v], "tangent": true} (an arc flowing on from
    the segment before); {"spline": [[u, v], ..., [u, v]]} (through the points,
    ending at the last). "tangent": true on a line checks that it flows on.
    End on start_mm to close the outline. Segments that meet smoothly get a
    tangent relation, the rest is dimensioned from the origin: x<i>/y<i> for
    the i-th point given (points_mm lists them; start_mm is 0), r<k> for the
    radius of segment k. Then extrude_sketch / cut_sketch the returned sketch.
    """
    return await _call(_session.add_sketch, plane, start_mm, segments, name)


@tool(domain="parts.sketch")
async def cut_sketch(sketch: str, depth_mm: float | None = None, reverse: bool = False,
                     name: str = "Cut") -> dict:
    """Cut an existing sketch of the current part by name into the body.

    depth_mm deep, or through all when depth_mm is omitted, against the
    sketch's normal: into the part from a face. From a plane with the part in
    front of it (a box on the Front plane) give reverse=True. Returns mass
    properties.
    """
    return await _call(_session.cut_sketch, sketch, depth_mm, reverse, name)


@tool(domain="parts.sketch")
async def read_sketch(name: str) -> dict:
    """Read a sketch of the current part back, e.g. one a person drew (a list_features name).

    Gives its lines, arcs, circles and splines in MODEL coordinates (mm),
    construction geometry marked, its dimensions (for set_dimension) and
    whether it is fully defined: check a design against fixed points before
    building on it with extrude_sketch / cut_sketch.
    """
    return await _call(_session.read_sketch, name)


@tool(domain="parts.sketch")
async def list_sketch_relations(sketch: str) -> dict:
    """List the relations of a sketch, numbered for delete_sketch_relations.

    Use this to see what holds a sketch together before changing it: every
    relation gives its type in SolidWorks' words ('symmetric', 'collinear',
    'coincident', 'horizontal', 'on-edge', ...), whether it is suppressed, and
    the geometry it holds -- lines with their ends and their read_sketch index,
    points with their position in mm, planes by name. A dimension (distance,
    radius, diameter, angle) comes with its name and value, so a shared
    dimension is recognisable and can be deleted by its index. Reads without
    making the document active.
    """
    return await _call(_session.list_sketch_relations, sketch)


@tool(domain="parts.sketch")
async def add_sketch_relation(sketch: str, relation: str, entities: list) -> dict:
    """Add a relation between entities of an existing sketch.

    entities: segment indices in read_sketch order, model points [x, y, z], or
    'origin' (mixed freely). relation: 'coincident', 'collinear', 'parallel',
    'perpendicular', 'tangent', 'concentric', 'equal', 'midpoint', 'symmetric'
    (two entities and, third, the line they mirror about), 'horizontal',
    'vertical' (one line, or two points), 'fixed' or 'merge-points'. SolidWorks
    refusing the relation is an error with the reason, and one that would
    over-define the sketch is removed again. Returns the entities it now holds
    and whether the sketch is fully defined.
    """
    return await _call(_session.add_sketch_relation, sketch, relation, entities)


@tool(domain="parts.sketch")
async def convert_sketch_entities(sketch: str, edges: str = "all", chain: bool = False) -> dict:
    """Convert model edges into an existing sketch (Convert Entities).

    edges takes the same selectors as add_fillet: 'all', an axis 'x'/'y'/'z',
    a face outline like '+z:outline', a feature's edges 'feature:Boss', or
    indices like '2,5' from list_edges. The edges are projected onto the
    sketch's plane as on-edge entities that follow the body when it changes;
    chain carries the conversion along tangent edges. Returns how many
    segments were added. Dimension them afterwards, or they stay as they are.
    """
    return await _call(_session.convert_sketch_entities, sketch, edges, chain)


@tool(domain="parts.sketch")
async def offset_sketch_entities(sketch: str, segments: list, distance_mm: float,
                                 both_directions: bool = False, chain: bool = True,
                                 construction: bool = False) -> dict:
    """Offset sketch segments by a distance (Offset Entities).

    segments: read_sketch indices. chain offsets the connected chain with them,
    so an outline keeps its shape at the new distance (a wall thickness);
    both_directions offsets both ways; construction makes the copies
    construction geometry. A positive distance offsets to one side, a negative
    one to the other; if the result is on the wrong side, undo it and use the
    other sign. Returns how many segments were added.
    """
    return await _call(_session.offset_sketch_entities, sketch, segments, distance_mm,
                       both_directions, chain, construction)


@tool(domain="parts.sketch")
async def trim_sketch_entities(sketch: str, segment: int, at_mm: list,
                               mode: str = "closest") -> dict:
    """Trim a sketch segment at a point, removing the piece the point lies on.

    segment is the read_sketch index of the segment to trim; at_mm is a model
    point [x, y, z] on the piece to cut away. The segment is trimmed to its
    nearest intersection, as Trim to Closest does: cut an overhanging line back
    to a crossing one, or open an outline at a corner. Only 'closest' is
    supported. Returns the segments before and after, so the change is visible.
    """
    return await _call(_session.trim_sketch_entities, sketch, segment, at_mm, mode)


@tool(domain="parts.sketch")
async def delete_sketch_entities(sketch: str, segments: list) -> dict:
    """Delete sketch segments (lines, arcs, circles, splines) by read_sketch index.

    The relations and dimensions on them go with them, so the sketch may become
    under-defined; a closed profile that loses a side stops being closed. For
    undoing a whole step, delete_feature is safer. Returns how many segments
    were removed and how many remain.
    """
    return await _call(_session.delete_sketch_entities, sketch, segments)


@tool(domain="parts.sketch")
async def add_sketch_entity_dimension(sketch: str, segments: list, kind: str = "diameter",
                                      value: float | None = None, role: str | None = None,
                                      at_mm: list | None = None) -> dict:
    """Dimension an arc, a circle or the angle between two lines.

    kind 'radius'/'diameter' takes one segment (an arc; a diameter needs a full
    circle); 'angle' takes two line segments. at_mm (a model point) says which
    of the angles the dimension text sits in (default: between the lines).
    value drives it -- mm for a radius/diameter, degrees (below 360) for an
    angle. Returns the dimension's name (for set_dimension) and the measured
    value; a dimension that would over-define the sketch is removed again.
    """
    return await _call(_session.add_sketch_entity_dimension, sketch, segments, kind, value,
                       role, at_mm)


@tool(domain="parts.sketch")
async def delete_sketch_relations(sketch: str, relations: list) -> dict:
    """Delete relations of a sketch, by index from list_sketch_relations.

    This is how a shape that is held together the way it was drawn is broken
    apart: delete the symmetric, collinear or coincident relations that tie one
    side to the other, then dimension the side that must move with
    add_sketch_dimension (rather than stacking a cut or a boss to imitate it).
    A dimension is one of the relations: delete it by its index the same way.
    Every index is resolved before anything is deleted, so the list is not
    shifted mid-way. Deleting is not undone when a later step fails: list the
    sketch again and work in small steps. Returns what was deleted, how many
    relations remain, and whether the sketch is still fully defined.
    """
    return await _call(_session.delete_sketch_relations, sketch, relations)


@tool(domain="parts.sketch")
async def add_sketch_dimension(sketch: str, point_mm: list, direction: str = "y",
                               value_mm: float | None = None, from_mm: list | None = None,
                               role: str | None = None) -> dict:
    """Add a driving dimension to a point of a sketch and, with value_mm, drive it.

    point_mm and from_mm are model positions [x, y, z] as read_sketch and
    list_sketch_relations give them (or [x, y] when only one point is there).
    direction 'x'/'y' measures the horizontal/vertical distance from the origin
    (from_mm: from another point); 'aligned' the straight distance between two
    points, i.e. a line's length. A negative x/y puts the point on the other
    side of the origin. Measured in the sketch's own directions: on the Front
    plane that is the model's X/Y. value_mm drives the dimension (unless another
    relation already holds the point: that would over-define the sketch, and the
    dimension is removed and the refusal names it). Without value_mm the
    dimension keeps the measured value. Returns the dimension's name (for
    set_dimension), which way it measures, and where the point is now.
    """
    return await _call(_session.add_sketch_dimension, sketch, point_mm, direction, value_mm,
                       from_mm, role)

# --- session operations -----------------------------------------------------

def add_sketch(s, plane: str, start_mm: list, segments: list, name: str | None = None) -> dict:
    """Draw a chain of lines, arcs and splines on a plane, fully defined (see
    free_sketch): smooth joints get tangent relations, the rest dimensions
    from the origin. Returns the sketch's name for extrude_sketch / cut_sketch,
    its dimensions, the points given (x<i>/y<i> number them) and the plane's
    frame: [u, v] lies at origin_mm + u x_axis + v y_axis."""
    model = s._require_model()
    s._require_part()
    chain = free_sketch.build_chain(start_mm, segments)
    plan = free_sketch.plan_chain(chain)
    if not plan.fully_defined:
        raise SolidWorksError("Could not work out the relations and dimensions for this sketch.")
    ref, label = s._named_plane(plane)
    frame = s._plane_frame(ref)
    model.ClearSelection2(True)
    if not ref.Select2(False, 0):
        raise SolidWorksError(f"Could not select the {label}.")
    before = s._profile_feature_names()
    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sk.InsertSketch(True)
    try:
        drawn = s._draw_chain(sk, chain)
        sketch, definer = s._open_sketch_definer(sk)
        dimensions = definer.define_chain(plan, drawn, s._chain_sketch_points(drawn, chain))
        fully_defined = definer.fully_defined()
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)
    new_names = s._profile_feature_names() - before
    if len(new_names) != 1:
        raise SolidWorksError(f"Could not identify the sketch just drawn (found {len(new_names)} new sketches).")
    sketch_name = new_names.pop()
    if name:
        feature = s._history_feature(sketch_name)
        feature.Name = name
        sketch_name = feature.Name
        dimensions = {role: f"{dim.split('@')[0]}@{sketch_name}" for role, dim in dimensions.items()}
    if not fully_defined:
        raise SolidWorksError(f"{sketch_name} came out under- or over-defined; this is a bug, please report it.")
    return {"ok": True, "sketch": sketch_name, "closed": chain.closed,
            "points_mm": [[round(c, 6) for c in chain.points[i]] for i in chain.user_points],
            "dimensions": dimensions, "fully_defined": True,
            "origin_mm": frame["origin_mm"], "x_axis": frame["x_axis"], "y_axis": frame["y_axis"]}


def _draw_chain(sk, chain) -> list:
    """Draw the chain's segments in the open sketch, with AddToDB so that no
    automatic relation moves them; consecutive segments share their points."""
    drawn = []
    sk.AddToDB = True
    try:
        for k, entity in enumerate(chain.entities):
            if entity[0] == "line":
                (u1, v1), (u2, v2) = chain.points[entity[1]], chain.points[entity[2]]
                segment = sk.CreateLine(mm_to_m(u1), mm_to_m(v1), 0.0, mm_to_m(u2), mm_to_m(v2), 0.0)
            elif entity[0] == "arc":
                (su, sv), (eu, ev), (cu, cv) = (chain.points[i] for i in entity[1:4])
                segment = sk.CreateArc(mm_to_m(cu), mm_to_m(cv), 0.0, mm_to_m(su), mm_to_m(sv), 0.0,
                                       mm_to_m(eu), mm_to_m(ev), 0.0, entity[4])
            else:
                coords = [mm_to_m(c) for i in entity[1] for c in (*chain.points[i], 0.0)]
                segment = sk.CreateSpline2(win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, coords),
                                           False)
            if not segment:
                raise SolidWorksError(f"SolidWorks could not draw segment {k} ({entity[0]}).")
            drawn.append(segment)
    finally:
        sk.AddToDB = False
    return drawn


def _chain_sketch_points(s, drawn, chain) -> dict:
    """chain point -> the sketch points SolidWorks made there, matched by position."""
    found = {}
    for entity, segment in zip(chain.entities, drawn):
        if entity[0] == "line":
            line = binding.wrap(segment, s._mod.ISketchLine)
            candidates = [line.GetStartPoint2(), line.GetEndPoint2()]
        elif entity[0] == "arc":
            arc = binding.wrap(segment, s._mod.ISketchArc)
            candidates = [arc.GetStartPoint2(), arc.GetEndPoint2(), arc.GetCenterPoint2()]
        else:
            candidates = list(binding.wrap(segment, s._mod.ISketchSpline).GetPoints2() or ())
        for candidate in candidates:
            point = binding.wrap(candidate, s._mod.ISketchPoint)
            at = (m_to_mm(point.X), m_to_mm(point.Y))
            index = next((i for i, p in enumerate(chain.points) if math.dist(p, at) <= 1e-6), None)
            if index is None:
                raise SolidWorksError(f"SolidWorks drew a point at ({at[0]:g}, {at[1]:g}) that the sketch does not have.")
            twins = found.setdefault(index, [])
            if all(tuple(t.GetID()) != tuple(point.GetID()) for t in twins):
                twins.append(point)
    missing = [chain.points[i] for i in range(len(chain.points)) if i not in found]
    if missing:
        raise SolidWorksError(f"SolidWorks did not draw the points {missing}.")
    return found


def _plane_frame(s, plane) -> dict:
    """How a sketch on `plane` lies in the model: origin (mm), normal and the
    sketch's x and y axes as unit vectors."""
    model = s._model
    model.ClearSelection2(True)
    if not plane.Select2(False, 0):
        raise SolidWorksError(f"Could not select '{plane.Name}'.")
    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sketch = s._open_face_sketch(sk, plane.Name)
    try:
        to_model = binding.wrap(binding.wrap(sketch.ModelToSketchTransform, s._mod.IMathTransform).Inverse(),
                                s._mod.IMathTransform)
        origin = s._to_model_mm(to_model, 0.0, 0.0, 0.0)
        # a metre along each sketch axis keeps the rounded millimetres precise
        axes = [[round((c - o) / 1000.0, 6) + 0.0 for c, o in zip(s._to_model_mm(to_model, *unit), origin)]
                for unit in ((1.0, 0.0, 0.0), (0.0, 1.0, 0.0), (0.0, 0.0, 1.0))]
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)  # an empty sketch is dropped again
    return {"origin_mm": origin, "x_axis": axes[0], "y_axis": axes[1], "normal": axes[2]}


def _sketch_by_name(s, name: str):
    """A sketch of the current part by name, also one absorbed by a feature."""
    s._require_part()
    sketches = [candidate for feat in s._iter_features() for candidate in [feat, *s._sub_features(feat)]
                if candidate.GetTypeName2() == "ProfileFeature"]
    for sketch in sketches:
        if sketch.Name == name:
            return sketch
    names = sorted({s.Name for s in sketches})
    raise SolidWorksError(f"No sketch '{name}' in the part (there are: {', '.join(names) or 'none'}).")


@_reads_only
def read_sketch(s, name: str) -> dict:
    """A sketch of the current part read back in MODEL coordinates (mm): its
    lines, arcs, circles and splines (construction ones marked), its
    dimensions, and whether it is fully defined. For checking a design
    against fixed points before building on it.
    """
    feature = s._sketch_by_name(name)
    sketch = binding.wrap(feature.GetSpecificFeature2(), s._mod.ISketch)
    to_model = binding.wrap(binding.wrap(sketch.ModelToSketchTransform, s._mod.IMathTransform).Inverse(),
                            s._mod.IMathTransform)
    segments = [s._segment_entry(s, to_model) for s in sketch.GetSketchSegments() or ()]
    status = sketch.GetConstrainedStatus()
    return {"ok": True, "name": feature.Name, "fully_defined": status == SW_FULLY_CONSTRAINED,
            "status": SKETCH_STATUSES.get(status, f"status {status}"), "segments": segments,
            "dimensions": s._dimension_entries(feature)}


def _segment_entry(s, segment_dispatch, to_model) -> dict:
    segment = binding.wrap(segment_dispatch, s._mod.ISketchSegment)
    kind = segment.GetType()
    entry = {"construction": bool(segment.ConstructionGeometry)}

    def point(dispatch):
        p = binding.wrap(dispatch, s._mod.ISketchPoint)
        return s._to_model_mm(to_model, p.X, p.Y, p.Z)

    if kind == SW_SKETCH_LINE:
        line = binding.wrap(segment_dispatch, s._mod.ISketchLine)
        entry.update(type="line", start_mm=point(line.GetStartPoint2()), end_mm=point(line.GetEndPoint2()))
    elif kind == SW_SKETCH_ARC:
        arc = binding.wrap(segment_dispatch, s._mod.ISketchArc)
        circle = bool(arc.IsCircle())
        entry.update(type="circle" if circle else "arc", centre_mm=point(arc.GetCenterPoint2()),
                     radius_mm=round(m_to_mm(arc.GetRadius()), 4))
        if not circle:
            entry.update(start_mm=point(arc.GetStartPoint2()), end_mm=point(arc.GetEndPoint2()))
    else:
        names = {SW_SKETCH_SPLINE: "spline", SW_SKETCH_TEXT: "text"}
        entry.update(type=names.get(kind, f"segment type {kind}"), length_mm=round(m_to_mm(segment.GetLength()), 4))
    return entry


def _to_model_mm(s, transform, x_m, y_m, z_m) -> list:
    mathutil = binding.wrap(s._sw.GetMathUtility(), s._mod.IMathUtility)
    coords = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [x_m, y_m, z_m])
    moved = binding.wrap(binding.wrap(mathutil.CreatePoint(coords), s._mod.IMathPoint).MultiplyTransform(transform),
                         s._mod.IMathPoint)
    return [round(m_to_mm(c), 4) + 0.0 for c in moved.ArrayData]


def _sketch_transforms(s, sketch) -> tuple:
    """(sketch -> model, model -> sketch) IMathTransform for the sketch."""
    model_to_sketch = binding.wrap(sketch.ModelToSketchTransform, s._mod.IMathTransform)
    return model_to_sketch.Inverse(), model_to_sketch


def _sketch_points_model(s, sketch, to_model) -> list:
    """(ISketchPoint, [x, y, z] in model mm) for every point of the sketch."""
    points = []
    for dispatch in sketch.GetSketchPoints2() or ():
        point = binding.wrap(dispatch, s._mod.ISketchPoint)
        points.append((point, s._to_model_mm(to_model, point.X, point.Y, point.Z)))
    return points


def _sketch_point_at(s, sketch, to_model, where_mm, label: str) -> tuple:
    """The sketch point at a model position [x, y] or [x, y, z] in mm, and the point."""
    try:
        wanted = [float(value) for value in where_mm]
    except (TypeError, ValueError):
        raise SolidWorksError(f"{label} must be [x, y] or [x, y, z] in mm (got {where_mm!r}).")
    if len(wanted) not in (2, 3):
        raise SolidWorksError(f"{label} must be [x, y] or [x, y, z] in mm (got {where_mm!r}).")
    matches = [(point, at) for point, at in s._sketch_points_model(sketch, to_model)
               if all(abs(a - w) <= s._POINT_TOLERANCE_MM for a, w in zip(at, wanted))]
    if len(matches) == 1:
        return matches[0]
    if not matches:
        raise SolidWorksError(
            f"No sketch point within {s._POINT_TOLERANCE_MM:g} mm of {label} {wanted}: read_sketch "
            "lists a sketch's points as its segments' ends and centres.")
    if len(wanted) == 2:
        raise SolidWorksError(f"{len(matches)} sketch points lie at {label} {wanted}; give [x, y, z] "
                              "to say which one (read_sketch gives it).")
    raise SolidWorksError(f"{len(matches)} sketch points lie at {label} {wanted}; the sketch has "
                          "coincident points there.")


def _sketch_point_by_id(s, sketch, point):
    """The same sketch point again, found by its persistent ID after a rebuild."""
    wanted = tuple(point.GetID())
    for dispatch in sketch.GetSketchPoints2() or ():
        candidate = binding.wrap(dispatch, s._mod.ISketchPoint)
        if tuple(candidate.GetID()) == wanted:
            return candidate
    return None


def _sketch_segment_entries(s, sketch, to_model) -> list:
    """(dispatch, _segment_entry geometry) for each segment, in read_sketch order."""
    return [(segment, s._segment_entry(segment, to_model))
            for segment in sketch.GetSketchSegments() or ()]


def _sketch_segments_model(s, sketch, to_model) -> list:
    return [entry for _, entry in s._sketch_segment_entries(sketch, to_model)]


def _segment_index(segments: list, start: list, end: list):
    """The read_sketch index of the line with these ends, or None."""
    for index, segment in enumerate(segments):
        if segment.get("type") != "line":
            continue
        if all(abs(a - b) <= 1e-4 for a, b in zip(segment["start_mm"], start)) and \
                all(abs(a - b) <= 1e-4 for a, b in zip(segment["end_mm"], end)):
            return index
    return None


def _relation_entities(s, relation, to_model, segments) -> list:
    """The relation's entities, typed by GetEntitiesType (the dispatches themselves
    carry no early-binding type info)."""
    entities = list(relation.GetEntities() or ())
    kinds = list(relation.GetEntitiesType() or ())
    if len(kinds) != len(entities):
        kinds = [None] * len(entities)
    return [s._relation_entity(entity, kind, to_model, segments)
            for kind, entity in zip(kinds, entities)]


def _relation_entity(s, entity, kind, to_model, segments) -> dict:
    """What one entity of a relation is, in model mm, for the agent to recognise."""
    if kind == 3:  # line
        line = binding.wrap(entity, s._mod.ISketchLine)
        start_point = binding.wrap(line.GetStartPoint2(), s._mod.ISketchPoint)
        end_point = binding.wrap(line.GetEndPoint2(), s._mod.ISketchPoint)
        start = s._to_model_mm(to_model, start_point.X, start_point.Y, start_point.Z)
        end = s._to_model_mm(to_model, end_point.X, end_point.Y, end_point.Z)
        entry = {"kind": "line", "start_mm": start, "end_mm": end}
        index = s._segment_index(segments, start, end)
        if index is not None:
            entry["segment_index"] = index
        return entry
    if kind == 2:  # point
        point = binding.wrap(entity, s._mod.ISketchPoint)
        return {"kind": "point", "at_mm": s._to_model_mm(to_model, point.X, point.Y, point.Z)}
    if kind == 4:  # arc/circle
        arc = binding.wrap(entity, s._mod.ISketchArc)
        centre = binding.wrap(arc.GetCenterPoint2(), s._mod.ISketchPoint)
        return {"kind": "arc", "centre_mm": s._to_model_mm(to_model, centre.X, centre.Y, centre.Z),
                "radius_mm": round(m_to_mm(arc.GetRadius()), 4)}
    entry = {"kind": s._RELATION_ENTITY_KINDS.get(kind, f"type {kind}")}
    try:
        name = entity.Name
    except Exception:  # the dispatch has no type info to resolve the property
        name = None
    if name:
        entry["name"] = name
    return entry


def _relation_dimension(s, relation):
    """The dimension a relation carries, as _dimension_entries gives it, or None."""
    try:
        display = binding.wrap(relation.GetDisplayDimension(), s._mod.IDisplayDimension)
        if display is None:
            return None
        dimension = binding.wrap(display.GetDimension2(0), s._mod.IDimension)
    except pythoncom.com_error:
        return None
    angular = display.GetType() == SW_ANGULAR_DIMENSION
    value = dimension.SystemValue
    return {"name": dimension.GetNameForSelection(),
            "value": round(math.degrees(value) if angular else m_to_mm(value), 6),
            "unit": "deg" if angular else "mm",
            "driving": dimension.DrivenState == SW_DIMENSION_DRIVING}


def _relation_entry(s, relation, to_model, segments, index: int) -> dict:
    kind = relation.GetRelationType()
    entry = {"index": index, "type": SKETCH_RELATION_TYPES.get(kind, f"relation {kind}"),
             "suppressed": bool(relation.Suppressed),
             "entities": s._relation_entities(relation, to_model, segments)}
    dimension = s._relation_dimension(relation)
    if dimension:
        entry["dimension"] = dimension
    return entry


@_reads_only
def list_sketch_relations(s, sketch: str) -> dict:
    """Every relation of a sketch, numbered for delete_sketch_relations.

    Each relation gives its type in SolidWorks' words, whether it is suppressed,
    and the geometry it holds (lines with their ends and read_sketch index,
    points with their position, planes by name); a dimension (distance, radius,
    diameter, ...) gives its name and value too. Reads without making the
    document active, so a person working in SolidWorks keeps their window.
    """
    feature = s._sketch_by_name(sketch)
    shape = binding.wrap(feature.GetSpecificFeature2(), s._mod.ISketch)
    to_model, _ = s._sketch_transforms(shape)
    segments = s._sketch_segments_model(shape, to_model)
    manager = binding.wrap(shape.RelationManager, s._mod.ISketchRelationManager)
    relations = [s._relation_entry(binding.wrap(dispatch, s._mod.ISketchRelation),
                                      to_model, segments, index)
                 for index, dispatch in enumerate(manager.GetRelations(SW_RELATIONS_ALL) or (), 1)]
    status = shape.GetConstrainedStatus()
    return {"ok": True, "sketch": feature.Name, "fully_defined": status == SW_FULLY_CONSTRAINED,
            "status": SKETCH_STATUSES.get(status, f"status {status}"),
            "relations": relations, "dimensions": s._dimension_entries(feature)}


@contextlib.contextmanager
def _editing_sketch(s, feature):
    """Open an existing sketch for editing and close it again, also on failure."""
    model = s._model
    model.ClearSelection2(True)
    if not feature.Select2(False, 0):
        raise SolidWorksError(f"Could not select the sketch '{feature.Name}' to edit it.")
    model.EditSketch()
    manager = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    shape = binding.wrap(manager.ActiveSketch, s._mod.ISketch)
    if shape is None:
        raise SolidWorksError(f"SolidWorks did not open the sketch '{feature.Name}' for editing.")
    try:
        yield shape, binding.wrap(shape.RelationManager, s._mod.ISketchRelationManager)
    finally:
        model.ClearSelection2(True)
        manager.InsertSketch(True)


def delete_sketch_relations(s, sketch: str, relations: list) -> dict:
    """Delete relations of a sketch by their index from list_sketch_relations.

    This is how a shared shape is broken apart: delete the symmetric, collinear
    or coincident relations that tie one side to the other, then dimension the
    side that must move with add_sketch_dimension. Deleting a dimension is done
    the same way: it appears among the relations, with its name and value.
    Deleting is not rolled back when a later step fails, so list the sketch
    again after it and work in small steps.
    """
    indices = s._relation_indices(relations)
    feature = s._sketch_by_name(sketch)
    deleted, kept = [], []
    with s._editing_sketch(feature) as (shape, manager):
        to_model, _ = s._sketch_transforms(shape)
        segments = s._sketch_segments_model(shape, to_model)
        all_relations = list(manager.GetRelations(SW_RELATIONS_ALL) or ())
        for index in indices:
            if index > len(all_relations):
                raise SolidWorksError(
                    f"'{feature.Name}' has {len(all_relations)} relation(s); there is no {index}. "
                    "List them again: list_sketch_relations numbers them in order.")
        # Resolve every relation before deleting any: each deletion shifts the indices.
        chosen = [(index, binding.wrap(all_relations[index - 1], s._mod.ISketchRelation))
                  for index in indices]
        entries = {index: s._relation_entry(relation, to_model, segments, index)
                   for index, relation in chosen}
        for index, relation in chosen:
            (deleted if manager.DeleteRelation(relation) else kept).append(entries[index])
        rebuilt = bool(s._model.ForceRebuild3(False))
        status = shape.GetConstrainedStatus()
    if kept:
        def named(items):
            return ", ".join(f"{item['index']} ({item['type']})" for item in items)
        raise SolidWorksError(
            f"SolidWorks kept relation(s) {named(kept)} of '{feature.Name}' and deleted {named(deleted) or 'none'}. "
            f"The sketch is now {SKETCH_STATUSES.get(status, f'status {status}')}; list it again before going on.")
    return {"ok": True, "sketch": feature.Name, "deleted": deleted, "removed": len(deleted),
            "remaining": len(all_relations) - len(deleted), "rebuilt": rebuilt,
            "fully_defined": status == SW_FULLY_CONSTRAINED,
            "status": SKETCH_STATUSES.get(status, f"status {status}")}


def _relation_indices(relations) -> list:
    """The index list a caller gave, checked: whole numbers, from 1, each once."""
    if isinstance(relations, int) and not isinstance(relations, bool):
        relations = [relations]
    if not relations:
        raise SolidWorksError("Give at least one relation index (list_sketch_relations numbers them).")
    indices = []
    for value in relations:
        if isinstance(value, bool) or not isinstance(value, int):
            raise SolidWorksError(f"Relation indices are whole numbers (got {value!r}).")
        if value < 1:
            raise SolidWorksError(f"Relation indices start at 1 (got {value}).")
        if value in indices:
            raise SolidWorksError(f"Relation {value} is given twice; give each once.")
        indices.append(value)
    return indices


def _delete_dimension_relation(s, sketch, dimension_name: str) -> bool:
    """Delete the relation behind a dimension (undo an added dimension); True if gone."""
    manager = binding.wrap(sketch.RelationManager, s._mod.ISketchRelationManager)
    for dispatch in manager.GetRelations(SW_RELATIONS_ALL) or ():
        relation = binding.wrap(dispatch, s._mod.ISketchRelation)
        dimension = s._relation_dimension(relation)
        if dimension and dimension["name"] == dimension_name:
            return bool(manager.DeleteRelation(relation))
    return False


def add_sketch_dimension(s, sketch: str, point_mm: list, direction: str = "y",
                         value_mm: float | None = None, from_mm: list | None = None,
                         role: str | None = None) -> dict:
    """Dimension a sketch point from the origin (or another point) and drive it.

    point_mm and from_mm are model positions [x, y, z] (as read_sketch and
    list_sketch_relations give them), or [x, y] when only one point is there.
    direction 'x'/'y' measures the horizontal/vertical distance, 'aligned' the
    straight one (two points: a line's length). The dimension is measured in
    the sketch's own directions -- for a sketch on the Front plane that is the
    model's X/Y. value_mm drives it (a negative x/y puts the point on the other
    side of the origin); without it the dimension keeps the measured value.
    Returns the dimension's name (for set_dimension) and where the point is now.
    """
    direction = str(direction).lower()
    if direction not in s._DIMENSION_DIRECTIONS:
        raise SolidWorksError(f"direction must be 'x', 'y' or 'aligned' (got {direction!r}).")
    if value_mm is not None and not isinstance(value_mm, (int, float)):
        raise SolidWorksError(f"value_mm must be a number (got {value_mm!r}).")
    feature = s._sketch_by_name(sketch)
    # Read the dimensions before the sketch opens: an open sketch reports none
    # through its feature. Adding a dimension to an already dimensioned point
    # hands back the dimension that is there, it does not add a second one.
    before_dimensions = {entry["name"] for entry in s._dimension_entries(feature)}
    with s._editing_sketch(feature) as (shape, _):
        status_before = shape.GetConstrainedStatus()
        to_model, _ = s._sketch_transforms(shape)
        point, at = s._sketch_point_at(shape, to_model, point_mm, "point_mm")
        if from_mm is None:
            base = s._origin_point()
        else:
            base, _ = s._sketch_point_at(shape, to_model, from_mm, "from_mm")
        if tuple(point.GetID()) == tuple(base.GetID()):
            raise SolidWorksError("point_mm and from_mm are the same sketch point.")
        u, v, _ = s._sketch_coords(shape, *(mm_to_m(c) for c in at))
        if not (point.Select4(False, None) and base.Select4(True, None)):
            raise SolidWorksError(f"Could not select the point at {at} mm and what to measure it from.")
        add = {"x": s._model.AddHorizontalDimension2,
               "y": s._model.AddVerticalDimension2,
               "aligned": s._model.AddDimension2}[direction]
        display = add(u + s._DIMENSION_TEXT_OFFSET_M, v + s._DIMENSION_TEXT_OFFSET_M, 0.0)
        if display is None:
            raise SolidWorksError(
                f"SolidWorks refused a {s._DIMENSION_DIRECTIONS[direction]} dimension at {at} mm. The point is "
                "probably already defined there: list_sketch_relations shows the relations and dimensions "
                "that hold it, and one of them can be deleted first.")
        dimension = binding.wrap(binding.wrap(display, s._mod.IDisplayDimension).GetDimension2(0),
                                 s._mod.IDimension)
        name = dimension.GetNameForSelection()
        if name in before_dimensions:
            raise SolidWorksError(
                f"'{feature.Name}' already dimensions that point with '{name}', so nothing was added. "
                "Change it with set_dimension, or delete it first (list_sketch_relations gives its index).")
        if role:
            dimension.Name = role
            name = dimension.GetNameForSelection()
        s._model.ForceRebuild3(False)  # a redundant dimension only shows as over defined after a rebuild
        status = shape.GetConstrainedStatus()
        if status == SW_OVER_DEFINED and status_before != SW_OVER_DEFINED:
            removed = s._delete_dimension_relation(shape, name)
            raise SolidWorksError(
                f"Adding the dimension '{name}' made the sketch over defined, so it "
                f"{'was removed' if removed else 'could not be removed'}. Delete the relation or dimension "
                "that already holds the point (list_sketch_relations) and add this one instead.")
        rebuilt = None
        if value_mm is not None:
            rebuilt = s._write_dimension(dimension, mm_to_m(value_mm))
            if abs(abs(dimension.SystemValue) - abs(mm_to_m(value_mm))) >= 1e-9:
                removed = s._delete_dimension_relation(shape, name)
                raise SolidWorksError(
                    f"'{name}' kept its value {m_to_mm(abs(dimension.SystemValue)):g} mm instead of "
                    f"{value_mm:g} mm and {'was removed' if removed else 'could not be removed'}: "
                    "another relation or dimension holds the point, or SolidWorks cannot solve it there.")
        after = s._sketch_point_by_id(shape, point)
        if after is None:
            raise SolidWorksError(f"The point at {at} mm disappeared from '{feature.Name}' while "
                                  "dimensioning it.")
        if from_mm is None:
            base_after = s._origin_point()
        else:
            base_after = s._sketch_point_by_id(shape, base)
            if base_after is None:
                raise SolidWorksError(f"The point to measure from disappeared from '{feature.Name}'.")
        delta = {"x": after.X - base_after.X, "y": after.Y - base_after.Y,
                 "aligned": math.hypot(after.X - base_after.X, after.Y - base_after.Y)}[direction]
        if value_mm is not None and abs(delta - mm_to_m(value_mm)) > 1e-6:
            removed = s._delete_dimension_relation(shape, name)
            raise SolidWorksError(
                f"'{name}' reads {m_to_mm(delta):g} mm between the points, not {value_mm:g} mm; it "
                f"{'was removed' if removed else 'could not be removed'}. read_sketch shows where the "
                "geometry is now.")
        status = shape.GetConstrainedStatus()
        at_after = s._to_model_mm(to_model, after.X, after.Y, after.Z)
        return {"ok": True, "sketch": feature.Name, "dimension": name,
                "direction": s._DIMENSION_DIRECTIONS[direction], "value_mm": round(m_to_mm(delta), 6),
                "at_mm": at_after, "rebuilt": rebuilt,
                "fully_defined": status == SW_FULLY_CONSTRAINED,
                "status": SKETCH_STATUSES.get(status, f"status {status}")}


def _sketch_entity(s, sketch, to_model, segments, selector, label: str) -> tuple:
    """(dispatch, 'segment'|'point', segment type, entry) for one entity selector.

    A selector is a segment index (read_sketch order), a model point
    [x, y, z] or [x, y], or 'origin'.
    """
    if isinstance(selector, bool):
        raise SolidWorksError(f"{label} must be a segment index, a point [x, y, z] or 'origin'.")
    if isinstance(selector, int):
        if not 0 <= selector < len(segments):
            raise SolidWorksError(
                f"{label} {selector} is not a segment of this sketch (0..{len(segments) - 1}); "
                "read_sketch lists them in that order.")
        dispatch, entry = segments[selector]
        segment = binding.wrap(dispatch, s._mod.ISketchSegment)
        return dispatch, "segment", int(segment.GetType()), entry
    if isinstance(selector, str) and selector.strip().lower() == "origin":
        return s._origin_point(), "point", None, {"kind": "point", "at_mm": [0.0, 0.0, 0.0]}
    if isinstance(selector, (list, tuple)):
        point, at = s._sketch_point_at(sketch, to_model, selector, label)
        return point, "point", None, {"kind": "point", "at_mm": at}
    raise SolidWorksError(f"{label} must be a segment index (read_sketch), a point [x, y, z] or "
                          f"'origin' (got {selector!r}).")


def _segment_indices(segments, count: int) -> list:
    """The 0-based segment index list a caller gave, checked."""
    if isinstance(segments, int) and not isinstance(segments, bool):
        segments = [segments]
    if not segments:
        raise SolidWorksError("Give at least one segment index (read_sketch lists them, starting at 0).")
    indices = []
    for value in segments:
        if isinstance(value, bool) or not isinstance(value, int):
            raise SolidWorksError(f"Segment indices are whole numbers (got {value!r}).")
        if not 0 <= value < count:
            raise SolidWorksError(f"Segment {value} is not in this sketch (0..{count - 1}); read_sketch "
                                  "lists them in that order.")
        if value in indices:
            raise SolidWorksError(f"Segment {value} is given twice; give each once.")
        indices.append(value)
    return indices


def _entity_array(objects):
    """The SAFEARRAY of dispatch pointers AddRelation expects."""
    return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH,
                                   [obj._oleobj_ for obj in objects])


def _relation_kind(cls, name: str, resolved: list) -> int:
    """The swConstraintType_e to add, checking what each relation accepts."""
    kinds = [item[1] for item in resolved]
    types = [item[2] for item in resolved]

    def need(condition: bool, why: str) -> None:
        if not condition:
            raise SolidWorksError(f"A {name} relation {why}.")

    if name in ("horizontal", "vertical"):
        if len(resolved) == 1:
            need(kinds[0] == "segment" and types[0] == SW_SKETCH_LINE,
                 "takes one line, or two points")
            return cls._SKETCH_RELATIONS[name][0]
        need(all(kind == "point" for kind in kinds), "takes one line, or two points")
        return (SW_CONSTRAINT_HORIZONTAL_POINTS if name == "horizontal"
                else SW_CONSTRAINT_VERTICAL_POINTS)
    if name == "symmetric":
        need(kinds[2] == "segment" and types[2] == SW_SKETCH_LINE,
             "takes two entities and, third, the line they mirror about")
    elif name == "midpoint":
        need(sorted(kinds) == ["point", "segment"], "takes one point and one line")
    elif name == "merge-points":
        need(all(kind == "point" for kind in kinds), "takes two points")
    elif name == "concentric":
        need(all(kind == SW_SKETCH_ARC for kind in types), "takes two arcs or circles")
    elif name in ("parallel", "perpendicular", "collinear"):
        need(all(kind == SW_SKETCH_LINE for kind in types), "takes lines")
    return cls._SKETCH_RELATIONS[name][0]


def add_sketch_relation(s, sketch: str, relation: str, entities: list) -> dict:
    """Add a relation between entities of an existing sketch.

    entities: a list of segment indices (read_sketch order), model points
    [x, y, z], or 'origin'. relation: coincident, collinear, parallel,
    perpendicular, tangent, concentric, equal, midpoint, symmetric (two
    entities and the line they mirror about), horizontal, vertical, fixed or
    merge-points. A relation SolidWorks refuses is an error, not a silent
    no-op; one that would over-define the sketch is removed again.
    """
    name = str(relation or "").strip().lower().replace("_", "-")
    if name not in s._SKETCH_RELATIONS:
        raise SolidWorksError(f"Unknown relation '{relation}'. Use one of: "
                              f"{', '.join(sorted(s._SKETCH_RELATIONS))}.")
    if not isinstance(entities, (list, tuple)) or not entities:
        raise SolidWorksError("entities must be a list: segment indices, [x, y, z] points, or 'origin'.")
    minimum, maximum = s._SKETCH_RELATIONS[name][1:]
    if len(entities) < minimum or (maximum is not None and len(entities) > maximum):
        wanted = (f"at least {minimum}" if maximum is None
                  else f"{minimum}" if minimum == maximum else f"{minimum} or {maximum}")
        raise SolidWorksError(f"A {name} relation takes {wanted} entities (got {len(entities)}).")
    feature = s._sketch_by_name(sketch)
    with s._editing_sketch(feature) as (shape, manager):
        status_before = shape.GetConstrainedStatus()
        to_model, _ = s._sketch_transforms(shape)
        segments = s._sketch_segment_entries(shape, to_model)
        resolved = [s._sketch_entity(shape, to_model, segments, selector, f"entities[{index}]")
                    for index, selector in enumerate(entities)]
        kind = s._relation_kind(name, resolved)
        s._model.ClearSelection2(True)
        created = manager.AddRelation(s._entity_array([item[0] for item in resolved]), kind)
        if created is None:
            raise SolidWorksError(
                f"SolidWorks refused a {name} relation between {len(resolved)} entities. The sketch may "
                "already be over defined, or these entities do not allow it; list_sketch_relations shows "
                "what already holds them.")
        s._model.ForceRebuild3(False)
        status = shape.GetConstrainedStatus()
        if status == SW_OVER_DEFINED and status_before != SW_OVER_DEFINED:
            manager.DeleteRelation(created)
            raise SolidWorksError(f"A {name} relation between those entities would over define the "
                                  "sketch; it was removed.")
    return {"ok": True, "sketch": feature.Name, "relation": name,
            "entities": [item[3] for item in resolved],
            "fully_defined": status == SW_FULLY_CONSTRAINED,
            "status": SKETCH_STATUSES.get(status, f"status {status}")}


def convert_sketch_entities(s, sketch: str, edges: str = "all", chain: bool = False) -> dict:
    """Convert model edges into an existing sketch (Convert Entities), as on-edge
    entities that follow the body: select edges with the same selectors as
    add_fillet ('+z:outline', 'x'/'y'/'z', 'feature:Boss', indices), project them
    onto the sketch plane. chain carries the conversion along tangent edges.
    """
    feature = s._sketch_by_name(sketch)
    body = s._solid_body()
    with s._editing_sketch(feature) as (shape, _):
        before = len(shape.GetSketchSegments() or ())
        selected = s._select_edges(body, edges)
        if selected == 0:
            raise SolidWorksError(f"No edge of the part matches '{edges}'.")
        sketcher = binding.wrap(s._model.SketchManager, s._mod.ISketchManager)
        sketcher.SketchUseEdge2(bool(chain))
        segments = list(shape.GetSketchSegments() or ())
        status = shape.GetConstrainedStatus()
    added = len(segments) - before
    if added <= 0:
        raise SolidWorksError(f"SolidWorks converted no edge of '{edges}' into '{feature.Name}': is the "
                              "sketch on a plane the edges can be projected onto?")
    return {"ok": True, "sketch": feature.Name, "edges_selected": selected, "segments_added": added,
            "segments": len(segments), "fully_defined": status == SW_FULLY_CONSTRAINED,
            "status": SKETCH_STATUSES.get(status, f"status {status}")}


def offset_sketch_entities(s, sketch: str, segments: list, distance_mm: float,
                           both_directions: bool = False, chain: bool = True,
                           construction: bool = False) -> dict:
    """Offset sketch segments by a distance (Offset Entities).

    segments: read_sketch indices; chain offsets the connected chain with
    them. A positive distance offsets to one side, a negative one to the
    other (reverse it if the first result is on the wrong side); both_directions
    offsets both ways. construction makes the copies construction geometry.
    """
    if not isinstance(distance_mm, (int, float)) or distance_mm == 0:
        raise SolidWorksError(f"distance_mm must be a non-zero number (got {distance_mm!r}).")
    feature = s._sketch_by_name(sketch)
    with s._editing_sketch(feature) as (shape, _):
        to_model, _ = s._sketch_transforms(shape)
        entries = s._sketch_segment_entries(shape, to_model)
        indices = s._segment_indices(segments, len(entries))
        s._model.ClearSelection2(True)
        for index in indices:
            binding.wrap(entries[index][0], s._mod.ISketchSegment).Select4(True, None)
        sketcher = binding.wrap(s._model.SketchManager, s._mod.ISketchManager)
        sketcher.SketchOffset2(mm_to_m(distance_mm), bool(both_directions), bool(chain), False,
                               bool(construction), False)
        count = len(shape.GetSketchSegments() or ())
        status = shape.GetConstrainedStatus()
    added = count - len(entries)
    if added <= 0:
        raise SolidWorksError(
            f"SolidWorks offset no segment of '{feature.Name}' by {distance_mm:g} mm. A closed profile "
            "offset inward past its centre, or a chain that is not connected, cannot be offset.")
    return {"ok": True, "sketch": feature.Name, "segments_offset": len(indices), "segments_added": added,
            "segments": count, "fully_defined": status == SW_FULLY_CONSTRAINED,
            "status": SKETCH_STATUSES.get(status, f"status {status}")}


def trim_sketch_entities(s, sketch: str, segment: int, at_mm: list,
                         mode: str = "closest") -> dict:
    """Trim a sketch segment at a point, removing the piece the point lies on.

    segment is the read_sketch index of the segment to trim; at_mm is a model
    point [x, y, z] on the piece to cut away. The segment is trimmed to its
    nearest intersection, as Trim to Closest does: cut an overhanging line
    back to a crossing one, or open a closed outline at a corner. Only
    'closest' is supported.
    """
    if str(mode).strip().lower() != "closest":
        raise SolidWorksError("mode must be 'closest': give the point on the piece to cut away.")
    if not isinstance(at_mm, (list, tuple)) or len(at_mm) != 3:
        raise SolidWorksError("at_mm must be [x, y, z] in model mm, a point on the piece to remove.")
    feature = s._sketch_by_name(sketch)
    with s._editing_sketch(feature) as (shape, _):
        to_model, _ = s._sketch_transforms(shape)
        entries = s._sketch_segment_entries(shape, to_model)
        index = s._segment_indices(segment, len(entries))[0]
        dispatch, _ = entries[index]
        binding.wrap(dispatch, s._mod.ISketchSegment).Select4(True, None)
        u, v, _ = s._sketch_coords(shape, *(mm_to_m(value) for value in at_mm))
        before = [entry for _, entry in entries]
        sketcher = binding.wrap(s._model.SketchManager, s._mod.ISketchManager)
        sketcher.SketchTrim(0, u, v, 0.0)
        after = [s._segment_entry(segment_dispatch, to_model)
                 for segment_dispatch in shape.GetSketchSegments() or ()]
        status = shape.GetConstrainedStatus()
    if after == before:
        raise SolidWorksError(
            f"Nothing was trimmed: {at_mm} mm is not on segment {index} of '{feature.Name}', or it has "
            "no intersection to trim to. read_sketch gives the segment's ends; give a point inside the "
            "piece to remove.")
    return {"ok": True, "sketch": feature.Name, "segment": index,
            "segments_before": len(before), "segments_after": len(after),
            "segments": after, "fully_defined": status == SW_FULLY_CONSTRAINED,
            "status": SKETCH_STATUSES.get(status, f"status {status}")}


def delete_sketch_entities(s, sketch: str, segments: list) -> dict:
    """Delete sketch segments (lines, arcs, circles, splines) by read_sketch index.

    Deleting a segment removes the relations and dimensions on it with it, so
    the sketch may become under-defined; list_sketch_relations shows what is
    left. A closed profile that loses a side stops being closed.
    """
    feature = s._sketch_by_name(sketch)
    with s._editing_sketch(feature) as (shape, _):
        to_model, _ = s._sketch_transforms(shape)
        entries = s._sketch_segment_entries(shape, to_model)
        indices = s._segment_indices(segments, len(entries))
        s._model.ClearSelection2(True)
        for index in indices:
            binding.wrap(entries[index][0], s._mod.ISketchSegment).Select4(True, None)
        before = len(entries)
        s._model.EditDelete()
        count = len(shape.GetSketchSegments() or ())
        status = shape.GetConstrainedStatus()
    removed = before - count
    if removed <= 0:
        raise SolidWorksError(f"SolidWorks deleted no segment of '{feature.Name}'.")
    return {"ok": True, "sketch": feature.Name, "removed": removed, "segments": count,
            "fully_defined": status == SW_FULLY_CONSTRAINED,
            "status": SKETCH_STATUSES.get(status, f"status {status}")}


def _sketch_line_midpoint_uv(s, lines) -> tuple:
    """The middle between the midpoints of some lines, in sketch metres."""
    midpoints = []
    for dispatch in lines:
        line = binding.wrap(dispatch, s._mod.ISketchLine)
        start = binding.wrap(line.GetStartPoint2(), s._mod.ISketchPoint)
        end = binding.wrap(line.GetEndPoint2(), s._mod.ISketchPoint)
        midpoints.append(((start.X + end.X) / 2, (start.Y + end.Y) / 2))
    return (sum(point[0] for point in midpoints) / len(midpoints),
            sum(point[1] for point in midpoints) / len(midpoints))


def add_sketch_entity_dimension(s, sketch: str, segments: list, kind: str = "diameter",
                                value: float | None = None, role: str | None = None,
                                at_mm: list | None = None) -> dict:
    """Dimension an arc, a circle or the angle between two lines in a sketch.

    kind 'radius'/'diameter' takes one segment (an arc or circle; a diameter
    needs a full circle); 'angle' takes two line segments, and at_mm (a model
    point) says which of the angles the dimension text sits in (default:
    between the two lines). value drives it -- mm for a radius/diameter,
    degrees for an angle. Returns the dimension's name (for set_dimension)
    and the measured value; a redundant dimension is removed again.
    """
    kind = str(kind).strip().lower()
    if kind not in ("radius", "diameter", "angle"):
        raise SolidWorksError(f"kind must be 'radius', 'diameter' or 'angle' (got {kind!r}).")
    if value is not None and (not isinstance(value, (int, float)) or value <= 0):
        raise SolidWorksError(f"value must be > 0 (got {value!r}).")
    if kind == "angle" and value is not None and value >= 360:
        raise SolidWorksError(f"an angle takes degrees below 360 (got {value:g}).")
    feature = s._sketch_by_name(sketch)
    before_dimensions = {entry["name"] for entry in s._dimension_entries(feature)}
    with s._editing_sketch(feature) as (shape, _):
        status_before = shape.GetConstrainedStatus()
        to_model, _ = s._sketch_transforms(shape)
        entries = s._sketch_segment_entries(shape, to_model)
        indices = s._segment_indices(segments, len(entries))
        s._model.ClearSelection2(True)
        measured = None
        centre_mm = None
        if kind == "angle":
            if len(indices) != 2:
                raise SolidWorksError(f"an angle dimension takes two line segments (got {len(indices)}).")
            lines = []
            for index in indices:
                dispatch, _ = entries[index]
                segment = binding.wrap(dispatch, s._mod.ISketchSegment)
                if int(segment.GetType()) != SW_SKETCH_LINE:
                    raise SolidWorksError(f"segment {index} is not a line; an angle dimension takes two lines.")
                segment.Select4(True, None)
                lines.append(dispatch)
            if at_mm is None:
                u, v = s._sketch_line_midpoint_uv(lines)
            else:
                if not isinstance(at_mm, (list, tuple)) or len(at_mm) != 3:
                    raise SolidWorksError("at_mm must be [x, y, z] in model mm.")
                u, v, _ = s._sketch_coords(shape, *(mm_to_m(c) for c in at_mm))
            display = s._model.AddDimension2(u, v, 0.0)
            if display is None:
                raise SolidWorksError(
                    "SolidWorks refused an angle dimension between those lines: they are parallel, or "
                    "the sketch is already over defined there.")
            dimension = binding.wrap(binding.wrap(display, s._mod.IDisplayDimension).GetDimension2(0),
                                     s._mod.IDimension)
            if binding.wrap(display, s._mod.IDisplayDimension).GetType() != SW_ANGULAR_DIMENSION:
                name = dimension.GetNameForSelection()
                s._delete_dimension_relation(shape, name)
                raise SolidWorksError("Those two segments made a distance dimension, not an angle; "
                                      "give two lines that meet, or are not parallel.")
        else:
            if len(indices) != 1:
                raise SolidWorksError(f"a {kind} dimension takes one segment (got {len(indices)}).")
            index = indices[0]
            dispatch, _ = entries[index]
            segment = binding.wrap(dispatch, s._mod.ISketchSegment)
            if int(segment.GetType()) != SW_SKETCH_ARC:
                raise SolidWorksError(f"segment {index} is not an arc or circle; a {kind} dimension needs one.")
            arc = binding.wrap(dispatch, s._mod.ISketchArc)
            if kind == "diameter" and not arc.IsCircle():
                raise SolidWorksError("an arc takes a radius, not a diameter.")
            centre = binding.wrap(arc.GetCenterPoint2(), s._mod.ISketchPoint)
            offset = arc.GetRadius() + s._DIMENSION_TEXT_OFFSET_M
            segment.Select4(True, None)
            add = s._model.AddRadialDimension2 if kind == "radius" else s._model.AddDiameterDimension2
            display = add(centre.X + offset, centre.Y + offset, 0.0)
            if display is None:
                raise SolidWorksError(f"SolidWorks refused a {kind} dimension on segment {index}.")
            centre_mm = s._to_model_mm(to_model, centre.X, centre.Y, centre.Z)
            dimension = binding.wrap(binding.wrap(display, s._mod.IDisplayDimension).GetDimension2(0),
                                     s._mod.IDimension)
            measured = round(m_to_mm(arc.GetRadius()) * (2 if kind == "diameter" else 1), 6)
        name = dimension.GetNameForSelection()
        if name in before_dimensions:
            raise SolidWorksError(
                f"'{feature.Name}' already dimensions that with '{name}', so nothing was added. Change it "
                "with set_dimension, or delete it first (list_sketch_relations gives its index).")
        if role:
            dimension.Name = role
            name = dimension.GetNameForSelection()
        s._model.ForceRebuild3(False)
        status = shape.GetConstrainedStatus()
        if status == SW_OVER_DEFINED and status_before != SW_OVER_DEFINED:
            removed = s._delete_dimension_relation(shape, name)
            raise SolidWorksError(
                f"Adding the {kind} dimension '{name}' made the sketch over defined, so it "
                f"{'was removed' if removed else 'could not be removed'}. Delete what already holds it "
                "(list_sketch_relations) and add this one instead.")
        if value is not None:
            s._write_dimension(dimension, math.radians(value) if kind == "angle" else mm_to_m(value))
        if kind == "angle":
            measured = round(math.degrees(dimension.SystemValue), 6)
            if value is not None and abs(measured - value) > 1e-6:
                removed = s._delete_dimension_relation(shape, name)
                raise SolidWorksError(
                    f"'{name}' reads {measured:g} deg, not {value:g}; it "
                    f"{'was removed' if removed else 'could not be removed'}. Another relation may hold "
                    "the lines.")
        else:
            measured = round(m_to_mm(arc.GetRadius()) * (2 if kind == "diameter" else 1), 6)
            wanted = value if kind == "radius" else (value / 2 if value is not None else None)
            if wanted is not None and abs(m_to_mm(arc.GetRadius()) - wanted) > 1e-6:
                removed = s._delete_dimension_relation(shape, name)
                raise SolidWorksError(
                    f"'{name}' measures {measured:g} mm, not {value:g}; the radius is "
                    f"{m_to_mm(arc.GetRadius()):g} mm and it {'was removed' if removed else 'could not be removed'}.")
        status = shape.GetConstrainedStatus()
        result = {"ok": True, "sketch": feature.Name, "kind": kind, "dimension": name,
                  "segments": indices, "fully_defined": status == SW_FULLY_CONSTRAINED,
                  "status": SKETCH_STATUSES.get(status, f"status {status}")}
        if kind == "angle":
            result["value_deg"] = measured
        else:
            result["value_mm"] = measured
            result["centre_mm"] = centre_mm
        return result


def extrude_sketch(s, sketch: str, depth_mm: float | None = None, reverse: bool = False,
                   name: str = "Extrude", up_to: str | None = None) -> dict:
    """Extrude an existing sketch of the current part, by name (one a person
    drew), depth_mm along its normal (reverse=True: the other way), merged
    with the body; or with up_to='next' up to the next face of the part,
    ending on its shape, such as a post into a curved wall, and following
    it when the wall changes; or with up_to='@x,y,z' up to the face through
    that point. The sketch's own dimensions come back."""
    if depth_mm is not None and up_to is not None:
        raise SolidWorksError("Give depth_mm or up_to, not both.")
    if depth_mm is None and up_to is None:
        raise SolidWorksError("extrude_sketch needs depth_mm or up_to='next'.")
    if up_to is not None and up_to != "next" and not str(up_to).strip().startswith("@"):
        raise SolidWorksError(f"Unknown up_to '{up_to}'. Use 'next': up to the next face of the part, or "
                              "'@x,y,z': up to the face through that point.")
    if depth_mm is not None and depth_mm <= 0:
        raise SolidWorksError(f"depth must be > 0 (got {depth_mm}).")
    end_face = s._part_face_at(s._point_selector(up_to)) if up_to not in (None, "next") else None
    defined = s._select_person_sketch(sketch)
    hint = f"Is '{sketch}' a closed profile?" if up_to is None else (
        f"Is '{sketch}' a closed profile with {'that face' if end_face else 'a face of the part'} ahead of it"
        f"{'' if reverse else ' (or behind it: reverse=True)'}?")
    try:
        return s._extrude_sketch(depth_mm, name, defined, hint, reverse=reverse, end_face=end_face)
    except SolidWorksError as exc:
        if up_to != "next":
            raise
        ahead = s._face_ahead(sketch, reverse)
        if ahead is None:
            raise
        # a side of the profile on a face of the part (a strip against a boss) fails 'next' alone
        raise SolidWorksError(f"{exc} Up to next also fails when a side of the profile lies on a face of the "
                              f"part. The face ahead of the profile's middle: up_to='@{ahead}' ends on it.") from exc


def _face_ahead(s, sketch_name: str, reverse: bool) -> str | None:
    """Where a ray from the middle of the sketch, along its extrusion,
    first meets the part: 'x,y,z' in mm for up_to, or None."""
    sketch = binding.wrap(s._sketch_by_name(sketch_name).GetSpecificFeature2(), s._mod.ISketch)
    to_model = binding.wrap(binding.wrap(sketch.ModelToSketchTransform, s._mod.IMathTransform).Inverse(),
                            s._mod.IMathTransform)
    origin = s._to_model_mm(to_model, 0.0, 0.0, 0.0)
    normal = [(c - o) * (-1 if reverse else 1) for c, o in zip(s._to_model_mm(to_model, 0.0, 0.0, 0.001), origin)]
    corners = [s["start_mm"] for s in s.read_sketch(sketch_name)["segments"]
               if "start_mm" in s and not s["construction"]]
    if not corners:
        return None
    middle = [sum(c[i] for c in corners) / len(corners) for i in range(3)]
    model = s._model
    model.ClearSelection2(True)
    extension = binding.wrap(model.Extension, s._mod.IModelDocExtension)
    try:
        if not extension.SelectByRay(*(mm_to_m(c) for c in middle), *normal, mm_to_m(s._ON_FACE_TOLERANCE_MM),
                                     SW_SEL_FACES, False, 0, 0):
            return None
        hit = binding.wrap(model.SelectionManager, s._mod.ISelectionMgr).GetSelectionPoint2(1, -1)
        return ",".join(f"{m_to_mm(c):.3f}" for c in hit[:3])  # well within the 0.01 mm a face is found by
    finally:
        model.ClearSelection2(True)


def _part_face_at(s, point_mm: list):
    """The current part's face through point_mm."""
    def gap(face) -> float:
        nearest = face.GetClosestPointOn(*(mm_to_m(c) for c in point_mm))
        return math.dist(point_mm, [m_to_mm(c) for c in nearest[:3]])

    faces = [binding.wrap(f, s._mod.IFace2) for body in s._part_bodies() for f in body.GetFaces() or ()]
    face = min(faces, key=gap)
    if gap(face) > s._ON_COMPONENT_FACE_MM:
        raise SolidWorksError(f"No face of the part goes through ({', '.join(f'{c:g}' for c in point_mm)}): "
                              f"the nearest lies {gap(face):.3g} mm away.")
    return face


def cut_sketch(s, sketch: str, depth_mm: float | None = None, reverse: bool = False,
               name: str = "Cut") -> dict:
    """Cut an existing sketch of the current part, by name, into the body:
    depth_mm deep, or through all when depth_mm is None, against the
    sketch's normal (FeatureCut4's own direction, verified): into the part
    from a face. reverse=True cuts along the normal, as needed from a plane
    with the part in front of it."""
    if depth_mm is not None and depth_mm <= 0:
        raise SolidWorksError(f"depth must be > 0 (got {depth_mm}).")
    model = s._require_model()
    defined = s._select_person_sketch(sketch)
    t1, d1 = (SW_END_COND_THROUGH_ALL, 0.0) if depth_mm is None else (SW_END_COND_BLIND, mm_to_m(depth_mm))
    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    cut = feat_mgr.FeatureCut4(
        True, False, reverse, t1, 0, d1, 0.0,
        False, False, False, False, 0.0, 0.0,
        False, False, False, False, False, True, True, False, False, False,
        SW_START_SKETCH_PLANE, 0.0, False, False,
    )
    if cut is None:
        raise SolidWorksError(f"FeatureCut4 failed (None). Is '{sketch}' a closed profile that meets the part"
                              f"{'' if reverse else ' (or does it need reverse=True)'}?")
    return s._with_depth(s._finish_feature(cut, name, **defined), depth_mm)


def _select_person_sketch(s, name: str) -> dict:
    """Select a sketch by name for a feature; its dimensions and definition state."""
    feature = s._sketch_by_name(name)
    s._model.ClearSelection2(True)
    if not feature.Select2(False, 0):
        raise SolidWorksError(f"Could not select the sketch '{name}'.")
    dims = {entry["name"].split("@")[0]: entry["name"] for entry in s._dimension_entries(feature)}
    status = binding.wrap(feature.GetSpecificFeature2(), s._mod.ISketch).GetConstrainedStatus()
    return {"dimensions": dims, "fully_defined": status == SW_FULLY_CONSTRAINED}
