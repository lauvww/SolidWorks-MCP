"""Sketches: draw, read, and extrude or cut them."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session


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
