"""Measure and inspect parts."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session
import itertools
import math
import os
import tempfile
import time
import uuid
try:
    import pythoncom
    import win32com.client
    import win32gui
except ImportError:  # off Windows the server still lists its tools
    pythoncom = win32com = win32gui = None
from .. import binding
from ..constants import RAY_HIT_WIDTH, SW_DOC_ASSEMBLY, SW_RAY_HIT_EXIT, SW_RAY_NORMALS_ENTRY_EXIT, SW_TOGGLE_DISPLAY_AXES, SW_TOGGLE_DISPLAY_PLANES, VIEWS
from ..errors import SolidWorksError
from ..mesh_tools import area, compare_sections, extents, load_mesh, section, simplify
from ..units import m_to_mm, mm_to_m
from ..runtime import _reads_only


@tool(domain="parts.inspect")
async def slice_mesh(path: str, axis: str, heights_mm: list, frame: str = "object") -> dict:
    """Cross-sections of an STL/3MF mesh at the given heights along axis 'x'/'y'/'z'.

    For modelling a part that must fit something that only exists as a mesh.
    Returns each section's closed loops, largest first, as polygon points (mm)
    ready to use as profiles. frame (3MF): 'object' (the mesh's own frame) or
    'build' (as placed on the slicer's plate). Needs no SolidWorks.
    """
    return await _call_without_solidworks(_session.slice_mesh, path, axis, heights_mm, frame)


@tool(domain="parts.inspect")
async def compare_with_mesh(path: str, axis: str, heights_mm: list, frame: str = "object",
                            offset_mm: list | None = None) -> dict:
    """Compare the current part's cross-sections with a reference mesh's at the same heights.

    offset_mm [dx, dy, dz] moves the mesh into the part's frame. A different
    area means a misread feature; equal areas with different extents a
    shifted frame. Returns per-section pairs and the worst differences.
    """
    return await _call(_session.compare_with_mesh, path, axis, heights_mm, frame, offset_mm)


@tool(domain="parts.inspect")
async def get_mass_properties() -> dict:
    """Get volume (mm^3), mass (kg), surface area (mm^2), centre of mass, and bounding box."""
    return await _call(_session.get_mass_properties)


@tool(domain="parts.inspect")
async def get_bounding_box() -> dict:
    """Get the tight bounding box of the current part (min/max/size in mm)."""
    return await _call(_session.get_bounding_box)


@tool(domain="parts.inspect")
async def list_faces(component: str | None = None) -> dict:
    """List the part's faces (index, planar?, normal, area, centre) for inspection.

    A cylindrical face also gives its axis, radius and a point on the axis (for
    a hole: its centre), so hole patterns can be read off. component: a
    component of the current assembly, listed in its own frame (e.g. an
    imported servo); for a sub-assembly, every part's faces in the
    sub-assembly's frame, each naming its part. A part's indices shift as
    features are added; a component's are ordered by part, type, centre and
    area, so they stay while its shape does. add_mate takes them as '#5'.
    """
    return await _call(_session.list_faces, component)


@tool(domain="parts.inspect")
async def list_edges(face: str | None = None, feature: str | None = None, within_mm: list | None = None,
                     min_length_mm: float | None = None) -> dict:
    """List the part's edges: index, type, length, ends; lines also axis and midpoint.

    Narrow it on a big part: face (a list_faces index, "#5"), feature (the edges
    of the faces it made), within_mm ([[x1, y1, z1], [x2, y2, z2]]: both ends
    inside), min_length_mm. Indices are always those of the whole part: use them
    with add_fillet/add_chamfer edges="2,5".
    """
    return await _call(_session.list_edges, face, feature, within_mm, min_length_mm)


@tool(domain="parts.inspect")
async def check_printability(up: str = "+z", overhang_deg: float = 45.0,
                             min_wall_mm: float | None = None) -> dict:
    """Check the current part for 3D printing, built along `up` ('+z', '-y', ...).

    Overhangs: downward faces leaning more than overhang_deg from vertical (90 =
    a flat ceiling) need support; the faces on the bed do not count. Gives the
    overhanging area per face (list_faces index) with its worst lean and centre,
    the bed contact area and the print height. Islands: each place where the
    print starts in the air, its height above the bed, centre and faces; a
    downward edge between faces too steep to overhang still needs support
    there. Unsupported edges: stretches of such an edge with air below, also
    where the rest of it rests on material (the ends of a chamfered pad's edge
    beside a tube), with length, height, centre and faces. With min_wall_mm (e.g. two
    nozzle widths) also the walls thinner than that, measured straight through
    the material from points spread over every face, with where each is thinnest;
    that stops after a minute on a detailed part, and `rays` then says how much
    it measured.
    A spot right beside an edge where faces meet at a sharp angle reads as thin
    as the wedge of material there is: that is the edge, not a wall.
    """
    return await _call(_session.check_printability, up, overhang_deg, min_wall_mm)


@tool(domain="parts.inspect")
async def screenshot(path: str, view: str = "iso", zoom_mm: list | None = None,
                     show_planes: bool = False, from_dir: list | None = None) -> dict:
    """Save a screenshot of the current part or assembly (PNG/JPG/TIF).

    view: 'iso' (default), 'front', 'back', 'left', 'right', 'top' or 'bottom';
    or from_dir = [x, y, z], the direction to look from, e.g. [-1, 1, -1] to
    see from behind and below what iso hides (the model's +y stays up).
    Zoomed to fit, or onto a detail: zoom_mm = [[x1, y1, z1], [x2, y2, z2]], the
    corners of the region to fill the image (model mm, in any view). Reference
    planes and axes are left out, so they do not cut through the shape;
    show_planes=True keeps them.
    """
    return await _call(_session.screenshot, path, view, zoom_mm, show_planes, from_dir)

# --- session operations -----------------------------------------------------

def _loop_entry(loop, with_points: bool) -> dict:
    points = simplify(loop)
    u0, u1, v0, v1 = extents(points)
    entry = {"area_mm2": round(area(points), 4), "min_mm": [round(u0, 4), round(v0, 4)],
             "max_mm": [round(u1, 4), round(v1, 4)], "point_count": len(points)}
    if with_points:
        entry["points_mm"] = [[round(u, 4), round(v, 4)] for u, v in points]
    return entry


def slice_mesh(s, path: str, axis: str, heights_mm: list, frame: str = "object") -> dict:
    """Cross-sections of an STL or 3MF mesh at the given heights along axis.

    Each section lists its closed loops, largest first (the outline, then
    holes and pockets), as polygon points (mm): (y, z) across x, (x, z)
    across y, (x, y) across z. Only exactly collinear points are dropped, so
    the loops are ready to use as profiles. frame (3MF): 'object' = the
    mesh's own modelling frame, 'build' = as placed on the slicer's plate.
    No SolidWorks needed.
    """
    triangles = load_mesh(path, frame)
    sections = [{"height_mm": h, "loops": [s._loop_entry(l, True) for l in section(triangles, axis, h)]}
                for h in heights_mm]
    return {"ok": True, "axis": axis, "frame": frame, "sections": sections}


def _part_triangles(s) -> list:
    """The current part as triangles in its own model frame (mm), via a fine STL export."""
    path = os.path.join(tempfile.gettempdir(), f"solidworks_mcp_{uuid.uuid4().hex}.stl")
    try:
        s.export(path, quality="fine")
        return load_mesh(path)
    finally:
        if os.path.exists(path):
            os.remove(path)


def compare_with_mesh(s, path: str, axis: str, heights_mm: list, frame: str = "object",
                      offset_mm: list | None = None) -> dict:
    """Slice the current part and a reference mesh at the same heights; compare.

    The mesh is moved by offset_mm ([dx, dy, dz]) into the part's frame
    first. Each reference loop is paired with the nearest loop of the part:
    a different area means a misread feature, equal areas with different
    extents a shifted frame. The part is measured through a fine STL, so
    curved walls differ by up to the tessellation's chord error.
    """
    s._require_part()
    offset = [0.0, 0.0, 0.0] if offset_mm is None else [float(v) for v in offset_mm]
    if len(offset) != 3:
        raise SolidWorksError(f"offset_mm needs [dx, dy, dz] (got {offset_mm}).")
    reference = [tuple(tuple(c + o for c, o in zip(v, offset)) for v in tri) for tri in load_mesh(path, frame)]
    part = s._part_triangles()
    sections, worst_extent, worst_area = [], 0.0, 0.0
    for h in heights_mm:
        compared = compare_sections(section(reference, axis, h), section(part, axis, h))
        for pair in compared["pairs"]:
            worst_extent = max(worst_extent, pair["max_extent_diff_mm"])
            worst_area = max(worst_area, abs(pair["area_diff_mm2"]))
        sections.append({"height_mm": h, **compared})
    return {"ok": True, "axis": axis, "sections": sections,
            "worst_extent_diff_mm": round(worst_extent, 4), "worst_area_diff_mm2": round(worst_area, 4)}


@_reads_only
def get_mass_properties(s) -> dict:
    """Volume/mass/area/centre-of-mass plus bounding box, all in SI->mm, forced SI."""
    model = s._require_model()
    ext = binding.wrap(model.Extension, s._mod.IModelDocExtension)
    mp = binding.wrap(ext.CreateMassProperty(), s._mod.IMassProperty)
    if mp is None:
        raise SolidWorksError("CreateMassProperty returned None.")
    # Force SI (m, kg) regardless of document units. This is coupled to the
    # fixed 1e9/1e6/m_to_mm factors below, so do NOT swallow a failure here:
    # silently wrong units would be worse than a loud error.
    mp.UseSystemUnits = True
    if not mp.UseSystemUnits:
        raise SolidWorksError("Could not force mass properties to SI units (UseSystemUnits=False).")
    com = mp.CenterOfMass
    props = {
        "volume_mm3": mp.Volume * 1e9,
        "mass_kg": mp.Mass,
        "density_kg_m3": mp.Density,
        "surface_area_mm2": mp.SurfaceArea * 1e6,
        "center_of_mass_mm": [round(m_to_mm(c), 6) for c in com],
    }
    props["bounding_box_mm"] = s._bounding_box()
    return {"ok": True, "mass_properties": props}


def _bounding_box(s):
    # IModelDoc2 has no GetBox, so the call depends on the document type. A
    # part joins its solid bodies' tight boxes, from their extreme points:
    # IPartDoc.GetPartBox runs loose round curved faces (10.004 for a loft
    # ending at 10, verified; millimetres round spline cuts). An empty part
    # has no box. An assembly joins the tight boxes of its components:
    # IAssemblyDoc.GetBox joins their turned outer boxes, too big for a
    # rotated part (verified: a 20 mm disc turned 45 degrees came out 28.3 wide).
    model = s._require_model()
    if int(model.GetType()) == SW_DOC_ASSEMBLY:
        assembly = binding.wrap(model, s._mod.IAssemblyDoc)
        assembly.EditRebuild()  # mates move components on a rebuild: measure where they end up
        return s._joined_box([s._component_box(c) for c in s._components(assembly)])
    return s._joined_box([s._body_box(body) for body in s._part_bodies()])


@_reads_only
def get_bounding_box(s) -> dict:
    s._require_model()
    return {"ok": True, "bounding_box_mm": s._bounding_box()}


def _axis_of(s, dx, dy, dz, length):
    """Return 'x'|'y'|'z' if the vector is parallel to that axis, else None."""
    if length < 1e-9:
        return None
    for axis, (tx, ty, tz) in s._EDGE_AXES.items():
        if abs(dx * tx + dy * ty + dz * tz) / length > 0.999:
            return axis
    return None


@_reads_only
def list_faces(s, component: str | None = None) -> dict:
    """Inspect faces: index, planar?, normal, area, centre; a cylindrical face
    also gives its axis, radius and a point on the axis (a hole's centre).

    Lets an agent see the geometry before choosing one. Indices are positional
    in the body's face list and shift as features are added. component names
    a component of the current assembly; its faces are given in its own frame,
    e.g. to read a hole circle off an imported part.
    """
    if component is None:
        s._require_model()
        out = [s._face_entry(i, face) for i, face in enumerate(s._body_faces(s._solid_body()))]
    else:
        comp = s._component_by_name(s._require_assembly(), component)
        out = []
        for i, (face, part) in enumerate(s._component_faces(comp)):
            entry = s._face_entry(i, face, s._part_frame_in(comp, part))
            if part.Name2 != comp.Name2:
                entry["part"] = part.Name2  # a part inside a sub-assembly
            out.append(entry)
    return {"ok": True, "count": len(out), "faces": out}


def _face_entry(s, index: int, face_dispatch, frame=None) -> dict:
    """A face's index, type, area and centre; a planar face's normal, a
    cylinder's axis. `frame` (rotation rows, shift mm) moves it from its
    part's coordinates into a sub-assembly's."""
    face = binding.wrap(face_dispatch, s._mod.IFace2)
    surface = binding.wrap(face.GetSurface(), s._mod.ISurface)
    planar = bool(surface is not None and surface.IsPlane())
    rotation, shift = frame or ([[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]], [0.0, 0.0, 0.0])

    def turn(v):
        return [sum(rotation[row][i] * v[i] for i in range(3)) for row in range(3)]

    def place(p):
        return [c + s for c, s in zip(turn(p), shift)]

    box = face.GetBox()
    center = None
    if box and len(box) >= 6:
        center = [m_to_mm((box[j] + box[j + 3]) / 2) for j in range(3)]
    entry = {
        "index": index,
        "type": "planar" if planar else "curved",
        "area_mm2": round(face.GetArea() * 1e6, 3),
        "center_mm": None if center is None else [round(c, 3) + 0.0 for c in place(center)],
    }
    if planar:
        entry["normal"] = [round(n, 4) + 0.0 for n in turn(face.Normal)]
    elif surface is not None and surface.IsCylinder() and center is not None:
        cylinder = s._cylinder_entry(surface, center)
        entry["cylinder"] = {"axis": [round(a, 6) + 0.0 for a in turn(cylinder["axis"])],
                             "point_mm": [round(p, 4) + 0.0 for p in place(cylinder["point_mm"])],
                             "radius_mm": cylinder["radius_mm"]}
    return entry


def _cylinder_entry(surface, center_mm) -> dict:
    """Axis (either sense), radius, and the point on the axis nearest the
    face's centre: for a hole, its centre halfway down."""
    params = surface.CylinderParams  # axis origin xyz, axis direction xyz, radius (metres)
    origin = [m_to_mm(c) for c in params[0:3]]
    length = math.hypot(*params[3:6])
    axis = [c / length for c in params[3:6]]
    along = sum((c - o) * a for c, o, a in zip(center_mm, origin, axis))
    point = [o + along * a for o, a in zip(origin, axis)]
    return {"axis": axis, "point_mm": point, "radius_mm": round(m_to_mm(params[6]), 4)}


@_reads_only
def list_edges(s, face=None, feature: str | None = None, within_mm=None,
               min_length_mm: float | None = None) -> dict:
    """Inspect the solid body's edges: index, type, length and ends (a full
    circle has none); lines also give axis and midpoint. Narrow the list
    with face (a list_faces index, '#5'), feature (the edges of the faces it
    made), within_mm ([[x1, y1, z1], [x2, y2, z2]]: both ends inside) and
    min_length_mm. Indices stay those of the whole list, for add_fillet."""
    s._require_model()
    body = s._solid_body()
    edges = list(body.GetEdges() or ())
    chosen = range(len(edges))
    if face is not None or feature is not None:
        index_of = {ref: i for i, ref in enumerate(s._persist_refs(edges))}
        for picked in (s._face_edges(body, face) if face is not None else None,
                       s._feature_edges(feature) if feature is not None else None):
            if picked is not None:
                keep = {index_of[ref] for ref in s._persist_refs(picked) if ref in index_of}
                chosen = [i for i in chosen if i in keep]
    box = s._box_corners(within_mm) if within_mm is not None else None
    out = []
    for i in chosen:
        entry = s._edge_entry(i, edges[i])
        if min_length_mm is not None and entry["length_mm"] < min_length_mm:
            continue
        if box is not None and not all(all(lo <= c <= hi for c, lo, hi in zip(p, *box))
                                       for p in entry.get("ends_mm", [entry["start_mm"]])):
            continue
        entry.pop("start_mm")
        out.append(entry)
    return {"ok": True, "count": len(out), "edges": out}


def _edge_entry(s, index: int, edge_dispatch) -> dict:
    """One edge in four COM calls: its curve, the curve's type, its ends and
    parameter range in one array (GetCurveParams2), and its length."""
    edge = binding.wrap(edge_dispatch, s._mod.IEdge)
    curve = binding.wrap(edge.GetCurve(), s._mod.ICurve)
    params = edge.GetCurveParams2()  # start xyz, end xyz (m), start and end parameter
    start = [round(m_to_mm(v), 4) + 0.0 for v in params[0:3]]
    end = [round(m_to_mm(v), 4) + 0.0 for v in params[3:6]]
    kind = s._CURVE_TYPES.get(curve.Identity(), "curve")
    length = m_to_mm(curve.GetLength3(params[6], params[7]))
    entry = {"index": index, "type": kind, "length_mm": round(length, 3), "start_mm": start}
    if math.dist(start, end) > 1e-6:  # a full circle starts where it ends
        entry["ends_mm"] = [start, end]
    if kind == "line":
        d = [b - a for a, b in zip(start, end)]
        entry["midpoint_mm"] = [round((a + b) / 2, 3) for a, b in zip(start, end)]
        entry["axis"] = s._axis_of(*d, math.dist(start, end))
    return entry


def _persist_refs(s, entities) -> list:
    extension = binding.wrap(s._model.Extension, s._mod.IModelDocExtension)
    return [bytes(extension.GetPersistReference3(e)) for e in entities]


def _face_edges(s, body, face) -> list:
    index = s._face_index(face)
    faces = s._body_faces(body)
    if index is None or not 0 <= index < len(faces):
        raise SolidWorksError(f"face takes a list_faces index, '#0' to '#{len(faces) - 1}' (got {face!r}).")
    return list(binding.wrap(faces[index], s._mod.IFace2).GetEdges() or ())


def _feature_edges(s, name: str) -> list:
    return [edge for face in (s._history_feature(name).GetFaces() or ())
            for edge in binding.wrap(face, s._mod.IFace2).GetEdges() or ()]


def _box_corners(within_mm) -> tuple:
    """[[x1, y1, z1], [x2, y2, z2]] -> (low, high), corners in any order; pure."""
    try:
        (a, b) = within_mm
        a, b = [float(c) for c in a], [float(c) for c in b]
        assert len(a) == len(b) == 3
    except (TypeError, ValueError, AssertionError):
        raise SolidWorksError(f"within_mm takes two corners [[x1, y1, z1], [x2, y2, z2]] (got {within_mm}).") from None
    return [min(p, q) for p, q in zip(a, b)], [max(p, q) for p, q in zip(a, b)]


@_reads_only
def check_printability(s, up: str = "+z", overhang_deg: float = 45.0,
                       min_wall_mm: float | None = None) -> dict:
    """Check the current part for 3D printing, built along `up`.

    Overhangs: downward faces leaning more than overhang_deg from vertical
    (90 = a flat ceiling) need support; faces resting on the bed do not
    count. Islands: where the print starts in the air (a downward edge or
    point with nothing beneath), even between faces too steep to overhang.
    Unsupported edges: stretches of an edge the material rises from with
    air right below, such as the ends of a chamfer's edge that only rests
    on material in the middle.
    With min_wall_mm, also the walls thinner than that, measured
    straight through the material from points spread over every face; a
    spot right beside a sharp edge reads as thin as the wedge there is.
    Faces are list_faces indexes, so a finding can be selected and fixed.
    """
    direction = s._parse_direction(up)
    if not 0.0 < overhang_deg < 90.0:
        raise SolidWorksError(f"overhang_deg must be between 0 and 90 (got {overhang_deg}).")
    if min_wall_mm is not None and min_wall_mm <= 0:
        raise SolidWorksError(f"min_wall_mm must be > 0 (got {min_wall_mm}).")
    s._require_model()
    body = s._solid_body()
    triangles = [(index, *tri) for index, face in enumerate(s._body_faces(body))
                 for tri in s._face_triangles(binding.wrap(face, s._mod.IFace2))]
    result = {"ok": True, "up": up, **s._overhangs(triangles, direction, overhang_deg),
              "islands": s._islands(triangles, direction),
              "unsupported_edges": s._unsupported_edges(body, triangles, direction, overhang_deg)}
    if min_wall_mm is not None:
        result["thin_walls"] = s._thin_walls(body, triangles, min_wall_mm)
    return result


def _face_triangles(face) -> list:
    """The face's display tessellation as (a, b, c, unit outward normal) in mm."""
    corners, normals = face.GetTessTriangles(True) or (), face.GetTessNorms() or ()
    triangles = []
    for t in range(len(corners) // 9):
        a, b, c = ([m_to_mm(v) for v in corners[9 * t + 3 * k:9 * t + 3 * k + 3]] for k in range(3))
        normal = [sum(normals[9 * t + 3 * k + i] for k in range(3)) for i in range(3)]
        length = math.hypot(*normal)
        if length:
            triangles.append((a, b, c, [n / length for n in normal]))
    return triangles


def _triangle_area(a, b, c) -> float:
    ab, ac = [q - p for p, q in zip(a, b)], [q - p for p, q in zip(a, c)]
    return math.hypot(ab[1] * ac[2] - ab[2] * ac[1], ab[2] * ac[0] - ab[0] * ac[2],
                      ab[0] * ac[1] - ab[1] * ac[0]) / 2


def _overhangs(s, triangles, up, limit_deg) -> dict:
    """Overhanging area per face, and the area resting on the bed."""
    def height(p):
        return sum(c * u for c, u in zip(p, up))

    bed = min(height(p) for _, *corners, _ in triangles for p in corners)
    faces, bed_area = {}, 0.0
    for index, a, b, c, normal in triangles:
        area = s._triangle_area(a, b, c)
        if all(abs(height(p) - bed) < 1e-4 for p in (a, b, c)):
            bed_area += area
            continue
        lean = math.degrees(math.asin(max(0.0, min(1.0, -sum(n * u for n, u in zip(normal, up))))))
        if lean > limit_deg + 1e-6:
            entry = faces.setdefault(index, {"index": index, "area_mm2": 0.0, "worst_deg": 0.0, "sum": [0.0] * 3})
            entry["area_mm2"] += area
            entry["worst_deg"] = max(entry["worst_deg"], lean)
            entry["sum"] = [s + area * (p + q + r) / 3 for s, p, q, r in zip(entry["sum"], a, b, c)]
    found = []
    for entry in sorted(faces.values(), key=lambda e: -e["area_mm2"]):
        centre = [s / entry["area_mm2"] for s in entry.pop("sum")]
        found.append({**entry, "area_mm2": round(entry["area_mm2"], 3), "worst_deg": round(entry["worst_deg"], 2),
                      "center_mm": [round(c, 3) for c in centre]})
    heights = [height(p) for _, *corners, _ in triangles for p in corners]
    return {"height_mm": round(max(heights) - bed, 4), "bed_contact_mm2": round(bed_area, 3),
            "overhang": {"limit_deg": limit_deg, "area_mm2": round(sum(f["area_mm2"] for f in found), 3),
                         "faces": found}}


def _islands(triangles, up) -> list:
    """Where the print starts in the air: a point, edge or flat patch of
    the surface lower than all around it, with material above it, not on
    the bed. A slicer starts a new island there, with nothing beneath; the
    faces beside it may lean too little to count as overhang. Pure,
    unit-tested."""
    def height(p):
        return sum(c * u for c, u in zip(p, up))

    def key(p):
        return tuple(round(c, 3) for c in p)  # faces meshed apart share their edge points

    points, neighbours, below, faces = {}, {}, {}, {}
    for index, a, b, c, normal in triangles:
        downward = sum(n * u for n, u in zip(normal, up)) < -1e-6
        corners = [key(p) for p in (a, b, c)]
        for k, corner in enumerate(corners):
            points[corner] = height(corner)
            neighbours.setdefault(corner, set()).update(corners[:k] + corners[k + 1:])
            below[corner] = below.get(corner, False) or downward
            faces.setdefault(corner, set()).update([index] if downward else [])  # the faces that hang there
    bed, seen, found = min(points.values()), set(), []
    for start in sorted(points, key=points.get):
        level = points[start]
        if start in seen or level - bed < 1e-3:
            continue
        patch, todo = {start}, [start]
        while todo:  # the points around at the same height
            for n in neighbours[todo.pop()]:
                if n not in patch and abs(points[n] - level) < 1e-3:
                    patch.add(n)
                    todo.append(n)
        seen |= patch
        lower = any(points[n] < level - 1e-3 for p in patch for n in neighbours[p])
        if not lower and any(below[p] for p in patch):
            found.append({"height_mm": round(level - bed, 3),
                          "at_mm": [round(sum(p[i] for p in patch) / len(patch), 3) for i in range(3)],
                          "faces": sorted(set().union(*(faces[p] for p in patch)))})
    return found


def _lower_edges(triangles, up, overhang_deg) -> list:
    """The edges the material rises from, (a, b, faces): flatter than the
    overhang limit, both faces beside them above them, and not both facing
    up (that is a groove, with the material below). Such an edge must rest
    on material along its length. Pure, unit-tested."""
    def height(p):
        return sum(c * u for c, u in zip(p, up))

    def key(p):
        return tuple(round(c, 3) for c in p)

    sides = {}
    for index, a, b, c, normal in triangles:
        corners = [key(p) for p in (a, b, c)]
        facing = sum(n * u for n, u in zip(normal, up))
        for k in range(3):
            edge = tuple(sorted((corners[k], corners[(k + 1) % 3])))
            sides.setdefault(edge, []).append((corners[(k + 2) % 3], facing, index))
    steepest = math.cos(math.radians(overhang_deg))
    found = []
    for (a, b), beside in sides.items():
        length = math.dist(a, b)
        if len(beside) != 2 or not length or abs(height(b) - height(a)) / length >= steepest:
            continue
        along = [(q - p) / length for p, q in zip(a, b)]

        def above(point):  # higher than the edge right beside it
            t = max(0.0, min(length, sum((c - p) * e for c, p, e in zip(point, a, along))))
            return height(point) > height(a) + t / length * (height(b) - height(a)) + 1e-3

        if all(above(third) for third, _, _ in beside) and min(f for _, f, _ in beside) < 1e-6:
            found.append((a, b, sorted({index for _, _, index in beside})))
    return found


def _unsupported_edges(s, body, triangles, up, overhang_deg) -> list:
    """Stretches of the lower edges with air right below them: probed just
    under the edge, a ray that first leaves the material starts inside it."""
    def height(p):
        return sum(c * u for c, u in zip(p, up))

    bed = min(height(p) for _, *corners, _ in triangles for p in corners)
    probes = []
    for a, b, faces in s._lower_edges(triangles, up, overhang_deg):
        if min(height(a), height(b)) - bed < s._EDGE_PROBE_MM:
            continue  # on the bed
        count = max(1, math.ceil(math.dist(a, b) / s._EDGE_SAMPLE_MM))
        for k in range(count):
            point = [p + (k + 0.5) / count * (q - p) for p, q in zip(a, b)]
            probes.append((point, math.dist(a, b) / count, faces))
    if not probes:
        return []
    skew = [0.267, 0.535, 0.802]  # along no model axis, so no ray grazes a face
    starts = [mm_to_m(c - s._EDGE_PROBE_MM * u) for point, _, _ in probes for c, u in zip(point, up)]
    first = {}
    for ray, distance, leaving in s._ray_hits(body, starts, skew * len(probes)):
        if distance < first.get(ray, (math.inf,))[0]:
            first[ray] = (distance, leaving)
    loose = [probes[ray] for ray in range(len(probes)) if not first.get(ray, (0, False))[1]]
    return s._stretches(loose, height, bed)


def _stretches(s, loose, height, bed) -> list:
    """Unsupported probes joined into stretches where they touch, each with
    its length, height above the bed, middle and faces; the short ones left out."""
    groups = []
    for point, length, faces in loose:
        near = [g for g in groups if min(math.dist(point, p) for p, _, _ in g) <= 2 * s._EDGE_SAMPLE_MM]
        merged = [(point, length, faces)] + [probe for g in near for probe in g]
        groups = [g for g in groups if g not in near] + [merged]
    found = []
    for group in groups:
        middle = [sum(p[i] for p, _, _ in group) / len(group) for i in range(3)]
        found.append({"length_mm": round(sum(length for _, length, _ in group), 2),
                      "height_mm": round(min(height(p) for p, _, _ in group) - bed, 3),
                      "at_mm": [round(c, 3) for c in middle],
                      "faces": sorted(set().union(*(faces for _, _, faces in group)))})
    return sorted((s for s in found if s["length_mm"] >= s._EDGE_MIN_STRETCH_MM), key=lambda s: -s["length_mm"])


def _triangle_samples(a, b, c, spacing) -> list:
    """Points inside triangle abc such that every spot of it lies within
    `spacing` of one: columns across its longest edge, each filled up to the
    triangle's height there. As many as its size needs, so a long sliver of
    a curved face gets one row, not a grid of its length squared (7225
    points for a 67.6 x 0.2 mm sliver). Pure, unit-tested."""
    a, b, c = max(((a, b, c), (b, c, a), (c, a, b)), key=lambda t: math.dist(t[0], t[1]))  # a-b longest
    length = math.dist(a, b)
    along = [(q - p) / length for p, q in zip(a, b)] if length else None
    foot = sum((r - p) * e for p, r, e in zip(a, c, along)) if along else 0.0  # within a-b: it is the longest
    up = [r - p - foot * e for p, r, e in zip(a, c, along)] if along else [0.0] * 3
    height = math.hypot(*up)
    if not height:
        return [[(p + q + r) / 3 for p, q, r in zip(a, b, c)]]
    up = [u / height for u in up]
    columns = math.ceil(length / spacing)
    points = []
    for j in range(columns):
        x = (j + 0.5) * length / columns
        top = height * (x / foot if x <= foot else (length - x) / (length - foot))
        rows = max(1, math.ceil(top / spacing))
        for k in range(rows):
            y = (k + 0.5) * top / rows
            points.append([p + x * e + y * u for p, e, u in zip(a, along, up)])
    return points


def _wall_samples(cls, triangles, min_wall_mm) -> tuple:
    """(index, point, normal) spread over every face about min_wall_mm apart,
    at most _MAX_WALL_SAMPLES of them, and the spacing they keep: one batch
    of over a million rays hung SolidWorks. Pure, unit-tested."""
    area = sum(cls._triangle_area(a, b, c) for _, a, b, c, _ in triangles)
    spacing = max(min_wall_mm, math.sqrt(2 * area / cls._MAX_WALL_SAMPLES))
    samples = [(index, point, normal) for index, a, b, c, normal in triangles
               for point in cls._triangle_samples(a, b, c, spacing)]
    stride = math.ceil(len(samples) / cls._MAX_WALL_SAMPLES)  # every stride-th: still spread over all faces
    return samples[::stride], spacing * math.sqrt(stride)


def _thin_walls(s, body, triangles, min_wall_mm) -> dict:
    """Wall thickness straight through the material from sample points on
    every face, and the faces thinner than min_wall_mm. The rays go in
    batches that each spread over all faces, until _WALL_TIME_S has
    passed; `rays` says how many were measured of how many planned."""
    samples, spacing = s._wall_samples(triangles, min_wall_mm)
    batches = max(1, math.ceil(len(samples) / s._WALL_BATCH_RAYS))
    began, through, measured = time.monotonic(), {}, 0
    for batch in range(batches):
        if batch and time.monotonic() - began > s._WALL_TIME_S:
            break
        chosen = samples[batch::batches]
        starts = [mm_to_m(p - 1e-4 * n) for _, point, normal in chosen
                  for p, n in zip(point, normal)]  # just inside the material
        directions = [-n for _, _, normal in chosen for n in normal]
        for ray, depth, leaving in s._ray_hits(body, starts, directions):
            if not leaving:
                continue  # a sample on a hollow face's facet starts in the air and enters first
            index, point, _ = chosen[ray]
            if 1e-3 < depth < through.get(index, (math.inf,))[0]:
                through[index] = (depth, point)
        measured += len(chosen)
    if not through:
        raise SolidWorksError("No ray came out of the part: the wall thickness could not be measured.")
    thin = [{"index": index, "thinnest_mm": round(depth, 3), "at_mm": [round(c, 3) for c in point]}
            for index, (depth, point) in sorted(through.items()) if depth < min_wall_mm - 1e-6]
    rays = {"measured": measured, "planned": len(samples)}
    if measured < len(samples):
        rays["note"] = (f"Stopped after {s._WALL_TIME_S:g} s, with {measured} of {len(samples)} "
                        "rays spread over all faces: a thin spot between them may be missed. A larger "
                        "min_wall_mm plans fewer rays.")
    return {"min_wall_mm": min_wall_mm, "thinnest_mm": round(min(d for d, _ in through.values()), 3),
            "sample_spacing_mm": round(spacing * math.sqrt(len(samples) / measured), 3), "rays": rays,
            "faces": thin}


def _ray_hits(s, body, starts, directions) -> list:
    """Cast rays (starts in m, unit directions) at the body in one call:
    (ray, distance in mm, whether it leaves the material there) per hit."""
    model = s._model
    hits = model.RayIntersections(
        win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, [body._oleobj_]),
        win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, starts),
        win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, directions),
        SW_RAY_NORMALS_ENTRY_EXIT, 0.0, 0.0)
    points = model.GetRayIntersectionsPoints() if hits else ()
    found = []
    for h in range(hits):
        row = points[h * RAY_HIT_WIDTH:(h + 1) * RAY_HIT_WIDTH]
        ray = int(row[1])
        found.append((ray, m_to_mm(math.dist(row[3:6], starts[3 * ray:3 * ray + 3])),
                      bool(int(row[2]) & SW_RAY_HIT_EXIT)))
    return found


def screenshot(s, path: str, view: str = "iso", zoom_mm: list | None = None,
               show_planes: bool = False, from_dir: list | None = None) -> dict:
    """Screenshot of the current part or assembly to PNG/JPG/TIF.

    view: 'iso' (default), 'front', 'back', 'left', 'right', 'top' or
    'bottom'; or from_dir = [x, y, z], the direction to look from (model
    axes), e.g. [-1, 1, -1] for an iso view from behind and below, with the
    model's +y kept up. Zoomed to fit, or onto the box zoom_mm = [[x1, y1, z1],
    [x2, y2, z2]] (model mm) to judge a detail. Reference planes and axes
    are left out unless show_planes=True; the part's own setting comes back
    afterwards. Writes via the same SaveAs3 path as `export`, so the return
    shape matches: {"ok", "path", "format", "bytes"} where "format" is the
    image extension.
    """
    ext = os.path.splitext(path)[1].lstrip(".").lower()
    if ext not in {"png", "jpg", "tif"}:  # SaveAs3 to .bmp wrote nothing (returned 256)
        raise SolidWorksError(f"Screenshot extension '{ext}' is not supported (png/jpg/tif).")
    key = str(view).lower()
    if key not in VIEWS:
        raise SolidWorksError(f"Unknown view '{view}'. Use {', '.join(VIEWS)}.")
    if zoom_mm is not None and (len(zoom_mm) != 2 or any(len(corner) != 3 for corner in zoom_mm)):
        raise SolidWorksError(f"zoom_mm needs two corners [[x1, y1, z1], [x2, y2, z2]] (got {zoom_mm}).")
    rotation = None if from_dir is None else s._view_rotation(from_dir)
    # The view must draw for the picture. Kept still, as _require_model does
    # inside a tool call (here and again in export), SOLIDWORKS saved a
    # blank, all-white image: wake what is still and keep it awake.
    depth, s._quiet_depth = s._quiet_depth, 0
    s._wake_all()
    busy = s._command_in_progress(False)
    shown = {}
    try:
        model = s._require_model()
        extension = binding.wrap(model.Extension, s._mod.IModelDocExtension)
        if not show_planes:  # planes and axes run through the part and hide its shape
            for toggle in (SW_TOGGLE_DISPLAY_PLANES, SW_TOGGLE_DISPLAY_AXES):
                shown[toggle] = bool(extension.GetUserPreferenceToggle(toggle, 0))
                extension.SetUserPreferenceToggle(toggle, 0, False)
            model.GraphicsRedraw2()
        return s._take_screenshot(model, path, ext, key, zoom_mm, rotation)
    finally:
        for toggle, value in shown.items():
            extension.SetUserPreferenceToggle(toggle, 0, value)
        if shown:
            model.GraphicsRedraw2()
        s._command_in_progress(busy)
        s._quiet_depth = depth


def _take_screenshot(s, model, path, ext, key, zoom_mm, rotation=None) -> dict:
    if rotation is None:
        model.ShowNamedView2("", VIEWS[key])
    else:
        mathutil = binding.wrap(s._sw.GetMathUtility(), s._mod.IMathUtility)
        data = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8,
                                       [*rotation, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0])  # no shift, scale 1
        view = binding.wrap(model.ActiveView, s._mod.IModelView)
        view.Orientation3 = binding.wrap(mathutil.CreateTransform(data), s._mod.IMathTransform)
    if zoom_mm is None:
        model.ViewZoomtofit2()
    else:
        # ViewZoomTo2 reads its corners along the screen's axes, which are
        # x, y, z only in the front view: turn the region's box first
        rotation = binding.wrap(model.ActiveView, s._mod.IModelView).Orientation3.ArrayData[:9]
        low, high = s._box_along_screen(zoom_mm, rotation)
        model.ViewZoomTo2(*(mm_to_m(c) for c in low), *(mm_to_m(c) for c in high))
    return s.export(path, ext)


def _view_rotation(from_dir) -> tuple:
    """The Orientation3 rotation of a view looking from from_dir: its columns
    are the screen's x, y and z in model axes, z towards the viewer and the
    model's +y up; looking along y, -z or +z is up, as in SolidWorks' top
    and bottom views. Pure, unit-tested."""
    if len(from_dir) != 3 or not math.hypot(*from_dir):
        raise SolidWorksError(f"from_dir needs a direction [x, y, z] that is not zero (got {from_dir}).")
    length = math.hypot(*from_dir)
    z = [c / length for c in from_dir]
    up = [0.0, 1.0, 0.0] if abs(z[1]) < 1 - 1e-9 else [0.0, 0.0, -1.0 if z[1] > 0 else 1.0]
    along = sum(u * c for u, c in zip(up, z))
    y = [u - along * c for u, c in zip(up, z)]
    y = [c / math.hypot(*y) for c in y]
    x = [y[1] * z[2] - y[2] * z[1], y[2] * z[0] - y[0] * z[2], y[0] * z[1] - y[1] * z[0]]
    return tuple(axis[row] for row in range(3) for axis in (x, y, z))


def _box_along_screen(corners_mm, rotation) -> tuple:
    """The box around a model-space box once turned into a view: (low, high)
    along the screen's x, y and z. rotation is the view's Orientation3, whose
    columns are the screen axes in model space; pure, unit-tested."""
    axes = [rotation[col::3] for col in range(3)]
    turned = [[sum(p * a for p, a in zip(corner, axis)) for axis in axes]
              for corner in itertools.product(*zip(*corners_mm))]
    return [min(t[i] for t in turned) for i in range(3)], [max(t[i] for t in turned) for i in range(3)]


def _isometric_view_name(s) -> str:
    """The part's standard isometric view by its name in SolidWorks' own
    language ('*Isometric', '*Isométrique'): the standard view that looks
    the way the isometric view does."""
    model = s._model
    screen = binding.wrap(model.ActiveView, s._mod.IModelView)

    def orientation(name=""):
        model.ShowNamedView2(name, VIEWS["iso"] if not name else -1)
        return binding.wrap(screen.Orientation3, s._mod.IMathTransform).ArrayData[:9]

    target = orientation()
    return s._standard_view_like(list(model.GetModelViewNames() or ()), orientation, target)


def _standard_view_like(names, orientation_of, target) -> str:
    """The first standard view (its name starts with '*') whose rotation is
    `target`; pure, unit-tested."""
    for name in names:
        if name.startswith("*") and all(abs(a - b) < 1e-3 for a, b in zip(orientation_of(name), target)):
            return name
    raise SolidWorksError(f"The part has no standard isometric view among {', '.join(names)}.")
