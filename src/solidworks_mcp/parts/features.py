"""Fillets, chamfers, patterns, mirrors and shells."""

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
from ..constants import SW_CHAMFER_ANGLE_DISTANCE, SW_DELETE_ABSORBED, SW_FEATURE_CHAMFER_FLIP, SW_FEATURE_SCOPE_ALL_BODIES, SW_FILLET_OPT_PROPAGATE, SW_FILLET_OPT_STRAIGHT_TRANSITION, SW_FILLET_OPT_UNIFORM_RADIUS, SW_FILLET_TYPE_FULL_ROUND, SW_FILLET_TYPE_SIMPLE, SW_FILLET_TYPE_VARIABLE, SW_MARK_FULL_ROUND_CENTRE, SW_MARK_FULL_ROUND_SIDE_1, SW_MARK_FULL_ROUND_SIDE_2, SW_MARK_MIRROR_BODY, SW_MARK_MIRROR_FEATURE, SW_MARK_MIRROR_PLANE
from ..errors import SolidWorksError
from ..units import deg_to_rad, m_to_mm, mm_to_m


@tool(domain="parts.features")
async def add_fillet(radius_mm: float, edges: str = "all", name: str = "Fillet",
                     radii_at_mm: list | None = None, skip_shorter_mm: float | None = None,
                     tangent_propagation: bool = False) -> dict:
    """Round edges of the current part with one constant radius (mm).

    edges: "all" (default), "x"/"y"/"z" for edges parallel to that world axis,
    a face outline like "+z:outline" (the outer edges of the top face, not those
    of holes in it), every edge of one feature like "feature:Boss" (its top and
    where it meets the part: a moulded look), or explicit indices like "2,5" from
    list_edges. radii_at_mm = [[x, y, z, r], ...] makes the radius vary: r at
    the edge end at each point (list_edges gives the ends), radius_mm at the
    other ends, straight in between; 'vertex_radii' gives each end's dimension.
    skip_shorter_mm leaves out edges shorter than that. tangent_propagation=True
    carries the round on along edges that run on smoothly from the given ones,
    as SolidWorks does by default: an edge ending where it runs into another
    tangentially, such as round a fillet, only rounds so. A refusal names the
    edges the radius does not fit (each tried alone, and with propagation).
    Returns the number of edges filleted and the mass properties.
    """
    return await _call(_session.add_fillet, radius_mm, edges, name, radii_at_mm, skip_shorter_mm,
                       tangent_propagation)


@tool(domain="parts.features")
async def add_full_round(face: str, x_mm: float, y_mm: float, z_mm: float, name: str = "FullRound") -> dict:
    """Round a rib's top off completely: a full round fillet, as on a moulded part.

    The face facing `face` ("+z", ...) through the point (x, y, z) is the top;
    the two opposite flat side faces along it that lie closest together are the
    sides, so the round runs across the rib, not along it. The radius is half
    their distance (width_mm in the result) and follows the rib. Hand
    calculation: a rib w wide and L long loses L w^2 (1/2 - pi/8).
    """
    return await _call(_session.add_full_round, face, x_mm, y_mm, z_mm, name)


@tool(domain="parts.features")
async def add_chamfer(distance_mm: float, edges: str = "all", name: str = "Chamfer",
                      angle_deg: float = 45.0, from_face: str | None = None) -> dict:
    """Chamfer edges of the current part: distance_mm back along a face, at angle_deg (default 45°) to it.

    edges: "all" (default), "x"/"y"/"z", a face outline like "+z:outline", a
    feature's edges like "feature:Boss", or explicit indices like "2,5" from
    list_edges. Another angle than 45° needs from_face, which way the face that
    the distance runs along faces: "-z", angle_deg=60 makes an underside edge
    printable without support (round an arc the chamfer is a cone). Returns the
    number of edges chamfered and the mass properties.
    """
    return await _call(_session.add_chamfer, distance_mm, edges, name, angle_deg, from_face)


@tool(domain="parts.features")
async def add_linear_pattern(count: int, spacing_mm: float, direction: str = "+x",
                             feature_name: str | None = None) -> dict:
    """Repeat a feature `count` times, `spacing_mm` apart, along a direction.

    direction: "+x"/"-x"/"+y"/... feature_name: the feature to repeat (e.g.
    "Hole"); defaults to the most recently added feature. Returns mass properties.
    """
    return await _call(_session.add_linear_pattern, count, spacing_mm, direction, feature_name)


@tool(domain="parts.features")
async def add_circular_pattern(count: int, center_x_mm: float, center_y_mm: float,
                               feature_name: str | None = None) -> dict:
    """Repeat a feature `count` times evenly around 360° about an axis.

    The axis is the cylindrical face nearest (center_x_mm, center_y_mm) — e.g. a
    centre hole drilled there. feature_name defaults to the last feature. Bolt
    circle: drill a centre hole + one bolt hole, then pattern the bolt hole.
    """
    return await _call(_session.add_circular_pattern, count, center_x_mm, center_y_mm, feature_name)


@tool(domain="parts.features")
async def add_mirror(plane: str, offset_mm: float = 0.0, features: list | None = None,
                     name: str = "Mirror") -> dict:
    """Mirror features, or the whole body, about the 'front'/'top'/'right' plane moved offset_mm.

    Mirrors about z / y / x = offset_mm; plane may also name another plane in
    the part ('Plane1'), moved offset_mm along its normal. features: list_features names; the
    copies follow their seeds. Without features the body is mirrored and
    merged: model half of a symmetric part, mirror it about the face where the
    halves meet. The plane position comes back as dimension 'plane_offset'.
    Fails, leaving the part as it was, when a copy would land outside the part.
    """
    return await _call(_session.add_mirror, plane, offset_mm, features, name)


@tool(domain="parts.features")
async def add_shell(thickness_mm: float, open_face: str | list = "+z") -> dict:
    """Hollow the current part to a wall of thickness_mm, opening one face or more.

    open_face: a direction "+z"/"-z"/"+x"/... removes that planar face (open
    shell), "#5" the face of that list_faces index, and a list ["+z", "#5"]
    opens several; "none" makes a closed hollow. Shell before cutting openings:
    a shell after them puts a wall along every cut edge. Returns the resulting
    mass properties.
    """
    return await _call(_session.add_shell, thickness_mm, open_face)

# --- session operations -----------------------------------------------------

def add_fillet(s, radius_mm: float, edges: str = "all", name: str = "Fillet",
               radii_at_mm: list | None = None, skip_shorter_mm: float | None = None,
               tangent_propagation: bool = False) -> dict:
    """Round edges of the part's solid body with one constant radius.

    edges: 'all' (default); a world axis 'x'|'y'|'z' (straight edges parallel
    to it, e.g. 'z' = the depth edges of an add_box block); a face outline
    like '+z:outline' (the outer edges of the top face, not those of holes in
    it); every edge of one feature, 'feature:Boss'; or explicit indices like
    '2,5' from list_edges. radii_at_mm = [[x, y, z, r], ...] makes the radius
    vary: r at the edge end at each point (list_edges gives the ends),
    radius_mm at the other ends, straight in between; 'vertex_radii' names
    each end's radius dimension. skip_shorter_mm leaves out the edges shorter
    than that (slivers a radius cannot follow). tangent_propagation=True
    carries the round on along the edges that run on smoothly from the given
    ones, as SolidWorks' own default does: an edge that ends where it runs
    into another tangentially, such as round a fillet, rounds only so. When
    SolidWorks refuses, each edge is tried alone, also with propagation, and
    the error names the ones that do not fit. Returns how many edges were
    filleted and the resulting mass properties (volume drops as convex edges
    are rounded off).
    """
    model = s._require_model()
    if radius_mm <= 0:
        raise SolidWorksError(f"radius must be > 0 (got {radius_mm}).")

    body = s._solid_body()
    edge_count = s._select_edges(body, edges)
    if edge_count == 0:
        raise SolidWorksError(f"No edges found for selector '{edges}'.")
    skipped = 0
    if skip_shorter_mm is not None:
        skipped = s._deselect_short_edges(skip_shorter_mm)
        edge_count -= skipped
        if edge_count == 0:
            raise SolidWorksError(f"Every edge of '{edges}' is shorter than {skip_shorter_mm:g} mm.")
    if radii_at_mm:
        return s._variable_fillet(radius_mm, radii_at_mm, edge_count, name)

    selected = s._selected_objects()
    fillet = s._uniform_fillet(radius_mm, tangent_propagation)
    if fillet is None:
        raise SolidWorksError(s._fillet_refusal(radius_mm, selected, tangent_propagation))
    result = s._finish_feature(fillet, name, edges_filleted=edge_count)
    if skip_shorter_mm is not None:
        result["edges_skipped"] = skipped
    return result


def _uniform_fillet(s, radius_mm: float, propagate: bool = False):
    """FeatureFillet3 on the selected edges with one radius; None when refused."""
    feat_mgr = binding.wrap(s._model.FeatureManager, s._mod.IFeatureManager)
    return feat_mgr.FeatureFillet3(
        SW_FILLET_OPT_UNIFORM_RADIUS | (SW_FILLET_OPT_PROPAGATE if propagate else 0),  # Options
        mm_to_m(radius_mm),                # R1 (uniform radius)
        0.0, 0.0,                          # R2, Rho
        SW_FILLET_TYPE_SIMPLE,             # Ftyp
        0, 0,                              # OverflowType, ConicRhoType
        None, None, None, None,            # Radii, Dist2Arr, RhoArr, SetBackDistances
        None, None, None,                  # PointRadius/Dist2/Rho arrays
    )


def _selected_objects(s) -> list:
    selmgr = binding.wrap(s._model.SelectionManager, s._mod.ISelectionMgr)
    return [selmgr.GetSelectedObject6(i, -1) for i in range(1, selmgr.GetSelectedObjectCount2(-1) + 1)]


def _deselect_short_edges(s, shorter_mm: float) -> int:
    """Keep only the selected edges at least shorter_mm long; return how many went."""
    selected = s._selected_objects()
    long_enough = [e for e in selected if s._edge_entry(0, e)["length_mm"] >= shorter_mm]
    s._model.ClearSelection2(True)
    for edge in long_enough:
        binding.wrap(edge, s._mod.IEntity).Select4(True, None)
    return len(selected) - len(long_enough)


def _fillet_refusal(s, radius_mm: float, edges: list, propagate: bool = False) -> str:
    """Why a fillet was refused. The edges are added one at a time to a
    trial fillet (removed again each time): an edge that breaks the group
    is left out, and tried alone to tell which fail on their own; one that
    does is tried with tangent propagation too, when that was off."""
    if len(edges) > s._MAX_FILLET_TRIALS:
        return f"SolidWorks could not round {len(edges)} edge(s) with R{radius_mm:g}: is the radius too large?"
    model = s._model
    extension = binding.wrap(model.Extension, s._mod.IModelDocExtension)
    index_of = {ref: i for i, ref in enumerate(s._persist_refs(s._solid_body().GetEdges() or ()))}

    def rounds(refs, chain=propagate, radius=radius_mm) -> bool:
        model.ClearSelection2(True)
        for ref in refs:
            binding.wrap(extension.GetObjectByPersistReference3(ref)[0], s._mod.IEntity).Select4(True, None)
        trial = s._uniform_fillet(radius, chain)
        model.ClearSelection2(True)
        if trial is None:
            return False
        binding.wrap(trial, s._mod.IFeature).Select2(False, 0)
        extension.DeleteSelection2(SW_DELETE_ABSORBED)
        model.ClearSelection2(True)
        return True

    fits, alone, together = [], [], []
    for ref in s._persist_refs(edges):
        if rounds(fits + [ref]):
            fits.append(ref)
        else:
            (together if rounds([ref]) else alone).append(ref)
    chained = [ref for ref in alone if not propagate and rounds([ref], True)]
    alone = [ref for ref in alone if ref not in chained]

    def named(refs) -> str:
        return ", ".join(f"{index_of.get(ref, -1)} ({s._edge_entry(0, extension.GetObjectByPersistReference3(ref)[0])['length_mm']:g} mm)"
                         for ref in refs)

    parts = []
    if chained:
        parts.append(f"edge(s) {named(chained)} fail alone but round with tangent_propagation=True: they end where "
                     "they run on smoothly into further edges, such as round a fillet, which the round must follow")
    if alone:
        parts.append(f"edge(s) {named(alone)} fail even alone{'' if propagate else ', also with tangent propagation'}"
                     + s._largest_rounds(alone, index_of, lambda ref, r: rounds([ref], radius=r), radius_mm))
    if together:
        parts.append(f"edge(s) {named(together)} round alone but not with the others")
    message = f"R{radius_mm:g} does not round all {len(edges)} edge(s): {'; '.join(parts)}."
    if fits:
        keep = ",".join(str(index_of.get(ref, -1)) for ref in fits)
        message += f" The other {len(fits)} round together: edges=\"{keep}\" (list_edges indices)."
    return message + " Else a smaller radius, or skip_shorter_mm for slivers."


def _largest_rounds(s, refs, index_of, rounds, radius_mm: float) -> str:
    """', the largest round each takes: 13 R1.99, ...', found by halving
    the step between a round that fits and one that does not; '' for more
    edges than are worth the trials."""
    if len(refs) > s._MAX_RADIUS_SEARCHES:
        return ""
    found = []
    for ref in refs:
        low, high = 0.0, radius_mm
        for _ in range(s._RADIUS_STEPS):
            middle = (low + high) / 2
            low, high = (middle, high) if rounds(ref, middle) else (low, middle)
        largest = math.floor(low * 100) / 100
        found.append(("" if len(refs) == 1 else f"{index_of.get(ref, -1)} ")
                     + (f"R{largest:g}" if largest else "none"))
    label = "the largest round it takes" if len(refs) == 1 else "the largest round each takes"
    return f"; {label}: {', '.join(found)}"


def _variable_fillet(s, radius_mm: float, radii_at_mm, edge_count: int, name: str) -> dict:
    """Fillet the selected edges with a radius that runs straight from end to
    end: radii_at_mm at the ends there, radius_mm at the others."""
    ends = s._selected_edge_ends()
    radii = s._vertex_radii(ends, radii_at_mm, radius_mm)
    feat_mgr = binding.wrap(s._model.FeatureManager, s._mod.IFeatureManager)
    fillet = feat_mgr.FeatureFillet3(
        SW_FILLET_OPT_STRAIGHT_TRANSITION, mm_to_m(radius_mm), 0.0, 0.0, SW_FILLET_TYPE_VARIABLE, 0, 0,
        win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [mm_to_m(r) for r in radii]),  # one per end
        None, None, None, None, None, None,
    )
    if fillet is None:
        raise SolidWorksError("FeatureFillet3 failed (None). Is a radius too large for the geometry?")
    result = s._finish_feature(fillet, name, edges_filleted=edge_count)
    feature = binding.wrap(fillet, s._mod.IFeature)
    s._check_vertex_radii(feature, dict(zip(ends, radii)))
    values = {d["name"]: d["value"] for d in s._dimension_entries(feature)}
    result["vertex_radii"] = []
    for k, (end, radius) in enumerate(zip(ends, radii)):
        dimension = f"{s._vertex_radius_dimension(k)}@{result['feature']}"
        if values.get(dimension) is None or abs(values[dimension] - radius) > 1e-6:
            raise SolidWorksError(f"Could not find the dimension of the radius at {list(end)} ({dimension}).")
        result["vertex_radii"].append({"at_mm": list(end), "radius_mm": radius, "dimension": dimension})
    return result


def _vertex_mm(s, vertex) -> tuple:
    return tuple(round(m_to_mm(c), 4) for c in binding.wrap(vertex, s._mod.IVertex).GetPoint())


def _selected_edge_ends(s) -> list:
    """The ends of the selected edges in the order SolidWorks numbers them for
    a variable fillet: edge by edge as selected, start before end, each once
    (verified)."""
    selmgr = binding.wrap(s._model.SelectionManager, s._mod.ISelectionMgr)
    ends = []
    for i in range(1, selmgr.GetSelectedObjectCount2(-1) + 1):
        edge = binding.wrap(selmgr.GetSelectedObject6(i, -1), s._mod.IEdge)
        vertices = [edge.GetStartVertex(), edge.GetEndVertex()]
        if None in vertices:
            raise SolidWorksError("A variable fillet needs edges with two ends; a full circle has none.")
        for vertex in vertices:
            position = s._vertex_mm(vertex)
            if position not in ends:
                ends.append(position)
    return ends


def _vertex_radii(cls, ends_mm, radii_at_mm, default_mm) -> list:
    """The radius at each edge end: r where a point [x, y, z, r] lies on that
    end, default_mm at the others; pure, unit-tested."""
    radii = [default_mm] * len(ends_mm)
    placed = set()
    for entry in radii_at_mm:
        try:
            x, y, z, radius = (float(v) for v in entry)
        except (TypeError, ValueError):
            raise SolidWorksError(f"radii_at_mm takes [x, y, z, radius] per edge end (got {entry}).") from None
        if radius <= 0:
            raise SolidWorksError(f"A variable fillet needs a radius > 0 at every end (got {radius:g}).")
        at = next((k for k, end in enumerate(ends_mm) if math.dist(end, (x, y, z)) <= cls._VERTEX_TOLERANCE_MM), None)
        if at is None:
            listed = ", ".join(f"({', '.join(f'{c:g}' for c in end)})" for end in ends_mm)
            raise SolidWorksError(f"No end of the edges at ({x:g}, {y:g}, {z:g}); they end at {listed}.")
        if at in placed:
            raise SolidWorksError(f"radii_at_mm gives the end at ({x:g}, {y:g}, {z:g}) a radius twice.")
        placed.add(at)
        radii[at] = radius
    return radii


def _vertex_radius_dimension(k: int) -> str:
    """SolidWorks names the radii of a variable fillet D0, D01, D02, ... in the
    order it got them (verified up to D011)."""
    return "D0" if k == 0 else f"D0{k}"


def _check_vertex_radii(s, feature, radius_at: dict) -> None:
    """Read back the radius SolidWorks gave each end: the radii go in as a bare
    list, so a different numbering would put them on the wrong ends unseen."""
    data = binding.wrap(feature.GetDefinition(), s._mod.IVariableFilletFeatureData2)
    if not data.AccessSelections(s._model, None):
        raise SolidWorksError("Could not read the variable fillet back.")
    try:
        for i in range(data.FilletEdgeCount):
            edge = binding.wrap(data.GetFilletEdgeAtIndex(i), s._mod.IEdge)
            for vertex in (edge.GetStartVertex(), edge.GetEndVertex()):
                end, got = s._vertex_mm(vertex), m_to_mm(data.GetRadius(vertex))
                if end not in radius_at or abs(got - radius_at[end]) > 1e-6:
                    raise SolidWorksError(f"SolidWorks put R{got:g} at {list(end)}, not the radius asked for there.")
    finally:
        data.ReleaseSelectionAccess()


def add_full_round(s, face: str, x_mm: float, y_mm: float, z_mm: float, name: str = "FullRound") -> dict:
    """Round a rib's top off completely: a fillet tangent to the planar face
    facing `face` through the point and to the two opposite flat side faces
    along it that lie closest together. Its radius is half their distance,
    'width_mm', so it follows the rib; there is no radius dimension. Hand
    calculation: a rib w wide and L long loses L w^2 (1/2 - pi/8)."""
    model = s._require_model()
    normal, side = s._parse_face_selector(face, default_side=None)
    centre = s._select_face_through(s._solid_body(), normal, side, (x_mm, y_mm, z_mm), face)
    sides = s._side_faces(centre, normal)
    first, second, width = s._full_round_sides([(f.Normal, s._plane_point_mm(f)) for f in sides])
    selmgr = binding.wrap(model.SelectionManager, s._mod.ISelectionMgr)
    model.ClearSelection2(True)
    for entity, mark in ((sides[first], SW_MARK_FULL_ROUND_SIDE_1), (centre, SW_MARK_FULL_ROUND_CENTRE),
                         (sides[second], SW_MARK_FULL_ROUND_SIDE_2)):
        data = binding.wrap(selmgr.CreateSelectData(), s._mod.ISelectData)
        data.Mark = mark
        if not binding.wrap(entity, s._mod.IEntity).Select4(True, data):
            raise SolidWorksError("Could not select the faces for the full round.")
    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    fillet = feat_mgr.FeatureFillet3(0, 0.0, 0.0, 0.0, SW_FILLET_TYPE_FULL_ROUND, 0, 0,
                                     None, None, None, None, None, None, None)
    if fillet is None:
        raise SolidWorksError(f"SolidWorks could not round the {face} face off between its sides.")
    return s._finish_feature(fillet, name, width_mm=round(width, 4))


def _side_faces(s, centre, normal) -> list:
    """The flat faces along the edges of `centre` that stand square to it, each once."""
    extension = binding.wrap(s._model.Extension, s._mod.IModelDocExtension)
    seen, sides = set(), []
    for edge in binding.wrap(centre, s._mod.IFace2).GetEdges() or ():
        for neighbour in binding.wrap(edge, s._mod.IEdge).GetTwoAdjacentFaces2() or ():
            neighbour = binding.wrap(neighbour, s._mod.IFace2)
            if not binding.wrap(neighbour.GetSurface(), s._mod.ISurface).IsPlane():
                continue
            if abs(sum(a * b for a, b in zip(neighbour.Normal, normal))) > 1e-6:
                continue  # the centre face itself, or a slanted neighbour
            key = bytes(extension.GetPersistReference3(neighbour))
            if key not in seen:
                seen.add(key)
                sides.append(neighbour)
    return sides


def _plane_point_mm(s, face) -> tuple:
    """A point on a planar face's plane (PlaneParams: normal, then root point)."""
    params = binding.wrap(binding.wrap(face, s._mod.IFace2).GetSurface(), s._mod.ISurface).PlaneParams
    return tuple(m_to_mm(c) for c in params[3:6])


def _full_round_sides(sides) -> tuple:
    """Of the side faces [(normal, point on it)], the opposite pair that lies
    closest together: (i, j, distance); pure, unit-tested."""
    pairs = []
    for i, (normal, point) in enumerate(sides):
        for j in range(i + 1, len(sides)):
            other_normal, other_point = sides[j]
            if sum(a * b for a, b in zip(normal, other_normal)) < -0.999999:
                pairs.append((abs(sum((b - a) * n for a, b, n in zip(point, other_point, normal))), i, j))
    if not pairs:
        raise SolidWorksError("A full round needs two opposite flat side faces along the face, such as a rib's sides.")
    pairs.sort()
    if len(pairs) > 1 and pairs[1][0] - pairs[0][0] < 1e-6:
        raise SolidWorksError(f"Two pairs of side faces are equally far apart ({pairs[0][0]:g} mm): the full "
                              "round cannot tell which way to run.")
    distance, i, j = pairs[0]
    return i, j, distance


def add_chamfer(s, distance_mm: float, edges: str = "all", name: str = "Chamfer",
                angle_deg: float = 45.0, from_face: str | None = None) -> dict:
    """Chamfer edges of the part's solid body: distance_mm back along one
    face, at angle_deg to it (45, the default, is symmetric).

    edges: 'all' (default); a world axis 'x'|'y'|'z'; a face outline like
    '+z:outline'; every edge of one feature, 'feature:Boss'; or explicit
    indices like '2,5' from list_edges. Another angle than 45 needs
    from_face, which way the face the distance runs along faces ('-z': the
    underside, the chamfer leaving it at angle_deg, 60 for a printable
    edge). Round an arc the chamfer is a cone. Returns how many edges were
    chamfered and the resulting mass properties.
    """
    s._require_model()
    if distance_mm <= 0:
        raise SolidWorksError(f"distance must be > 0 (got {distance_mm}).")
    if not 0 < angle_deg < 90:
        raise SolidWorksError(f"angle_deg must be between 0 and 90 (got {angle_deg}).")
    if angle_deg != 45 and from_face is None:
        raise SolidWorksError(f"A chamfer at {angle_deg:g} degrees needs from_face: which way the face faces "
                              "that the distance runs along and the angle is measured from, e.g. '-z'.")
    reference = s._parse_direction(from_face) if from_face is not None else None
    body = s._solid_body()
    chamfer, edge_count = s._insert_chamfer(body, edges, distance_mm, angle_deg, flip=False)
    if reference is not None:
        tilts = [s._tilt_deg(face, reference) for face in chamfer.GetFaces() or ()]
        if tilts and all(abs(t - (90 - angle_deg)) < s._CHAMFER_ANGLE_TOLERANCE_DEG for t in tilts):
            # SolidWorks measured from the other face of every edge
            s._model.ClearSelection2(True)
            chamfer.Select2(False, 0)
            binding.wrap(s._model.Extension, s._mod.IModelDocExtension).DeleteSelection2(SW_DELETE_ABSORBED)
            chamfer, edge_count = s._insert_chamfer(s._solid_body(), edges, distance_mm, angle_deg,
                                                       flip=True)
            tilts = [s._tilt_deg(face, reference) for face in chamfer.GetFaces() or ()]
        off = [round(t, 2) for t in tilts if abs(t - angle_deg) >= s._CHAMFER_ANGLE_TOLERANCE_DEG]
        if off or not tilts:
            raise SolidWorksError(f"The chamfer does not leave the {from_face} face at {angle_deg:g} degrees "
                                  f"everywhere (its faces stand at {off or 'none'} to it): chamfer only edges "
                                  f"of the {from_face} face, and edges that run the other way in a call of "
                                  "their own.")
    return s._finish_feature(chamfer, name, edges_chamfered=edge_count)


def _insert_chamfer(s, body, edges: str, distance_mm: float, angle_deg: float, flip: bool):
    """Select the edges and chamfer them; (feature, edge count)."""
    edge_count = s._select_edges(body, edges)
    if edge_count == 0:
        raise SolidWorksError(f"No edges found for selector '{edges}'.")
    feat_mgr = binding.wrap(s._model.FeatureManager, s._mod.IFeatureManager)
    chamfer = feat_mgr.InsertFeatureChamfer(
        SW_FEATURE_CHAMFER_FLIP if flip else 0,  # Options (no tangent propagation)
        SW_CHAMFER_ANGLE_DISTANCE,           # ChamferType (distance + angle)
        mm_to_m(distance_mm),                # Width (the setback distance)
        deg_to_rad(angle_deg),               # Angle (45 deg -> symmetric chamfer)
        0.0,                                 # OtherDist
        0.0, 0.0, 0.0,                       # Vertex chamfer distances
    )
    if chamfer is None:
        raise SolidWorksError(
            "InsertFeatureChamfer failed (None). Is the distance too large for the geometry?"
        )
    return binding.wrap(chamfer, s._mod.IFeature), edge_count


def _tilt_deg(s, face, direction) -> float:
    """The angle between a face and the plane facing `direction`, in degrees:
    between their normals, averaged over the face's facets (a cone's is the
    same all round)."""
    triangles = s._face_triangles(binding.wrap(face, s._mod.IFace2))
    if not triangles:
        return float("nan")
    cosines = [sum(n * d for n, d in zip(normal, direction)) for *_, normal in triangles]
    return math.degrees(math.acos(max(-1.0, min(1.0, sum(cosines) / len(cosines)))))


def add_shell(s, thickness_mm: float, open_face: str | list = "+z") -> dict:
    """Hollow the part to a wall of `thickness_mm`, optionally opening faces.

    open_face: a direction '+z'/'-z'/'+x'/... selects the planar face to remove
    (an open shell), '#5' the face of that list_faces index; a list opens
    several at once; 'none' makes a fully closed hollow. Returns mass
    properties (volume drops to just the walls). InsertFeatureShell returns no
    feature object, so there is no feature name.
    """
    if thickness_mm <= 0:
        raise SolidWorksError(f"thickness must be > 0 (got {thickness_mm}).")
    opened = s._open_faces(open_face)
    model = s._require_model()
    body = s._solid_body()
    model.ClearSelection2(True)
    for selector in opened:
        index = s._face_index(selector)
        if index is None:
            normal, side = s._parse_face_selector(selector)
            face = s._planar_face_by_normal(body, normal, side)
        else:
            faces = s._body_faces(body)
            face = faces[index] if index < len(faces) else None
        if face is None:
            raise SolidWorksError(f"No face '{selector}' to open: see list_faces.")
        if not binding.wrap(face, s._mod.IEntity).Select4(True, None):
            raise SolidWorksError(f"Could not select the face '{selector}'.")

    # Outward=False: the wall grows inward, so the outer size is unchanged.
    model.InsertFeatureShell(mm_to_m(thickness_mm), False)
    rebuilt_ok = bool(model.ForceRebuild3(False))
    props = s.get_mass_properties()["mass_properties"]
    if abs(props["volume_mm3"]) < 1e-6:
        raise SolidWorksError("The shell removed all material; is the wall too thick?")
    return {"ok": True, "open_face": open_face, "rebuild_ok": rebuilt_ok, "mass_properties": props}


def _open_faces(s, open_face) -> list:
    """The faces add_shell opens: [] for 'none', else the selectors, each a
    direction or '#index', checked before SolidWorks is touched."""
    if isinstance(open_face, str) and open_face.strip().lower() in ("none", ""):
        return []
    selectors = [open_face] if isinstance(open_face, str) else list(open_face or [])
    if not selectors:
        raise SolidWorksError("open_face needs a face, a list of faces, or 'none'.")
    for selector in selectors:
        if s._face_index(selector) is None:
            try:
                s._parse_face_selector(str(selector))
            except SolidWorksError as exc:
                raise SolidWorksError(f"open_face '{selector}' is no direction or '#index': {exc}") from exc
    return [str(s).strip().lower() for s in selectors]


def _first_edge_along(s, body, direction):
    """First straight edge parallel to `direction`; returns (p1, p2, dispatch).

    Returns the edge's raw dispatch too so the caller can select the exact
    edge it analysed (keeping a computed flip in lockstep with the selection),
    rather than re-resolving by coordinate. (None, None, None) if no match.
    """
    edges = body.GetEdges()
    if not edges:
        return None, None, None
    if not isinstance(edges, (list, tuple)):
        edges = [edges]
    for edge_dispatch in edges:
        edge = binding.wrap(edge_dispatch, s._mod.IEdge)
        curve = binding.wrap(edge.GetCurve(), s._mod.ICurve)
        if not (curve is not None and curve.IsLine()):
            continue
        start, end = edge.GetStartVertex(), edge.GetEndVertex()
        if start is None or end is None:
            continue
        p1 = binding.wrap(start, s._mod.IVertex).GetPoint()
        p2 = binding.wrap(end, s._mod.IVertex).GetPoint()
        dx, dy, dz = p2[0] - p1[0], p2[1] - p1[1], p2[2] - p1[2]
        length = (dx * dx + dy * dy + dz * dz) ** 0.5
        if length > 1e-9 and abs(dx * direction[0] + dy * direction[1] + dz * direction[2]) / length > 0.999:
            return p1, p2, edge_dispatch
    return None, None, None


def add_linear_pattern(s, count: int, spacing_mm: float, direction: str = "+x",
                       feature_name: str | None = None) -> dict:
    """Repeat a feature `count` times, `spacing_mm` apart, along a direction.

    direction: '+x'/'-x'/'+y'/... (a body edge parallel to that axis sets the
    direction; flip is chosen so the pattern runs the requested way).
    feature_name: the feature to repeat (e.g. 'Hole'); defaults to the most
    recently added feature. Selection marks: direction edge = 1, seed = 4.
    """
    model = s._require_model()
    if count < 2:
        raise SolidWorksError(f"count must be >= 2 (got {count}).")
    if spacing_mm <= 0:
        raise SolidWorksError(f"spacing must be > 0 (got {spacing_mm}).")

    dvec = s._parse_direction(direction)
    body = s._solid_body()
    p1, p2, edge_dispatch = s._first_edge_along(body, dvec)
    if p1 is None:
        raise SolidWorksError(f"No straight edge parallel to {direction} found.")
    along = (p2[0] - p1[0]) * dvec[0] + (p2[1] - p1[1]) * dvec[1] + (p2[2] - p1[2]) * dvec[2]
    flip = along < 0  # pattern follows the edge's p1->p2 dir; flip to match `direction`

    seed = feature_name or s._last_feature_name()
    selmgr = binding.wrap(model.SelectionManager, s._mod.ISelectionMgr)
    model.ClearSelection2(True)
    select_data = binding.wrap(selmgr.CreateSelectData(), s._mod.ISelectData)
    select_data.Mark = 1
    if not binding.wrap(edge_dispatch, s._mod.IEntity).Select4(False, select_data):
        raise SolidWorksError("Could not select the direction edge.")
    ext = binding.wrap(model.Extension, s._mod.IModelDocExtension)
    if not ext.SelectByID2(seed, "BODYFEATURE", 0.0, 0.0, 0.0, True, 4, None, 0):
        raise SolidWorksError(f"Could not select the seed feature '{seed}'.")

    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    pattern = feat_mgr.FeatureLinearPattern(count, mm_to_m(spacing_mm), 1, 0.0,
                                            flip, False, "", "")
    if pattern is None:
        raise SolidWorksError("FeatureLinearPattern failed (None). Do all instances fit on the part?")
    return s._finish_feature(pattern, "LinearPattern", instances=count,
                                seed=seed, direction=direction)


def _cylindrical_face_near(s, body, cx_mm, cy_mm):
    """Raw dispatch of the CYLINDRICAL face whose bbox-centre (x,y) is nearest
    (cx,cy) and within tolerance, else None.

    Verifies the surface is actually a cylinder (not a cone/fillet/sphere) and
    applies a distance floor, mirroring the rigour of _planar_face_by_normal.
    """
    faces = body.GetFaces()
    if not faces:
        return None
    if not isinstance(faces, (list, tuple)):
        faces = [faces]
    best, best_d = None, None
    for face_dispatch in faces:
        face = binding.wrap(face_dispatch, s._mod.IFace2)
        surface = binding.wrap(face.GetSurface(), s._mod.ISurface)
        if surface is None or not surface.IsCylinder():
            continue
        box = face.GetBox()
        if not box or len(box) < 6:
            continue
        ccx = m_to_mm((box[0] + box[3]) / 2)
        ccy = m_to_mm((box[1] + box[4]) / 2)
        d = (ccx - cx_mm) ** 2 + (ccy - cy_mm) ** 2
        if best_d is None or d < best_d:
            best_d, best = d, face_dispatch
    if best is None or best_d > s._CYL_AXIS_TOLERANCE_MM ** 2:
        return None
    return best


def add_circular_pattern(s, count: int, center_x_mm: float, center_y_mm: float,
                         feature_name: str | None = None) -> dict:
    """Repeat a feature `count` times evenly around 360 deg about an axis.

    The axis is the cylindrical face nearest (center_x_mm, center_y_mm) -- e.g.
    a centre hole drilled there. feature_name defaults to the last feature.
    A bolt circle: drill a centre hole + one bolt hole, then pattern the bolt
    hole. Selection marks: axis face = 1, seed feature = 4; the per-instance
    angle is 360/count degrees.
    """
    model = s._require_model()
    if count < 2:
        raise SolidWorksError(f"count must be >= 2 (got {count}).")

    body = s._solid_body()
    face = s._cylindrical_face_near(body, center_x_mm, center_y_mm)
    if face is None:
        raise SolidWorksError(
            f"No cylindrical face found at ({center_x_mm}, {center_y_mm}) to use as the axis. "
            "Drill a centre hole there first."
        )
    seed = feature_name or s._last_feature_name()
    selmgr = binding.wrap(model.SelectionManager, s._mod.ISelectionMgr)
    model.ClearSelection2(True)
    select_data = binding.wrap(selmgr.CreateSelectData(), s._mod.ISelectData)
    select_data.Mark = 1
    if not binding.wrap(face, s._mod.IEntity).Select4(True, select_data):
        raise SolidWorksError("Could not select the axis face.")
    ext = binding.wrap(model.Extension, s._mod.IModelDocExtension)
    if not ext.SelectByID2(seed, "BODYFEATURE", 0.0, 0.0, 0.0, True, 4, None, 0):
        raise SolidWorksError(f"Could not select the seed feature '{seed}'.")

    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    pattern = feat_mgr.FeatureCircularPattern(count, deg_to_rad(360.0) / count, False, "")
    if pattern is None:
        raise SolidWorksError("FeatureCircularPattern failed (None).")
    return s._finish_feature(pattern, "CircularPattern", instances=count,
                                seed=seed, center_mm=[center_x_mm, center_y_mm])


def add_mirror(s, plane: str, offset_mm: float = 0.0, features: list | None = None,
               name: str = "Mirror") -> dict:
    """Mirror features, or the whole body, about a plane moved offset_mm.

    plane 'front' / 'top' / 'right' mirrors about z / y / x = offset_mm; the
    name of another plane in the part (e.g. 'Plane1') mirrors about that
    plane moved offset_mm along its normal.
    features are list_features names; their copies follow them, so changing
    a seed's dimension changes its copy too. Without features the body is
    mirrored and merged: model half of a symmetric part and mirror it about
    the face where the halves meet. The plane's position comes back as the
    dimension `plane_offset`. SolidWorks quietly builds a mirror whose copy
    lands outside the part or on its seed; that fails here instead, and the
    part stays as it was.
    """
    if features is not None and not features:
        raise SolidWorksError("features is empty: name the features to mirror, or leave it out to mirror the body.")
    model = s._require_model()
    _, label = s._named_plane(plane)
    key = str(plane).lower()
    where = (f"{s._MIRROR_AXES[key]} = {offset_mm:g}" if key in s._MIRROR_AXES
             else f"{label} + {offset_mm:g} mm")
    seeds = [s._history_feature(n) for n in features or ()]
    mirror_plane, created = s._plane_at(plane, offset_mm)
    model.ClearSelection2(True)
    if seeds:
        for seed in seeds:
            if not seed.Select2(True, SW_MARK_MIRROR_FEATURE):
                raise SolidWorksError(f"Could not select '{seed.Name}'.")
    else:
        select_data = binding.wrap(binding.wrap(model.SelectionManager, s._mod.ISelectionMgr)
                                   .CreateSelectData(), s._mod.ISelectData)
        select_data.Mark = SW_MARK_MIRROR_BODY
        if not s._solid_body().Select2(False, select_data):
            raise SolidWorksError("Could not select the body.")
    if not mirror_plane.Select2(True, SW_MARK_MIRROR_PLANE):
        raise SolidWorksError(f"Could not select the mirror plane at {where}.")
    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    mirror = binding.wrap(feat_mgr.InsertMirrorFeature2(not seeds, False, not seeds, False,
                                                        SW_FEATURE_SCOPE_ALL_BODIES), s._mod.IFeature)
    model.ForceRebuild3(False)
    problem = s._mirror_problem(mirror, bool(seeds), where)
    if problem:
        raise SolidWorksError(problem)  # run_guarded removes the mirror and its plane
    if created and mirror_plane.Select2(False, 0):
        model.BlankRefGeom()  # construction geometry; keep screenshots clean
    model.ClearSelection2(True)
    dimensions = {"plane_offset": s._first_dimension_name(mirror_plane)} if created else {}
    return s._finish_feature(mirror, name, dimensions=dimensions, fully_defined=True)


def _mirror_problem(mirror, of_features: bool, where: str) -> str | None:
    """Why the mirror just built is no good, or None."""
    if mirror is None:
        if of_features:
            return f"SolidWorks built no mirror about {where}: mirror features, not sketches."
        return (f"SolidWorks built no mirror about {where}: the mirrored body must touch the original. "
                "Put the plane on the face where the halves meet.")
    code, warning = mirror.GetErrorCode2()
    if code:
        return (f"SolidWorks flags the mirror about {where} ({'warning' if warning else 'error'} {code}): "
                "a copy lands outside the part, or on top of its seed (a seed on the plane). "
                "Put the plane where every copy lands in material.")
    return None
