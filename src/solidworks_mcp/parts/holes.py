"""Holes, bosses, threads, ribs and text."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session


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
