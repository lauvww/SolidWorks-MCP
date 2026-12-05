"""Pockets, slots and other cuts."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session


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
