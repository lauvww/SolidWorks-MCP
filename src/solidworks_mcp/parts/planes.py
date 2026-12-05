"""Reference planes and profiles built on them."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session


@tool(domain="parts.planes")
async def cut_profile_through_plane(points_mm: list, plane: str, depth_mm: float | None = None,
                                    name: str = "Cut", corner_radii_mm: float | list | None = None,
                                    keep_inside: bool = False) -> dict:
    """Cut a polygon sketched on a reference plane, symmetric about that plane.

    plane: 'front' (z = 0), 'top' (y = 0), 'right' (x = 0) or the name of another
    plane in the part ('Plane1'); points_mm = 3D [x, y, z] points ON that plane
    (e.g. x = 0 for 'right'), or all [u, v] in the plane's own frame (as
    add_plane and add_sketch give it). Cuts through all in
    both directions (depth_mm omitted) or depth_mm in total, centred on the
    plane. For shapes seen from the side: wedges, windows, symmetric recesses.
    corner_radii_mm rounds the corners as for add_extruded_profile.
    keep_inside=True cuts away everything OUTSIDE the profile (through all):
    extrude the front view, cut the side view with keep_inside, and the part is
    the 3D shape both views agree on. Returns mass properties.
    """
    return await _call(_session.cut_profile_through_plane, points_mm, plane, depth_mm, name, corner_radii_mm,
                       keep_inside)


@tool(domain="parts.planes")
async def add_plane(base: str = "front", offset_mm: float = 0.0, angle_deg: float = 0.0,
                    about: str | None = None, name: str | None = None) -> dict:
    """Make a reference plane to sketch on: an offset or a turned plane, its position a dimension.

    base moved offset_mm along its normal (base: front/top/right or a plane by
    name), or a default plane turned angle_deg about a model axis it holds,
    about='x'/'y'/'z' (front holds x and y, top x and z, right y and z), by the
    right-hand rule. For both, turn first, then offset that plane. Returns its
    name for plane= arguments, and origin_mm, normal, x_axis and y_axis: a point
    (u, v) on it is origin + u x_axis + v y_axis.
    """
    return await _call(_session.add_plane, base, offset_mm, angle_deg, about, name)


@tool(domain="parts.planes")
async def add_extruded_profile_on_plane(points_mm: list, plane: str, depth_mm: float, reverse: bool = False,
                                        name: str = "Extrude",
                                        corner_radii_mm: float | list | None = None, draft_deg: float = 0.0,
                                        merge: bool = True) -> dict:
    """Extrude a polygon drawn on a reference plane, such as one add_plane made at an angle.

    points_mm = 3D [x, y, z] points ON the plane (origin + u x_axis + v y_axis
    from add_plane), or all [u, v] in that frame. depth_mm along the plane's normal, or the other way with
    reverse=True; merged with the part. corner_radii_mm, draft_deg and merge
    work as for add_extruded_profile. Returns mass properties.
    """
    return await _call(_session.add_extruded_profile_on_plane, points_mm, plane, depth_mm, reverse, name,
                       corner_radii_mm, draft_deg, merge)
