"""Measure and inspect parts."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session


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
