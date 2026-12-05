"""Solid-body tools."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session


@tool(domain="parts.bodies")
async def list_bodies() -> dict:
    """List the part's solid bodies: name, volume and bounding box.

    A part holds several after merge=False or split_body; combine_bodies joins
    them again.
    """
    return await _call(_session.list_bodies)


@tool(domain="parts.bodies")
async def combine_bodies(operation: str, main: str, tools: list | None = None, name: str = "Combine") -> dict:
    """Combine solid bodies of the part into `main` (a list_bodies name).

    operation 'add' joins the tools to main, 'subtract' cuts them out of it,
    'common' keeps only what main shares with them. tools: body names, every
    other body by default. Returns mass properties and the bodies left, the
    main body's volume before and after (removed_mm3 for subtract, added_mm3
    for add: what the operation took out or put in) and, per tool body, its
    volume and the volume it shared with main (overlap_mm3, with the box of
    that shared region). For subtract that overlap is what the body cut; for
    add it is the material that would have been counted twice; for common it is
    what survives. overlap_mm3 is null when it could not be measured. Tool
    bodies that overlap each other each report their own overlap, so their sum
    can exceed the total removed.
    """
    return await _call(_session.combine_bodies, operation, main, tools, name)


@tool(domain="parts.bodies")
async def insert_part(path: str, configuration: str = "", break_link: bool = False,
                      planes: bool = False) -> dict:
    """Insert another part's solid bodies into the current part (Insert > Part).

    The part comes in at its own origin as a derived feature, so parts modelled
    in one coordinate system line up without placement. Its bodies join this
    part's list: use combine_bodies to add, subtract or intersect them (a blank,
    a flow domain or an exhaust volume cut out of a core). Linked by default: a
    change in the source part rebuilds here; break_link=True copies the bodies
    with no link. planes also brings the source's reference planes. Only
    .sldprt files; import a STEP with open_part and save it first. The source is
    read from disk. inserted lists each body that came in, with volume and box.
    """
    return await _call(_session.insert_part, path, configuration, break_link, planes)


@tool(domain="parts.bodies")
async def delete_bodies(bodies: list, name: str = "DeleteBody") -> dict:
    """Delete solid bodies by name (list_bodies names), as one Delete Body feature.

    For bodies that came in with insert_part but cannot be combined away (no
    overlap with the part, or the wrong leftover). At least one body must
    remain. Returns the bodies left.
    """
    return await _call(_session.delete_bodies, bodies, name)


@tool(domain="parts.bodies")
async def keep_bodies(bodies: list, name: str = "KeepBody") -> dict:
    """Keep only the named solid bodies and delete every other one.

    The inverse of delete_bodies: after inserting several parts, name what the
    result needs (the core, the blank) and the rest goes. Keeping every body is
    a no-op. Returns the bodies left.
    """
    return await _call(_session.keep_bodies, bodies, name)


@tool(domain="parts.bodies")
async def split_body(plane: str, name: str = "Split") -> dict:
    """Split the part's body in two along a plane (front/top/right or a plane by name).

    The two bodies come back by name: combine them differently, or check each
    with list_bodies. Use add_plane first for a cut anywhere else.
    """
    return await _call(_session.split_body, plane, name)
