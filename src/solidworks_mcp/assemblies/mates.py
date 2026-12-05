"""Assembly mates."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session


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
