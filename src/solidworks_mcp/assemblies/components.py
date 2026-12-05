"""Assembly components."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session


@tool(domain="assemblies.components")
async def delete_component(component: str) -> dict:
    """Remove a component from the current assembly, with the mates that hold it.

    component: its name in list_components ("Bracket-1", or "Bracket" while
    there is one). Returns the mates deleted, the components left and the
    assembly's mass properties.
    """
    return await _call(_session.delete_component, component)


@tool(domain="assemblies.components")
async def insert_component(path: str, x_mm: float = 0.0, y_mm: float = 0.0,
                           z_mm: float = 0.0, fixed: bool | None = None) -> dict:
    """Insert a .sldprt, or a .sldasm as a sub-assembly, with its ORIGIN at (x, y, z) mm.

    The part's own origin lands exactly on that point, and the placement is read
    back and verified. fixed=True pins the component; fixed=False leaves it free
    for mates. The default fixes only the FIRST component, giving the assembly a
    ground to build against. Returns the component's name, placement and box.
    """
    return await _call(_session.insert_component, path, x_mm, y_mm, z_mm, fixed)


@tool(domain="assemblies.components")
async def list_components() -> dict:
    """List the assembly's components (name, path, fixed, position, rotation, bounding box) and mates.

    Positions are in mm and rotations in degrees, both in assembly coordinates;
    the bounding box of each component is in assembly coordinates too. Each
    mate gives its name, SolidWorks type, the dimension of a distance or angle
    mate, and an error when SolidWorks flags it. A component that shows no
    geometry carries a `problem` (see replace_component).
    """
    return await _call(_session.list_components)


@tool(domain="assemblies.components")
async def replace_component(name: str, path: str, reattach_mates: bool = True) -> dict:
    """Put another part or assembly file in the place of a component of the current assembly.

    Keeps its position and, with reattach_mates, its mates where they still
    find their faces; `mate_errors` lists the ones that do not. Also the cure
    for a component that vanished after its part was made anew under the same
    path. Returns the new component (name, path, placement, bounding box).
    """
    return await _call(_session.replace_component, name, path, reattach_mates)


@tool(domain="assemblies.components")
async def set_component_transform(name: str, x_mm: float, y_mm: float, z_mm: float,
                                  rx_deg: float = 0.0, ry_deg: float = 0.0,
                                  rz_deg: float = 0.0) -> dict:
    """Move/rotate a component: its origin to (x, y, z) mm, rotated rx/ry/rz degrees.

    name is the component name ('Bed' or 'Bed-1'); rotations apply X, then Y,
    then Z about the assembly axes, and work on a fixed component too. The
    transform is read back and compared, so a move SolidWorks ignored (e.g. one
    already pinned by mates) fails loudly instead of silently leaving the part
    where it was.
    """
    return await _call(_session.set_component_transform, name, x_mm, y_mm, z_mm,
                       rx_deg, ry_deg, rz_deg)
