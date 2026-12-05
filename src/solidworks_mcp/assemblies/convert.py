"""Convert an assembly into a part."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session


@tool(domain="assemblies.convert")
async def save_assembly_as_part(output: str, mode: str = "all") -> dict:
    """Save the current assembly as one part (File > Save As > Part).

    mode 'all' turns every visible, unsuppressed component into a body of one
    multi-body part -- the four cores of an assembly become one part --
    'exterior_components' keeps only the components visible from outside,
    'exterior_faces' saves the outside faces as surface bodies (a surface part,
    which insert_part cannot take). The assembly stays open. The new .sldprt is
    opened once to report its bodies and total solid volume, then closed unless
    it was already open. A STEP holding an assembly is first opened with
    open_assembly, then saved here; the part can then go into another part with
    insert_part and be combined. The output must not be open, a component of
    the assembly, or the assembly itself.
    """
    return await _call(_session.save_assembly_as_part, output, mode)
