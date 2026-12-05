"""Create assemblies."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session


@tool(domain="assemblies.create")
async def new_assembly() -> dict:
    """Create a new empty assembly document; it becomes the current document.

    Assemblies compose saved parts: insert_component places each part, add_mate
    constrains them, check_interference proves nothing overlaps.
    """
    return await _call(_session.new_assembly)
