"""Close documents."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session


@tool(domain="documents.close")
async def close_part(save: bool = False) -> dict:
    """Close the current part or assembly without saving (export/save first if needed).

    With no current document it closes SolidWorks' active one, but only when
    that has no unsaved changes.
    """
    return await _call(_session.close_part, save)
