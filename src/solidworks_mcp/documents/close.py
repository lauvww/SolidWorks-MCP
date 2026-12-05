"""Close documents."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session
from ..errors import SolidWorksError


@tool(domain="documents.close")
async def close_part(save: bool = False) -> dict:
    """Close the current part or assembly without saving (export/save first if needed).

    With no current document it closes SolidWorks' active one, but only when
    that has no unsaved changes.
    """
    return await _call(_session.close_part, save)

# --- session operations -----------------------------------------------------

def close_part(s, save: bool = False) -> dict:
    """Close the current document (part or assembly). CloseDoc never prompts.

    Without a current document it closes SolidWorks' active one, but only
    when that has no unsaved changes: closing never asks, so they would be
    lost.
    """
    if save:
        raise SolidWorksError("Saving on close is not supported yet; use 'save_part', 'save_assembly' or 'export' first.")
    if s._model is None:
        return s._close_active_document()
    title = s._require_model().GetTitle()
    s._sw.CloseDoc(title)
    s._model = None
    return {"ok": True, "closed": title}
