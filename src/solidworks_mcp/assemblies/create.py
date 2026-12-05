"""Create assemblies."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session
import os
from .. import binding
from ..constants import SW_PREF_DEFAULT_TEMPLATE_ASSEMBLY
from ..errors import SolidWorksError


@tool(domain="assemblies.create")
async def new_assembly() -> dict:
    """Create a new empty assembly document; it becomes the current document.

    Assemblies compose saved parts: insert_component places each part, add_mate
    constrains them, check_interference proves nothing overlaps.
    """
    return await _call(_session.new_assembly)

# --- session operations -----------------------------------------------------

def new_assembly(s) -> dict:
    """Create a new empty assembly; it becomes the current document."""
    sw = s._ensure()
    template = sw.GetUserPreferenceStringValue(SW_PREF_DEFAULT_TEMPLATE_ASSEMBLY)
    model = None
    if template and os.path.isfile(template):
        model = binding.wrap(sw.NewDocument(template, 0, 0, 0), s._mod.IModelDoc2)
    if model is None:
        # Fallback avoids a "template not found" modal dialog, as new_part does.
        model = binding.wrap(sw.NewAssembly(), s._mod.IModelDoc2)
    if model is None:
        raise SolidWorksError(
            "Could not create a new assembly (template and NewAssembly both failed)."
        )
    s._model = model
    return {"ok": True, "title": model.GetTitle()}
