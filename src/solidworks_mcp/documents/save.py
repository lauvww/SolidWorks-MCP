"""Save documents."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session
import os
from ..constants import SW_SAVE_AS_CURRENT_VERSION, SW_SAVE_AS_OPTIONS_SILENT
from ..errors import SolidWorksError


@tool(domain="documents.save")
async def save_part(path: str) -> dict:
    """Save the current part to a native .sldprt file (so it can be reopened/edited)."""
    return await _call(_session.save_part, path)


@tool(domain="documents.save")
async def save_assembly(path: str) -> dict:
    """Save the current assembly to a native .sldasm file (so it can be reopened)."""
    return await _call(_session.save_assembly, path)

# --- session operations -----------------------------------------------------

def _write_via_saveas3(s, abs_path: str, document=None) -> None:
    """SaveAs3 `document` (the current one by default) to abs_path, silent,
    and verify the file was actually (re)written.

    Checks the modification time advanced, so a silent SaveAs3 failure over a
    pre-existing file (locked/read-only target) is not reported as success.
    """
    os.makedirs(os.path.dirname(abs_path), exist_ok=True)
    before = os.path.getmtime(abs_path) if os.path.isfile(abs_path) else None
    result = (document or s._model).SaveAs3(abs_path, SW_SAVE_AS_CURRENT_VERSION, SW_SAVE_AS_OPTIONS_SILENT)
    if not os.path.isfile(abs_path) or (before is not None and os.path.getmtime(abs_path) == before):
        raise SolidWorksError(
            f"Write failed: '{abs_path}' was not (re)written; SaveAs3 returned {result}. "
            "Is the file open or locked?"
        )


def save_part(s, path: str) -> dict:
    """Save the current part to a native .sldprt file (silent)."""
    s._require_model()
    abs_path = os.path.abspath(path)
    if not abs_path.lower().endswith(".sldprt"):
        abs_path += ".sldprt"
    s._write_via_saveas3(abs_path)
    return {"ok": True, "path": abs_path, "bytes": os.path.getsize(abs_path)}


def save_assembly(s, path: str) -> dict:
    """Save the current assembly to a native .sldasm file (silent)."""
    s._require_assembly()
    abs_path = os.path.abspath(path)
    if not abs_path.lower().endswith(".sldasm"):
        abs_path += ".sldasm"
    s._write_via_saveas3(abs_path)
    return {"ok": True, "path": abs_path, "bytes": os.path.getsize(abs_path)}
