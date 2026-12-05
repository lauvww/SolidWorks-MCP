"""Save documents."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session


@tool(domain="documents.save")
async def save_part(path: str) -> dict:
    """Save the current part to a native .sldprt file (so it can be reopened/edited)."""
    return await _call(_session.save_part, path)


@tool(domain="documents.save")
async def save_assembly(path: str) -> dict:
    """Save the current assembly to a native .sldasm file (so it can be reopened)."""
    return await _call(_session.save_assembly, path)
