"""Status and diagnostics tools."""

from .registry import tool
from .runtime import _call, _call_without_solidworks, _session


@tool(domain="system")
async def get_status() -> dict:
    """Report whether SolidWorks is reachable, its revision, this server's version, and the active/current part."""
    return await _call(_session.get_status)
