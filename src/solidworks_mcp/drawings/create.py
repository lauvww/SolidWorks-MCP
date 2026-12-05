"""Create drawings."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session


@tool(domain="drawings.create")
async def make_drawing(path: str) -> dict:
    """Make a 2D drawing of the current part: a PDF, or an editable .slddrw.

    Front, top and right views in European (first angle) projection plus an
    isometric view, on an A4 sheet at the scale SolidWorks picks, with the
    model's own dimensions, each shown once: a dimensioned sketch to print or
    send. Save the part first (save_part): the drawing refers to its file.
    """
    return await _call(_session.make_drawing, path)
