"""Create drawings."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session
import os
from .. import binding
from ..constants import DRAWING_FORMATS, SW_DWG_PAPER_A4, SW_IMPORT_ENTIRE_MODEL, SW_INSERT_DIMENSIONS, SW_PREF_DEFAULT_TEMPLATE_DRAWING
from ..errors import SolidWorksError


@tool(domain="drawings.create")
async def make_drawing(path: str) -> dict:
    """Make a 2D drawing of the current part: a PDF, or an editable .slddrw.

    Front, top and right views in European (first angle) projection plus an
    isometric view, on an A4 sheet at the scale SolidWorks picks, with the
    model's own dimensions, each shown once: a dimensioned sketch to print or
    send. Save the part first (save_part): the drawing refers to its file.
    """
    return await _call(_session.make_drawing, path)

# --- session operations -----------------------------------------------------

def make_drawing(s, path: str) -> dict:
    """A 2D drawing of the current part, saved as PDF or as an editable .slddrw.

    Front, top and right views in European (first angle) projection plus an
    isometric view, on an A4 sheet at the scale SolidWorks picks, with the
    model's own dimensions, each shown once. The drawing refers to the part's
    file, so the part must have been saved; unsaved changes show in a PDF
    but not when a saved drawing is opened later.
    """
    fmt = os.path.splitext(path)[1].lstrip(".").lower()
    if fmt not in DRAWING_FORMATS:
        raise SolidWorksError(f"A drawing is saved as {' or '.join(sorted(DRAWING_FORMATS))} (got '{fmt}').")
    s._require_part()
    part_path = s._model.GetPathName()
    if not part_path:
        raise SolidWorksError("Save the part first (save_part): the drawing refers to its file.")
    template = s._sw.GetUserPreferenceStringValue(SW_PREF_DEFAULT_TEMPLATE_DRAWING)
    drawing = binding.wrap(s._sw.NewDocument(template, SW_DWG_PAPER_A4, 0.0, 0.0), s._mod.IModelDoc2)
    if drawing is None:
        raise SolidWorksError(f"SolidWorks could not start a drawing from the template '{template}'.")
    try:
        sheets = binding.wrap(drawing, s._mod.IDrawingDoc)
        if not sheets.Create1stAngleViews2(part_path):
            raise SolidWorksError("SolidWorks could not place the front, top and right views.")
        iso = binding.wrap(sheets.CreateDrawViewFromModelView3(part_path, s._isometric_view_name(),
                                                               0.24, 0.16, 0.0), s._mod.IView)
        if iso is None:
            raise SolidWorksError("SolidWorks could not place the isometric view.")
        iso.UseSheetScale = True
        # DuplicateDims True leaves out repeats: each dimension in one view
        dimensions = sheets.InsertModelAnnotations3(SW_IMPORT_ENTIRE_MODEL, SW_INSERT_DIMENSIONS,
                                                    True, True, False, False) or ()
        views = []
        view = binding.wrap(sheets.GetFirstView(), s._mod.IView)  # the sheet itself comes first
        view = binding.wrap(view.GetNextView(), s._mod.IView)
        while view is not None:
            views.append(view.GetName2())
            view = binding.wrap(view.GetNextView(), s._mod.IView)
        scale = binding.wrap(sheets.GetCurrentSheet(), s._mod.ISheet).GetProperties2()[2:4]
        abs_path = os.path.abspath(path)
        s._write_via_saveas3(abs_path, drawing)
    finally:
        # saved, the drawing is named after the part ('holed_box - Sheet1'),
        # so the title it started with no longer closes it (verified)
        s._sw.CloseDoc(drawing.GetTitle())
    return {"ok": True, "path": abs_path, "bytes": os.path.getsize(abs_path), "views": views,
            "dimensions": len(dimensions), "scale": f"{scale[0]:g}:{scale[1]:g}"}
