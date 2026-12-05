"""Export documents."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session
import os
from ..constants import EXPORT_FORMATS, SW_DOC_ASSEMBLY, SW_SAVE_AS_CURRENT_VERSION, SW_SAVE_AS_OPTIONS_SILENT, SW_STL_ANGLE_TOLERANCE, SW_STL_DEVIATION, SW_STL_QUALITY, SW_STL_QUALITY_COARSE, SW_STL_QUALITY_CUSTOM, SW_STL_QUALITY_FINE, SW_TOGGLE_STL_DONT_TRANSLATE, SW_TOGGLE_STL_ONE_FILE
from ..errors import SolidWorksError
from ..units import deg_to_rad, mm_to_m


@tool(domain="documents.exchange")
async def export(path: str, file_format: str | None = None, quality: str = "fine",
                 deviation_mm: float | None = None, angle_deg: float | None = None,
                 per_component: bool = False) -> dict:
    """Export the current part or assembly to STEP/STL/IGES/Parasolid/3MF (format from extension).

    Silent (no prompts). Verifies the file appears on disk and reports its size.
    For STL/3MF, tessellation resolution is set first: quality 'coarse'|'fine'
    (default 'fine' for print quality), or pass deviation_mm (+ optional angle_deg)
    for a reproducible custom resolution (overrides quality). Ignored for other formats.
    An assembly goes to STL as one file, or one file per component with
    per_component=True (SolidWorks names them); `files` lists what was written.
    STL/3MF keep the part's or assembly's own coordinates (`frame`), also per
    component, so a mesh measures back where the model is; slicers place it anyway.
    """
    return await _call(_session.export, path, file_format, quality, deviation_mm, angle_deg, per_component)

# --- session operations -----------------------------------------------------

def _apply_stl_resolution(s, quality: str, deviation_mm, angle_deg) -> dict:
    """Set the global STL/3MF tessellation prefs; return the prior values.

    quality 'coarse'|'fine'; or pass deviation_mm (+ optional angle_deg) for a
    reproducible Custom resolution (overrides quality). Caller MUST restore the
    returned values afterwards -- these are application-wide preferences.
    """
    if deviation_mm is not None and deviation_mm <= 0:
        raise SolidWorksError(f"deviation_mm must be > 0 (got {deviation_mm}).")
    if angle_deg is not None and angle_deg <= 0:
        raise SolidWorksError(f"angle_deg must be > 0 (got {angle_deg}).")
    levels = {"coarse": SW_STL_QUALITY_COARSE, "fine": SW_STL_QUALITY_FINE}
    if deviation_mm is None and quality not in levels:
        raise SolidWorksError(f"quality must be 'coarse' or 'fine' (got '{quality}').")

    sw = s._sw
    old = {
        "quality": sw.GetUserPreferenceIntegerValue(SW_STL_QUALITY),
        "deviation": sw.GetUserPreferenceDoubleValue(SW_STL_DEVIATION),
        "angle": sw.GetUserPreferenceDoubleValue(SW_STL_ANGLE_TOLERANCE),
    }
    if deviation_mm is not None:
        sw.SetUserPreferenceIntegerValue(SW_STL_QUALITY, SW_STL_QUALITY_CUSTOM)
        sw.SetUserPreferenceDoubleValue(SW_STL_DEVIATION, mm_to_m(deviation_mm))
        if angle_deg is not None:
            sw.SetUserPreferenceDoubleValue(SW_STL_ANGLE_TOLERANCE, deg_to_rad(angle_deg))
    else:
        sw.SetUserPreferenceIntegerValue(SW_STL_QUALITY, levels[quality])
    return old


def _restore_stl_resolution(s, old: dict) -> None:
    """Restore STL prefs saved by _apply_stl_resolution (no lasting side effect)."""
    sw = s._sw
    sw.SetUserPreferenceIntegerValue(SW_STL_QUALITY, old["quality"])
    sw.SetUserPreferenceDoubleValue(SW_STL_DEVIATION, old["deviation"])
    sw.SetUserPreferenceDoubleValue(SW_STL_ANGLE_TOLERANCE, old["angle"])


def export(s, path: str, file_format: str | None = None, quality: str = "fine",
           deviation_mm: float | None = None, angle_deg: float | None = None,
           per_component: bool = False) -> dict:
    """Export the current part (STEP/STL/IGES/Parasolid/3MF/image) via SaveAs3.

    Silent (no overwrite prompt). Success is verified by checking the file
    actually appears on disk, because SaveAs3's return code is unreliable.

    For STL/3MF, tessellation resolution is applied first (and restored after):
    quality 'coarse'|'fine' (default 'fine' for print quality), or pass
    deviation_mm (+ optional angle_deg) for a reproducible Custom resolution
    (overrides quality). Ignored for STEP/IGES/Parasolid/images. An
    assembly goes to STL as one file, or with per_component=True as one file
    per component next to `path`; `files` lists what was written. A mesh
    keeps the document's coordinates (`frame`: 'part' or 'assembly', also
    per component), where SolidWorks would move an STL to positive space.
    """
    model = s._require_model()
    fmt = (file_format or os.path.splitext(path)[1].lstrip(".")).lower()
    if fmt not in EXPORT_FORMATS:
        raise SolidWorksError(
            f"Unknown export format '{fmt}'. Allowed: {sorted(EXPORT_FORMATS)}."
        )
    assembly_stl = fmt == "stl" and int(model.GetType()) == SW_DOC_ASSEMBLY
    if per_component and not assembly_stl:
        raise SolidWorksError("per_component is for an assembly exported to STL.")
    abs_path = os.path.abspath(path)
    result = {"ok": True, "path": abs_path, "format": fmt}
    files = [abs_path]
    if fmt in s._MESH_EXPORT_FORMATS:
        old = s._apply_stl_resolution(quality, deviation_mm, angle_deg)
        together = s._sw.GetUserPreferenceToggle(SW_TOGGLE_STL_ONE_FILE)
        in_place = s._sw.GetUserPreferenceToggle(SW_TOGGLE_STL_DONT_TRANSLATE)
        try:
            # a mesh measured back, or files per component, must line up with the model
            s._sw.SetUserPreferenceToggle(SW_TOGGLE_STL_DONT_TRANSLATE, True)
            if assembly_stl:  # SolidWorks' own setting would decide, and the user's may be per part
                s._sw.SetUserPreferenceToggle(SW_TOGGLE_STL_ONE_FILE, not per_component)
            if per_component:
                files = s._write_stl_per_component(abs_path)
            else:
                s._write_via_saveas3(abs_path)
        finally:
            s._sw.SetUserPreferenceToggle(SW_TOGGLE_STL_DONT_TRANSLATE, in_place)
            s._sw.SetUserPreferenceToggle(SW_TOGGLE_STL_ONE_FILE, together)
            s._restore_stl_resolution(old)
        result["resolution"] = "custom" if deviation_mm is not None else quality
        result["frame"] = "assembly" if int(model.GetType()) == SW_DOC_ASSEMBLY else "part"
    else:
        s._write_via_saveas3(abs_path)
    result["files"] = files
    result["bytes"] = sum(os.path.getsize(f) for f in files)
    return result


def _write_stl_per_component(s, abs_path: str) -> list:
    """SaveAs3 the assembly to STL one file per component; return the files
    that appeared or changed in the folder (SolidWorks names them itself)."""
    folder = os.path.dirname(abs_path)
    os.makedirs(folder, exist_ok=True)

    def stl_files():
        return {os.path.join(folder, f): os.path.getmtime(os.path.join(folder, f))
                for f in os.listdir(folder) if f.lower().endswith(".stl")}

    before = stl_files()
    s._model.SaveAs3(abs_path, SW_SAVE_AS_CURRENT_VERSION, SW_SAVE_AS_OPTIONS_SILENT)
    written = sorted(f for f, mtime in stl_files().items() if before.get(f) != mtime)
    if not written:
        raise SolidWorksError(f"SolidWorks wrote no STL files into {folder}.")
    return written
