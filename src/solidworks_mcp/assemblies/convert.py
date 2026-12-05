"""Convert an assembly into a part."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session
import os
try:
    import pythoncom
    import win32com.client
    import win32gui
except ImportError:  # off Windows the server still lists its tools
    pythoncom = win32com = win32gui = None
from .. import binding
from ..constants import SW_BODY_SHEET, SW_BODY_SOLID, SW_DOC_ASSEMBLY, SW_DOC_PART, SW_SAVE_ASM_AS_PART_MODES, SW_SAVE_ASM_AS_PART_PREFERENCE
from ..errors import SolidWorksError


@tool(domain="assemblies.convert")
async def save_assembly_as_part(output: str, mode: str = "all") -> dict:
    """Save the current assembly as one part (File > Save As > Part).

    mode 'all' turns every visible, unsuppressed component into a body of one
    multi-body part -- the four cores of an assembly become one part --
    'exterior_components' keeps only the components visible from outside,
    'exterior_faces' saves the outside faces as surface bodies (a surface part,
    which insert_part cannot take). The assembly stays open. The new .sldprt is
    opened once to report its bodies and total solid volume, then closed unless
    it was already open. A STEP holding an assembly is first opened with
    open_assembly, then saved here; the part can then go into another part with
    insert_part and be combined. The output must not be open, a component of
    the assembly, or the assembly itself.
    """
    return await _call(_session.save_assembly_as_part, output, mode)

# --- session operations -----------------------------------------------------

def _assembly_component_paths(s) -> set:
    """Normalised paths of every component of the current assembly, nested too."""
    model = s._require_model()
    if int(model.GetType()) != SW_DOC_ASSEMBLY:
        return set()
    assembly = binding.wrap(model, s._mod.IAssemblyDoc)
    paths = set()

    def walk(components, depth):
        if depth > 20:
            return
        for component in components or ():
            comp = binding.wrap(component, s._mod.IComponent2)
            path = comp.GetPathName()
            if path:
                paths.add(os.path.normcase(os.path.abspath(path)))
            walk(comp.GetChildren(), depth + 1)

    walk(assembly.GetComponents(False), 0)
    return paths


def save_assembly_as_part(s, output: str, mode: str = "all") -> dict:
    """Save the current assembly as one part (File > Save As > Part).

    mode: 'all' turns every visible, unsuppressed component into a body of
    one multi-body part; 'exterior_components' keeps only components visible
    from outside; 'exterior_faces' saves the outside faces as surface bodies
    (a surface part: insert_part cannot take it). This is how an assembly
    (or a STEP imported with open_assembly) becomes a single .sldprt that
    insert_part can put into another part and combine.
    """
    model = s._require_model()
    if int(model.GetType()) != SW_DOC_ASSEMBLY:
        raise SolidWorksError(
            "save_assembly_as_part works on the current assembly. Open it with open_assembly "
            "first (a STEP holding an assembly is imported that way).")
    key = str(mode).strip().lower().replace("-", "_")
    if key not in SW_SAVE_ASM_AS_PART_MODES:
        raise SolidWorksError(f"mode must be one of {sorted(SW_SAVE_ASM_AS_PART_MODES)} (got '{mode}').")
    abs_path = os.path.abspath(output)
    if os.path.splitext(abs_path)[1].lower() != ".sldprt":
        raise SolidWorksError("output must be a .sldprt path (the part to write).")
    current = model.GetPathName()
    if current and s._same_path(current, abs_path):
        raise SolidWorksError("The output is the assembly itself; choose a different .sldprt path.")
    for doc in s._open_documents():
        path = doc.GetPathName()
        if path and s._same_path(path, abs_path):
            raise SolidWorksError(
                f"'{abs_path}' is already open in SolidWorks. Close it or choose another name: "
                "writing over an open document would leave the old geometry in memory.")
    if os.path.normcase(abs_path) in s._assembly_component_paths():
        raise SolidWorksError(
            f"'{abs_path}' is a component of this assembly; saving the assembly as a part over it "
            "would replace that component. Choose another name.")
    os.makedirs(os.path.dirname(abs_path), exist_ok=True)
    before_mtime = os.path.getmtime(abs_path) if os.path.isfile(abs_path) else None
    sw = s._ensure()
    previous = sw.GetUserPreferenceIntegerValue(SW_SAVE_ASM_AS_PART_PREFERENCE)
    sw.SetUserPreferenceIntegerValue(SW_SAVE_ASM_AS_PART_PREFERENCE, SW_SAVE_ASM_AS_PART_MODES[key])
    try:
        extension = binding.wrap(model.Extension, s._mod.IModelDocExtension)
        raw = extension.SaveAs(abs_path, 0, 1, None, 0, 0)  # current version, silent
    finally:
        try:
            sw.SetUserPreferenceIntegerValue(SW_SAVE_ASM_AS_PART_PREFERENCE, previous)
        except pythoncom.com_error:
            pass
    if isinstance(raw, tuple):
        saved = bool(raw[0])
        errors = int(raw[1] or 0) if len(raw) > 1 else 0
        warnings = int(raw[2] or 0) if len(raw) > 2 else 0
    else:
        saved, errors, warnings = bool(raw), 0, 0
    if not saved or errors:
        detail = f"errors {errors}, warnings {warnings}" if errors else "SaveAs returned False"
        raise SolidWorksError(
            f"SolidWorks could not save the assembly as a part ({detail}). Check that the assembly "
            "has solid components and that the target is not open or locked.")
    if not os.path.isfile(abs_path) or (before_mtime is not None
                                       and os.path.getmtime(abs_path) == before_mtime):
        raise SolidWorksError(
            f"Write failed: '{abs_path}' was not (re)written; is the file open or locked?")
    titles_before = {doc.GetTitle() for doc in s._open_documents()}
    part = next((binding.wrap(doc, s._mod.IModelDoc2) for doc in s._open_documents()
                 if doc.GetPathName() and s._same_path(doc.GetPathName(), abs_path)), None)
    opened_here = False
    try:
        if part is None:
            # open it once to check what came out, then close it again
            loaded = sw.OpenDoc6(abs_path, SW_DOC_PART, 1, "", 0, 0)
            loaded = loaded[0] if isinstance(loaded, tuple) else loaded
            part = binding.wrap(loaded, s._mod.IModelDoc2) if loaded is not None else None
            opened_here = part is not None and part.GetTitle() not in titles_before
        result = {"ok": True, "path": abs_path, "mode": key, "errors": errors, "warnings": warnings}
        if part is None:
            result["verified"] = False
            result["problem"] = ("The part was written but could not be reopened to check its bodies; "
                                 "open it with open_part to see them.")
            return result
        part_doc = binding.wrap(part, s._mod.IPartDoc)
        solids = [binding.wrap(body, s._mod.IBody2)
                  for body in part_doc.GetBodies2(SW_BODY_SOLID, False) or ()]
        sheets = [binding.wrap(body, s._mod.IBody2)
                  for body in part_doc.GetBodies2(SW_BODY_SHEET, False) or ()]
        result["verified"] = True
        result["solid_bodies"] = len(solids)
        result["sheet_bodies"] = len(sheets)
        result["bodies"] = [body.Name for body in [*solids, *sheets]]
        result["volume_mm3"] = round(sum(s._body_volume(body) for body in solids), 4)
        return result
    finally:
        if opened_here and part is not None:
            sw.CloseDoc(part.GetTitle())
