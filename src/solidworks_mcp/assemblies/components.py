"""Assembly components."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session
import math
import os
try:
    import pythoncom
    import win32com.client
    import win32gui
except ImportError:  # off Windows the server still lists its tools
    pythoncom = win32com = win32gui = None
from .. import binding
from ..constants import (SW_ADD_COMPONENT_CURRENT_CONFIG, SW_COMPONENT_LIGHTWEIGHT_STATES, SW_COMPONENT_SUPPRESSED, SW_DELETE_ABSORBED, SW_DOC_ASSEMBLY, SW_DOC_PART, SW_EXT_REF_UPDATE_COMP_NAMES,
                          SW_OPEN_DOC_SILENT, SW_SAVE_AS_OPTIONS_SAVE_REFERENCED, SW_SAVE_AS_OPTIONS_SILENT)
from ..errors import SolidWorksError
from ..units import deg_to_rad, m_to_mm, mm_to_m
from ..runtime import _reads_only


@tool(domain="assemblies.components")
async def delete_component(component: str) -> dict:
    """Remove a component from the current assembly, with the mates that hold it.

    component: its name in list_components ("Bracket-1", or "Bracket" while
    there is one). Returns the mates deleted, the components left and the
    assembly's mass properties.
    """
    return await _call(_session.delete_component, component)


@tool(domain="assemblies.components")
async def insert_component(path: str, x_mm: float = 0.0, y_mm: float = 0.0,
                           z_mm: float = 0.0, fixed: bool | None = None) -> dict:
    """Insert a .sldprt, or a .sldasm as a sub-assembly, with its ORIGIN at (x, y, z) mm.

    The part's own origin lands exactly on that point, and the placement is read
    back and verified. fixed=True pins the component; fixed=False leaves it free
    for mates. The default fixes only the FIRST component, giving the assembly a
    ground to build against. Returns the component's name, placement and box.
    """
    return await _call(_session.insert_component, path, x_mm, y_mm, z_mm, fixed)


@tool(domain="assemblies.components")
async def list_components() -> dict:
    """List the assembly's components (name, path, fixed, position, rotation, bounding box) and mates.

    Positions are in mm and rotations in degrees, both in assembly coordinates;
    the bounding box of each component is in assembly coordinates too. Each
    mate gives its name, SolidWorks type, the dimension of a distance or angle
    mate, and an error when SolidWorks flags it. A component that shows no
    geometry carries a `problem` (see replace_component).
    """
    return await _call(_session.list_components)


@tool(domain="assemblies.components")
async def replace_component(name: str, path: str, reattach_mates: bool = True) -> dict:
    """Put another part or assembly file in the place of a component of the current assembly.

    Keeps its position and, with reattach_mates, its mates where they still
    find their faces; `mate_errors` lists the ones that do not. Also the cure
    for a component that vanished after its part was made anew under the same
    path. Returns the new component (name, path, placement, bounding box).
    """
    return await _call(_session.replace_component, name, path, reattach_mates)


@tool(domain="assemblies.components")
async def rename_component(component: str, new_name: str, save: bool = False) -> dict:
    """Rename a component instance in the assembly tree.

    component: its name in list_components ('____________3-15', or the name
    without the -N suffix while it is unique; 'Assem-1/Part-1' inside a
    sub-assembly). new_name is the base name; SolidWorks adds the instance
    suffix (-1). SolidWorks keeps the name only while "Update component names
    when documents are replaced" is off; the tool turns it off for the rename.
    save=True also saves the assembly while it is off, so the name persists
    (and the assembly's current state is saved). Returns the old and new names.
    """
    return await _call(_session.rename_component, component, new_name, save)


@tool(domain="assemblies.components")
async def rename_component_file(component: str, new_name: str, save: bool = True) -> dict:
    """Rename the FILE behind a component (an imported temp part becomes a named part).

    SolidWorks' RenameDocument on the selected component; new_name is the new
    file base name (an extension is ignored) and the tree name follows. With
    save=True the assembly and its referenced documents are saved, which makes
    the rename permanent on disk; with save=False it only holds in memory.
    Returns the new tree name, the file path and whether the file exists.
    """
    return await _call(_session.rename_component_file, component, new_name, save)


@tool(domain="assemblies.components")
async def rename_component_files(renames: dict, save: bool = True) -> dict:
    """Rename several component files at once (one save at the end).

    renames: {old component name: new file base name}. Each is a RenameDocument
    on the selected component; with save=True the assembly and its referenced
    documents are saved once, making every rename permanent. Returns the renamed
    entries, the failures and whether the files exist after saving. Use it to
    map a batch of imported temp parts to named ones.
    """
    return await _call(_session.rename_component_files, renames, save)


@tool(domain="assemblies.components")
async def set_component_transform(name: str, x_mm: float, y_mm: float, z_mm: float,
                                  rx_deg: float = 0.0, ry_deg: float = 0.0,
                                  rz_deg: float = 0.0) -> dict:
    """Move/rotate a component: its origin to (x, y, z) mm, rotated rx/ry/rz degrees.

    name is the component name ('Bed' or 'Bed-1'); rotations apply X, then Y,
    then Z about the assembly axes, and work on a fixed component too. The
    transform is read back and compared, so a move SolidWorks ignored (e.g. one
    already pinned by mates) fails loudly instead of silently leaving the part
    where it was.
    """
    return await _call(_session.set_component_transform, name, x_mm, y_mm, z_mm,
                       rx_deg, ry_deg, rz_deg)

# --- session operations -----------------------------------------------------

def _rotation_columns(rx_deg: float, ry_deg: float, rz_deg: float) -> list:
    """R = Rz*Ry*Rx as SolidWorks' COLUMN-major 9-float array; pure (no COM).

    Rotations are applied X first, then Y, then Z, about the assembly axes,
    and act on the component's own origin (p_assembly = R * p_part + t).
    """
    a, b, c = deg_to_rad(rx_deg), deg_to_rad(ry_deg), deg_to_rad(rz_deg)
    ca, sa = math.cos(a), math.sin(a)
    cb, sb = math.cos(b), math.sin(b)
    cc, sc = math.cos(c), math.sin(c)
    rows = [
        [cc * cb, cc * sb * sa - sc * ca, cc * sb * ca + sc * sa],
        [sc * cb, sc * sb * sa + cc * ca, sc * sb * ca - cc * sa],
        [-sb, cb * sa, cb * ca],
    ]
    return [rows[row][col] for col in range(3) for row in range(3)]


def _euler_from_columns(columns) -> tuple:
    """Inverse of _rotation_columns -> (rx, ry, rz) in degrees; pure (no COM).

    At ry = +/-90 degrees the X and Z rotations become the same motion
    (gimbal lock); there we report rz = 0 and fold the whole rotation into
    rx, which still reproduces the matrix.
    """
    r = [[columns[col * 3 + row] for col in range(3)] for row in range(3)]
    ry = math.asin(max(-1.0, min(1.0, -r[2][0])))
    if abs(r[2][0]) > 1.0 - 1e-9:  # cos(ry) ~ 0: gimbal lock
        rx, rz = math.atan2(-r[1][2], r[1][1]), 0.0
    else:
        rx, rz = math.atan2(r[2][1], r[2][2]), math.atan2(r[1][0], r[0][0])
    return tuple(round(math.degrees(v), 6) for v in (rx, ry, rz))


def _make_transform(s, x_mm, y_mm, z_mm, rx_deg, ry_deg, rz_deg):
    """Build an IMathTransform from a position (mm) and XYZ rotations (deg)."""
    data = s._rotation_columns(rx_deg, ry_deg, rz_deg) + [
        mm_to_m(x_mm), mm_to_m(y_mm), mm_to_m(z_mm),
        1.0,            # uniform scale
        0.0, 0.0, 0.0,  # unused
    ]
    mathutil = binding.wrap(s._sw.GetMathUtility(), s._mod.IMathUtility)
    coords = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, data)
    xform = binding.wrap(mathutil.CreateTransform(coords), s._mod.IMathTransform)
    if xform is None:
        raise SolidWorksError("CreateTransform returned None; could not build a transform.")
    return xform


def _transform_data(s, comp) -> list:
    """The component's transform as the raw 16-float ArrayData."""
    xform = binding.wrap(comp.Transform2, s._mod.IMathTransform)
    if xform is None:
        raise SolidWorksError(f"Component '{comp.Name2}' has no readable transform.")
    return list(xform.ArrayData)


def _placement(s, comp) -> dict:
    """Where a component sits: position (mm) + XYZ rotation (deg)."""
    data = s._transform_data(comp)
    rx, ry, rz = s._euler_from_columns(data[:9])
    return {
        "position_mm": [round(m_to_mm(v), 4) for v in data[9:12]],
        "rotation_deg": [rx, ry, rz],
    }


def _apply_transform(s, comp, x_mm, y_mm, z_mm, rx_deg, ry_deg, rz_deg) -> dict:
    """Write a component transform, then read it back and verify it stuck.

    A silently ignored transform is exactly the failure this repo refuses to
    pass on, so the written matrix is compared element by element with what
    SolidWorks reports afterwards.
    """
    wanted = s._rotation_columns(rx_deg, ry_deg, rz_deg) + [
        mm_to_m(x_mm), mm_to_m(y_mm), mm_to_m(z_mm)]
    comp.Transform2 = s._make_transform(x_mm, y_mm, z_mm, rx_deg, ry_deg, rz_deg)
    got = s._transform_data(comp)[:12]
    for i, (want, have) in enumerate(zip(wanted, got)):
        tol = s._ROTATION_TOLERANCE if i < 9 else mm_to_m(s._TRANSFORM_TOLERANCE_MM)
        if abs(want - have) > tol:
            raise SolidWorksError(
                f"The transform of '{comp.Name2}' was not applied: requested position "
                f"({x_mm:g}, {y_mm:g}, {z_mm:g}) mm, rotation ({rx_deg:g}, {ry_deg:g}, "
                f"{rz_deg:g}) degrees; read-back position "
                f"{[round(m_to_mm(v), 4) for v in got[9:12]]} mm. Element {i} is off by "
                f"{abs(want - have):.3e}. Does an existing mate already constrain this component?"
            )
    return s._placement(comp)


def _component_dispatches(s, asm) -> list:
    """Top-level components of the assembly, as raw dispatches (never None)."""
    comps = asm.GetComponents(True)
    if not comps:
        return []
    return list(comps) if isinstance(comps, (list, tuple)) else [comps]


def _components(s, asm) -> list:
    """Top-level components as early-bound IComponent2, in tree order."""
    return [binding.wrap(c, s._mod.IComponent2) for c in s._component_dispatches(asm)]


def _component_by_name(s, asm, name: str):
    """Resolve a component by instance name ('Bed-1') or part name ('Bed'),
    or one inside a sub-assembly by its path ('Leg-1/Thigh-1').

    The short form is accepted only while it is unambiguous; with two copies
    inserted it raises and lists the instance names instead of guessing.
    """
    key = (name or "").strip().lower()
    if not key:
        raise SolidWorksError("Give a component name.")
    if "/" in key:  # SolidWorks names a component inside a sub-assembly by its path
        inside = s._nested_components(s._components(asm))
        found = [c for c in inside if c.Name2.lower() == key]
        if len(found) == 1:
            return found[0]
        raise SolidWorksError(f"Component '{name}' not found. Inside the sub-assemblies: "
                              f"{[c.Name2 for c in inside if '/' in c.Name2]}.")
    comps = s._components(asm)
    exact = [c for c in comps if c.Name2.lower() == key]
    if len(exact) == 1:
        return exact[0]
    prefixed = [c for c in comps if c.Name2.lower().startswith(key + "-")]
    if len(prefixed) == 1:
        return prefixed[0]
    if len(prefixed) > 1:
        raise SolidWorksError(
            f"Component name '{name}' is not unique; candidates: "
            f"{sorted(c.Name2 for c in prefixed)}."
        )
    raise SolidWorksError(
        f"Component '{name}' not found. Present: {[c.Name2 for c in comps]}."
    )


def _nested_components(s, comps) -> list:
    """The components and everything inside them, at any depth."""
    out = []
    for comp in comps:
        out.append(comp)
        out += s._nested_components([binding.wrap(c, s._mod.IComponent2) for c in comp.GetChildren() or ()])
    return out


def _part_components(s, comp) -> list:
    """comp itself when it is a part, else the parts inside it at any depth.
    A part's transform is relative to the top assembly (verified), so each
    maps straight to assembly coordinates."""
    children = comp.GetChildren() or ()
    if not children:
        return [comp]
    return [part for child in children
            for part in s._part_components(binding.wrap(child, s._mod.IComponent2))]


def _solid_parts(s, comp) -> list:
    """The parts holding comp's material. A suppressed part holds none; a
    lightweight one cannot be measured, as its geometry is not loaded."""
    parts = []
    for part in s._part_components(comp):
        state = part.GetSuppression2()
        if state in SW_COMPONENT_LIGHTWEIGHT_STATES:
            raise SolidWorksError(f"Component '{part.Name2}' is lightweight: SolidWorks has not loaded its "
                                  "geometry, so it cannot be measured. Set it to resolved.")
        if state != SW_COMPONENT_SUPPRESSED:
            parts.append(part)
    return parts


def _frame(s, comp):
    """(rotation rows, shift in m, scale) of the component's transform, whose
    ArrayData holds the rotation column-major."""
    data = s._transform_data(comp)
    return [[data[col * 3 + row] for col in range(3)] for row in range(3)], data[9:12], data[12]


def _component_entry(s, comp) -> dict:
    entry = {
        "name": comp.Name2,
        "path": comp.GetPathName(),
        "fixed": bool(comp.IsFixed()),
        **s._placement(comp),
        "bounding_box_mm": s._component_box(comp),
    }
    if entry["bounding_box_mm"] is None:
        # a part made anew and saved under the same path showed nothing in
        # its assembly: SolidWorks no longer took the file for that component
        entry["problem"] = ("shows no geometry: its file may be missing or made anew under the same name; "
                            "replace_component puts the file back in its place")
    return entry


def replace_component(s, name: str, path: str, reattach_mates: bool = True) -> dict:
    """Put the model at `path` in the place of component `name`, keeping its
    position and, with reattach_mates, its mates where they still find
    their faces. Returns the new component's entry."""
    if not os.path.isfile(path):
        raise SolidWorksError(f"No such file: {path}")
    asm = s._require_assembly()
    comp = s._component_by_name(asm, name)
    before = {c.Name2 for c in s._components(asm)}
    model = s._model
    model.ClearSelection2(True)
    selmgr = binding.wrap(model.SelectionManager, s._mod.ISelectionMgr)
    if not comp.Select4(False, selmgr.CreateSelectData(), False):
        raise SolidWorksError(f"Could not select component '{comp.Name2}'.")
    done = asm.ReplaceComponents2(os.path.abspath(path), "", False, 0, bool(reattach_mates))
    model.ClearSelection2(True)
    model.ForceRebuild3(False)
    target = os.path.normcase(os.path.abspath(path))
    new = [c for c in s._components(asm)
           if os.path.normcase(c.GetPathName()) == target and (c.Name2 not in before or c.Name2 == comp.Name2)]
    if not done or not new:
        raise SolidWorksError(f"SolidWorks did not replace '{name}' with {path}.")
    return {"ok": True, "replaced": name, "component": s._component_entry(new[0]),
            "mate_errors": [entry for mate in s._mates() if "error" in (entry := s._mate_entry(mate))]}


def _fix_component(s, asm, comp) -> None:
    """Pin a component in place (FixComponent acts on the selection), and verify."""
    model = s._require_model()
    model.ClearSelection2(True)
    selmgr = binding.wrap(model.SelectionManager, s._mod.ISelectionMgr)
    if not comp.Select4(False, selmgr.CreateSelectData(), False):
        raise SolidWorksError(f"Could not select component '{comp.Name2}'.")
    asm.FixComponent()
    model.ClearSelection2(True)
    if not comp.IsFixed():
        raise SolidWorksError(f"Component '{comp.Name2}' could not be fixed.")


def insert_component(s, path: str, x_mm: float = 0.0, y_mm: float = 0.0,
                     z_mm: float = 0.0, fixed: bool | None = None) -> dict:
    """Insert a part (.sldprt) or a sub-assembly (.sldasm) into the current
    assembly with its ORIGIN at (x, y, z) mm.

    The part's own origin lands on the given point (AddComponent5's own X/Y/Z
    would centre the bounding box there instead, so the position is applied
    as a transform and verified by reading it back).

    fixed: True pins the component in place, False leaves it free to be moved
    by mates. The default (None) fixes only the FIRST component, which is the
    ground the rest of the assembly is positioned against.
    """
    abs_path = os.path.abspath(path)
    doc_type = {".sldprt": SW_DOC_PART, ".sldasm": SW_DOC_ASSEMBLY}.get(os.path.splitext(abs_path)[1].lower())
    if doc_type is None:
        raise SolidWorksError(f"insert_component takes a .sldprt or a .sldasm (got '{path}').")
    asm = s._require_assembly()
    if not os.path.isfile(abs_path):
        raise SolidWorksError(f"Part not found: {abs_path}")
    if fixed is None:
        fixed = not s._component_dispatches(asm)

    # AddComponent5 gives None for a part that is not loaded, so open it
    # silently first and switch back to the assembly before inserting.
    title = s._model.GetTitle()
    s._sw.OpenDoc6(abs_path, doc_type, SW_OPEN_DOC_SILENT, "", 0, 0)
    s._sw.ActivateDoc3(title, True, 0, 0)

    comp = binding.wrap(
        asm.AddComponent5(abs_path, SW_ADD_COMPONENT_CURRENT_CONFIG, "", False, "",
                          0.0, 0.0, 0.0),
        s._mod.IComponent2,
    )
    if comp is None:
        raise SolidWorksError(
            f"AddComponent5 returned None for '{abs_path}'. Is it a valid "
            "SolidWorks part, and could SolidWorks load it?"
        )
    s._apply_transform(comp, x_mm, y_mm, z_mm, 0.0, 0.0, 0.0)
    if fixed:
        s._fix_component(asm, comp)
    return {"ok": True, "component": s._component_entry(comp)}


@_reads_only
def list_components(s) -> dict:
    """List the components (name, path, fixed, placement, bounding box) and
    the mates: name, SolidWorks type, the dimension of a distance or angle
    mate, and the error of a mate SolidWorks flags."""
    asm = s._require_assembly()
    comps = [s._component_entry(c) for c in s._components(asm)]
    return {"ok": True, "count": len(comps), "components": comps,
            "mates": [s._mate_entry(mate) for mate in s._mates()]}


_RENAME_ERRORS = {
    1: "unspecified internal error", 2: "invalid selection", 3: "not valid for drawings",
    4: "no model loaded", 5: "component not resolved", 6: "lightweight component",
    7: "routing component", 8: "a file with that name already exists",
    9: "invalid characters in the name", 10: "invalid virtual component",
    11: "name too long", 12: "document name in use", 13: "pending name already in use",
    14: "read-only document", 15: "document not saved", 16: "virtual component",
    17: "not allowed with PDM", 18: "Toolbox component", 19: "patterned component",
}


def _select_component(s, model, comp) -> None:
    model.ClearSelection2(True)
    selmgr = binding.wrap(model.SelectionManager, s._mod.ISelectionMgr)
    if not comp.Select4(False, selmgr.CreateSelectData(), False):
        raise SolidWorksError(f"Could not select component '{comp.Name2}'.")


def _clean_short_name(value, what: str) -> str:
    name = str(value or "").strip()
    if not name:
        raise SolidWorksError(f"Give the new {what} name.")
    if "/" in name or "\\" in name:
        raise SolidWorksError(f"The new {what} name must be a plain name, not a path (got '{name}').")
    stem, extension = os.path.splitext(name)
    if extension.lower() in (".sldprt", ".sldasm"):
        name = stem
    return name


def rename_component(s, component: str, new_name: str, save: bool = False) -> dict:
    """Rename a component instance in the assembly tree (IComponent2.Name2).

    component: its name in list_components ('Bracket-1', 'Bracket' while there
    is one, or 'Assem-1/Part-1' inside a sub-assembly). new_name is the base
    name; SolidWorks adds the instance suffix (-1). SolidWorks keeps the name
    only while System Options > External References > "Update component names
    when documents are replaced" is off; SolidWorks re-reads the file name when
    that option is on, so an instance name does not survive a reload with it on.
    The tool turns it off for the rename. save=True also saves the assembly now.
    For names that follow the files (imported parts mapped to Chinese names),
    use rename_component_file(s) instead.
    """
    model = s._require_model()
    asm = s._require_assembly()
    comp = s._component_by_name(asm, component)
    name = _clean_short_name(new_name, "component")
    sw = s._ensure()
    previous = sw.GetUserPreferenceToggle(SW_EXT_REF_UPDATE_COMP_NAMES)
    sw.SetUserPreferenceToggle(SW_EXT_REF_UPDATE_COMP_NAMES, False)
    saved = False
    try:
        _select_component(s, model, comp)
        before = comp.Name2
        comp.Name2 = name
        after = comp.Name2
        if save:
            raw = model.Save3(SW_SAVE_AS_OPTIONS_SILENT, 0, 0)
            if isinstance(raw, tuple):
                saved = bool(raw[0])
                errors = int(raw[1] or 0) if len(raw) > 1 else 0
            else:
                saved, errors = bool(raw), 0
            if not saved or errors:
                raise SolidWorksError(
                    f"SolidWorks could not save the assembly after renaming (errors {errors}); "
                    "the new name is in memory only.")
    finally:
        try:
            sw.SetUserPreferenceToggle(SW_EXT_REF_UPDATE_COMP_NAMES, previous)
        except pythoncom.com_error:
            pass
        model.ClearSelection2(True)
    if not after.lower().startswith(name.lower() + "-"):
        raise SolidWorksError(f"SolidWorks did not rename '{before}' to '{name}' (now '{after}').")
    model.ForceRebuild3(False)
    return {"ok": True, "old": before, "new": after, "saved": saved,
            "components": [c.Name2 for c in s._components(asm)]}


def _rename_component_file(s, model, comp, new_name: str) -> dict:
    """Rename one component's file provisionally (RenameDocument); returns its result."""
    base = _clean_short_name(new_name, "file")
    _select_component(s, model, comp)
    status = binding.wrap(model.Extension, s._mod.IModelDocExtension).RenameDocument(base)
    if status:
        raise SolidWorksError(
            f"SolidWorks could not rename the file of '{comp.Name2}' to '{base}': "
            f"{_RENAME_ERRORS.get(int(status), f'status {status}')}.")
    return {"component": comp.Name2, "path": comp.GetPathName(), "new_base": base}


def _save_with_references(s, model) -> dict:
    """Save the assembly and its referenced documents (makes renames permanent)."""
    raw = model.Save3(SW_SAVE_AS_OPTIONS_SILENT | SW_SAVE_AS_OPTIONS_SAVE_REFERENCED, 0, 0)
    if isinstance(raw, tuple):
        saved = bool(raw[0])
        errors = int(raw[1] or 0) if len(raw) > 1 else 0
        warnings = int(raw[2] or 0) if len(raw) > 2 else 0
    else:
        saved, errors, warnings = bool(raw), 0, 0
    if not saved or errors:
        raise SolidWorksError(
            f"The rename is provisional but saving the assembly failed (errors {errors}, "
            f"warnings {warnings}); save it in SolidWorks to make the new file names permanent.")
    return {"saved": True, "errors": errors, "warnings": warnings}


def rename_component_file(s, component: str, new_name: str, save: bool = True) -> dict:
    """Rename the FILE behind a component (the imported temp part becomes a named part).

    SolidWorks' RenameDocument on the selected component; new_name is the new
    file base name (an extension is ignored), the tree name follows. With
    save=True the assembly and its referenced documents are saved, which is what
    makes the rename permanent on disk: otherwise it only holds in memory.
    component: its name in list_components. Returns the new tree name, file path
    and whether it was saved.
    """
    model = s._require_model()
    asm = s._require_assembly()
    comp = s._component_by_name(asm, component)
    before = comp.Name2
    sw = s._ensure()
    previous = sw.GetUserPreferenceToggle(SW_EXT_REF_UPDATE_COMP_NAMES)
    # keep the tree name following the file name during the rename and the save
    sw.SetUserPreferenceToggle(SW_EXT_REF_UPDATE_COMP_NAMES, True)
    try:
        renamed = _rename_component_file(s, model, comp, new_name)
        result = {"ok": True, "old": before, "new": comp.Name2, "path": comp.GetPathName(),
                  "new_base": renamed["new_base"]}
        if save:
            result.update(_save_with_references(s, model))
            result["exists"] = os.path.isfile(comp.GetPathName())
    finally:
        try:
            sw.SetUserPreferenceToggle(SW_EXT_REF_UPDATE_COMP_NAMES, previous)
        except pythoncom.com_error:
            pass
        model.ClearSelection2(True)
    return result


def rename_component_files(s, renames, save: bool = True) -> dict:
    """Rename several component files in one go (one save at the end).

    renames: {old component name: new file base name} or [[old, new], ...].
    Each is RenameDocument on the selected component; with save=True the
    assembly and its referenced documents are saved once, making every rename
    permanent. Returns one entry per component, and any that failed.
    """
    model = s._require_model()
    asm = s._require_assembly()
    pairs = list(renames.items()) if isinstance(renames, dict) else [tuple(pair) for pair in renames or ()]
    if not pairs:
        raise SolidWorksError("Give renames as {old: new} or [[old, new], ...].")
    sw = s._ensure()
    previous = sw.GetUserPreferenceToggle(SW_EXT_REF_UPDATE_COMP_NAMES)
    sw.SetUserPreferenceToggle(SW_EXT_REF_UPDATE_COMP_NAMES, True)
    done, failed = [], []
    try:
        for old, new in pairs:
            try:
                comp = s._component_by_name(asm, old)
                before = comp.Name2
                renamed = _rename_component_file(s, model, comp, new)
                done.append({"old": before, "new": comp.Name2, "path": comp.GetPathName(),
                             "new_base": renamed["new_base"]})
            except SolidWorksError as exc:
                failed.append({"old": old, "error": str(exc)})
        model.ClearSelection2(True)
        result = {"ok": not failed, "renamed": done, "failed": failed, "saved": False}
        if save and done:
            result.update(_save_with_references(s, model))
            result["saved"] = True
            for entry in done:
                entry["exists"] = os.path.isfile(entry["path"])
    finally:
        try:
            sw.SetUserPreferenceToggle(SW_EXT_REF_UPDATE_COMP_NAMES, previous)
        except pythoncom.com_error:
            pass
    return result


def delete_component(s, component: str) -> dict:
    """Remove a component from the current assembly, with the mates that
    hold it. Returns the mates that went with it, the components left and the
    assembly's mass properties."""
    model = s._require_model()
    asm = s._require_assembly()
    comp = s._component_by_name(asm, component)
    name = comp.Name2
    mates_before = [m.Name for m in s._mates()]
    model.ClearSelection2(True)
    selmgr = binding.wrap(model.SelectionManager, s._mod.ISelectionMgr)
    if not comp.Select4(False, selmgr.CreateSelectData(), False):
        raise SolidWorksError(f"Could not select component '{name}'.")
    if not binding.wrap(model.Extension, s._mod.IModelDocExtension).DeleteSelection2(SW_DELETE_ABSORBED):
        raise SolidWorksError(f"SolidWorks refused to delete component '{name}'.")
    model.ClearSelection2(True)
    mates_after = {m.Name for m in s._mates()}
    return {"ok": True, "deleted": name, "mates_deleted": [m for m in mates_before if m not in mates_after],
            "components": [c.Name2 for c in s._components(asm)],
            "mass_properties": s.get_mass_properties()["mass_properties"]}


def set_component_transform(s, name: str, x_mm: float, y_mm: float, z_mm: float,
                            rx_deg: float = 0.0, ry_deg: float = 0.0,
                            rz_deg: float = 0.0) -> dict:
    """Move/rotate a component: origin to (x, y, z) mm, rotated rx/ry/rz degrees.

    Rotations are applied X, then Y, then Z about the assembly axes, and work
    on a fixed component too (it simply becomes fixed at the new spot). The
    transform is read back and compared, so a write SolidWorks ignored fails
    loudly. Note that mates re-solve on the next rebuild and will override a
    manual move.
    """
    asm = s._require_assembly()
    comp = s._component_by_name(asm, name)
    placement = s._apply_transform(comp, x_mm, y_mm, z_mm, rx_deg, ry_deg, rz_deg)
    return {"ok": True, "component": comp.Name2, **placement,
            "bounding_box_mm": s._component_box(comp)}
