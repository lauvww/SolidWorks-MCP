"""Open and activate documents."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session
import os
import re
from .. import binding
from ..constants import IMPORT_FORMATS, SW_BODY_SOLID, SW_DOC_ASSEMBLY, SW_DOC_PART, SW_OPEN_DOC_SILENT, SW_TOGGLE_3D_INTERCONNECT
from ..errors import SolidWorksError


@tool(domain="documents.open")
async def list_documents() -> dict:
    """List the documents open in SolidWorks: title, path (empty until saved), type, unsaved changes.

    `current` marks the one the tools work on, `active` SolidWorks' own. Parts
    an open assembly loaded come along, with visible false.
    """
    return await _call(_session.list_documents)


@tool(domain="documents.open")
async def activate_document(title: str) -> dict:
    """Make an open document current again by its title, also a new one that was never saved.

    For after open_part / close_part on another document; list_documents gives
    the titles.
    """
    return await _call(_session.activate_document, title)


@tool(domain="documents.open")
async def open_part(path: str, allow_large: bool = False) -> dict:
    """Open a .sldprt, or import a STEP/IGES/Parasolid file as a new part; it becomes the current part.

    list_features shows its history, list_dimensions its dimensions. An
    imported body has no history, but the tools work on it (holes and pockets
    on its faces, bosses, fillets); an import returns its solid body count and
    mass properties. With 3D Interconnect on, an import is linked to its source:
    break_import_links makes it a plain body, then recognize_features builds a
    native tree. A file holding an assembly is refused, and an import over
    30 MB unless allow_large=True (it can outlast the 2-minute call limit).
    """
    return await _call(_session.open_part, path, allow_large)


@tool(domain="documents.open")
async def open_assembly(path: str, allow_large: bool = False) -> dict:
    """Open a .sldasm, or import a STEP/IGES/Parasolid assembly; it becomes the current document.

    An imported assembly's parts arrive as components at their places, ready
    for list_components and add_mate; the result gives the component count.
    A file holding a single part is refused (use open_part), and an import over
    30 MB unless allow_large=True (it can outlast the 2-minute call limit).
    """
    return await _call(_session.open_assembly, path, allow_large)

# --- session operations -----------------------------------------------------

def _open_documents(s) -> list:
    return [binding.wrap(d, s._mod.IModelDoc2) for d in (s._ensure().GetDocuments() or ())]


def _document_entry(s, document) -> dict:
    return {"title": document.GetTitle(), "path": document.GetPathName(),
            "type": s._DOC_TYPES.get(int(document.GetType()), "other"),
            "modified": bool(document.GetSaveFlag()), "visible": bool(document.Visible)}


def list_documents(s) -> dict:
    """The documents open in SolidWorks: title, path (empty until saved),
    type, unsaved changes, and which one is current here and active there.
    Parts an open assembly loaded come along, not visible."""
    current = s._model.GetTitle() if s._model is not None else None
    active = binding.wrap(s._ensure().ActiveDoc, s._mod.IModelDoc2)
    active = active.GetTitle() if active is not None else None
    out = [{**s._document_entry(d), "current": d.GetTitle() == current, "active": d.GetTitle() == active}
           for d in s._open_documents()]
    return {"ok": True, "count": len(out), "documents": out}


def activate_document(s, title: str) -> dict:
    """Make an open document current again by its title (list_documents),
    also a new one that was never saved."""
    documents = s._open_documents()
    key = re.sub(r"\.(sldprt|sldasm|slddrw)$", "", str(title).strip(), flags=re.IGNORECASE).lower()
    matches = [d for d in documents if d.GetTitle() == title] or \
        [d for d in documents if re.sub(r"\.(sldprt|sldasm|slddrw)$", "", d.GetTitle(), flags=re.IGNORECASE).lower() == key]
    if len(matches) != 1:
        listed = ", ".join(d.GetTitle() for d in documents) or "none"
        raise SolidWorksError(f"No open document '{title}' (open: {listed}).")
    s._model = matches[0]
    s._require_model()  # SolidWorks' active document too
    s._previous_active = None  # asked for: it stays in front after the call
    return {"ok": True, "current": s._model.GetTitle(), **s._document_entry(s._model)}


def _close_active_document(s) -> dict:
    active = binding.wrap(s._ensure().ActiveDoc, s._mod.IModelDoc2)
    if active is None:
        raise SolidWorksError("No document is open.")
    title = active.GetTitle()
    if active.GetSaveFlag():
        raise SolidWorksError(
            f"There is no current document, and SolidWorks' active document '{title}' has unsaved "
            "changes, so it stays open. Save it in SolidWorks, or open it with open_part or "
            "open_assembly to work on it."
        )
    s._sw.CloseDoc(title)
    return {"ok": True, "closed": title}


def open_part(s, path: str, allow_large: bool = False) -> dict:
    """Open an existing .sldprt, or import a STEP, IGES or Parasolid file as a
    new part; it becomes the current part.

    An imported body has no history, but the tools work on it: holes and
    pockets on its faces, bosses, fillets. An import also returns its solid
    body count and mass properties, to see what came in and where it lies.
    A file over _IMPORT_LIMIT_MB is refused unless allow_large.
    """
    abs_path, imported = s._native_or_neutral(path, "sldprt", "a part", allow_large)
    sw = s._ensure()
    if imported:
        model = s._import_document(sw, abs_path, SW_DOC_PART)
        bodies = binding.wrap(model, s._mod.IPartDoc).GetBodies2(SW_BODY_SOLID, True) or ()
        if not bodies:
            sw.CloseDoc(model.GetTitle())
            raise SolidWorksError(f"{os.path.basename(abs_path)} brought in no solid body (only surfaces?), "
                                  "so there is nothing to build on.")
        s._model = model
        return {"ok": True, "title": model.GetTitle(), "path": abs_path, "imported": True,
                "solid_bodies": len(bodies), "mass_properties": s.get_mass_properties()["mass_properties"]}
    result = sw.OpenDoc6(abs_path, SW_DOC_PART, 0, "", 0, 0)
    doc = result[0] if isinstance(result, tuple) else result
    model = binding.wrap(doc, s._mod.IModelDoc2)
    if model is None:
        raise SolidWorksError(f"Could not open the part: {abs_path}")
    s._model = model
    return {"ok": True, "title": model.GetTitle(), "path": abs_path}


def _native_or_neutral(s, path: str, native: str, kind: str, allow_large: bool = False) -> tuple:
    """(absolute path, whether it needs an import); other formats, and an
    import over _IMPORT_LIMIT_MB, are refused before SolidWorks is touched."""
    abs_path = os.path.abspath(path)
    extension = os.path.splitext(abs_path)[1].lower().lstrip(".")
    if extension != native and extension not in IMPORT_FORMATS:
        raise SolidWorksError(
            f"Cannot open a .{extension} file as {kind}: use .{native}, or import "
            f"{', '.join('.' + f for f in sorted(IMPORT_FORMATS))}."
        )
    if not os.path.isfile(abs_path):
        raise SolidWorksError(f"File not found: {abs_path}")
    size_mb = os.path.getsize(abs_path) / 2 ** 20
    if extension != native and size_mb > s._IMPORT_LIMIT_MB and not allow_large:
        raise SolidWorksError(
            f"{os.path.basename(abs_path)} is {size_mb:.0f} MB: an import that large can run past the 2 minutes "
            "a call may take, and SolidWorks keeps working on it (a 77 MB STEP did, with popups). Import it "
            "in SolidWorks by hand and save it as .sldprt/.sldasm, use a simplified model, or pass "
            "allow_large=True to try anyway.")
    return abs_path, extension != native


def _import_document(s, sw, abs_path: str, doc_type: int):
    """Import a STEP/IGES/Parasolid file; a document of the other type is
    closed again (components and all) with the tool that does take it.

    An assembly is imported with 3D Interconnect switched off for the call:
    with it on, the parts arrive wrapped in one sub-assembly, out of reach
    of list_components and add_mate. The user's setting is restored after.
    """
    interconnect = sw.GetUserPreferenceToggle(SW_TOGGLE_3D_INTERCONNECT)
    if doc_type == SW_DOC_ASSEMBLY:
        sw.SetUserPreferenceToggle(SW_TOGGLE_3D_INTERCONNECT, False)
    before = {d.GetTitle() for d in s._open_documents()}
    try:
        doc, errors = s._load_file(sw, abs_path)
    finally:
        sw.SetUserPreferenceToggle(SW_TOGGLE_3D_INTERCONNECT, interconnect)
    model = binding.wrap(doc, s._mod.IModelDoc2)
    name = os.path.basename(abs_path)
    if model is None:
        # error 1 came with the parts it had made left open, hidden and unsaved
        raise SolidWorksError(f"SolidWorks could not import {abs_path} (error {errors}"
                              f"{', no reason given' if errors == 1 else ''}).{s._close_new_documents(before)}")
    if int(model.GetType()) != doc_type:
        raise SolidWorksError((f"{name} holds an assembly, not a part: open it with open_assembly."
                               if doc_type == SW_DOC_PART else
                               f"{name} holds a single part, not an assembly: open it with open_part.")
                              + s._close_new_documents(before))
    return model


def _close_new_documents(s, before: set) -> str:
    """Close every document not open before, assemblies first (a part an
    open assembly holds stays); '' when all went, else what stayed."""
    for _ in range(3):
        # titles first: closing an assembly closes its parts, whose objects then answer nothing
        new = sorted((int(d.GetType()) != SW_DOC_ASSEMBLY, d.GetTitle()) for d in s._open_documents()
                     if d.GetTitle() not in before)
        if not new:
            return ""
        for _, title in new:
            s._sw.CloseDoc(title)
    stayed = sorted(d.GetTitle() for d in s._open_documents() if d.GetTitle() not in before)
    return f" It left open: {', '.join(stayed)}; close each with activate_document and close_part." if stayed else ""


def _load_file(sw, abs_path: str) -> tuple:
    """LoadFile4 with the format's own import settings: (document or None, errors)."""
    return sw.LoadFile4(abs_path, "r", sw.GetImportFileData(abs_path), 0)


def open_assembly(s, path: str, allow_large: bool = False) -> dict:
    """Open an existing .sldasm, or import a STEP, IGES or Parasolid assembly;
    it becomes the current document. An import reports its component count;
    one over _IMPORT_LIMIT_MB is refused unless allow_large."""
    abs_path, imported = s._native_or_neutral(path, "sldasm", "an assembly", allow_large)
    sw = s._ensure()
    if imported:
        s._model = s._import_document(sw, abs_path, SW_DOC_ASSEMBLY)
        return {"ok": True, "title": s._model.GetTitle(), "path": abs_path, "imported": True,
                "components": len(s._components(s._require_assembly()))}
    result = sw.OpenDoc6(abs_path, SW_DOC_ASSEMBLY, SW_OPEN_DOC_SILENT, "", 0, 0)
    doc = result[0] if isinstance(result, tuple) else result
    model = binding.wrap(doc, s._mod.IModelDoc2)
    if model is None:
        raise SolidWorksError(f"Could not open the assembly: {abs_path}")
    s._model = model
    return {"ok": True, "title": model.GetTitle(), "path": abs_path}
