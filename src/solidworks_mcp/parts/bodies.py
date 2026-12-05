"""Solid-body tools."""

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
from ..constants import SW_INSERT_PART_BREAK_LINK, SW_INSERT_PART_PLANES, SW_INSERT_PART_SOLIDS
from ..errors import SolidWorksError
from ..runtime import _reads_only


@tool(domain="parts.bodies")
async def list_bodies() -> dict:
    """List the part's solid bodies: name, volume and bounding box.

    A part holds several after merge=False or split_body; combine_bodies joins
    them again.
    """
    return await _call(_session.list_bodies)


@tool(domain="parts.bodies")
async def combine_bodies(operation: str, main: str, tools: list | None = None, name: str = "Combine") -> dict:
    """Combine solid bodies of the part into `main` (a list_bodies name).

    operation 'add' joins the tools to main, 'subtract' cuts them out of it,
    'common' keeps only what main shares with them. tools: body names, every
    other body by default. Returns mass properties and the bodies left, the
    main body's volume before and after (removed_mm3 for subtract, added_mm3
    for add: what the operation took out or put in) and, per tool body, its
    volume and the volume it shared with main (overlap_mm3, with the box of
    that shared region). For subtract that overlap is what the body cut; for
    add it is the material that would have been counted twice; for common it is
    what survives. overlap_mm3 is null when it could not be measured. Tool
    bodies that overlap each other each report their own overlap, so their sum
    can exceed the total removed.
    """
    return await _call(_session.combine_bodies, operation, main, tools, name)


@tool(domain="parts.bodies")
async def insert_part(path: str, configuration: str = "", break_link: bool = False,
                      planes: bool = False) -> dict:
    """Insert another part's solid bodies into the current part (Insert > Part).

    The part comes in at its own origin as a derived feature, so parts modelled
    in one coordinate system line up without placement. Its bodies join this
    part's list: use combine_bodies to add, subtract or intersect them (a blank,
    a flow domain or an exhaust volume cut out of a core). Linked by default: a
    change in the source part rebuilds here; break_link=True copies the bodies
    with no link. planes also brings the source's reference planes. Only
    .sldprt files; import a STEP with open_part and save it first. The source is
    read from disk. inserted lists each body that came in, with volume and box.
    """
    return await _call(_session.insert_part, path, configuration, break_link, planes)


@tool(domain="parts.bodies")
async def delete_bodies(bodies: list, name: str = "DeleteBody") -> dict:
    """Delete solid bodies by name (list_bodies names), as one Delete Body feature.

    For bodies that came in with insert_part but cannot be combined away (no
    overlap with the part, or the wrong leftover). At least one body must
    remain. Returns the bodies left.
    """
    return await _call(_session.delete_bodies, bodies, name)


@tool(domain="parts.bodies")
async def keep_bodies(bodies: list, name: str = "KeepBody") -> dict:
    """Keep only the named solid bodies and delete every other one.

    The inverse of delete_bodies: after inserting several parts, name what the
    result needs (the core, the blank) and the rest goes. Keeping every body is
    a no-op. Returns the bodies left.
    """
    return await _call(_session.keep_bodies, bodies, name)


@tool(domain="parts.bodies")
async def split_body(plane: str, name: str = "Split") -> dict:
    """Split the part's body in two along a plane (front/top/right or a plane by name).

    The two bodies come back by name: combine them differently, or check each
    with list_bodies. Use add_plane first for a cut anywhere else.
    """
    return await _call(_session.split_body, plane, name)

# --- session operations -----------------------------------------------------

@_reads_only
def list_bodies(s) -> dict:
    """The part's solid bodies: name, volume and bounding box. A part holds
    several after merge=False or split_body; combine_bodies joins them."""
    s._require_part()
    out = []
    for body in s._part_bodies():
        out.append({"name": body.Name, "volume_mm3": round(body.GetMassProperties(1.0)[3] * 1e9, 4),
                    "bounding_box_mm": s._body_box(body)})
    return {"ok": True, "count": len(out), "bodies": out}


def _same_path(first: str, second: str) -> bool:
    """Whether two paths name the same file (samefile, else normalised)."""
    try:
        return os.path.samefile(first, second)
    except OSError:
        return os.path.normcase(os.path.abspath(first)) == os.path.normcase(os.path.abspath(second))


def insert_part(s, path: str, configuration: str = "", break_link: bool = False,
                planes: bool = False) -> dict:
    """Insert another part's solid bodies into this part, as Insert > Part does.

    The part comes in at its own origin as a derived feature. By default it
    stays linked to the source file (a change there rebuilds here);
    break_link=True copies the bodies instead, with no link. The bodies join
    this part's body list, so combine_bodies can add, subtract or intersect
    them. The source is read from disk: save it first if it is open with
    unsaved changes. Only .sldprt files: an assembly goes into an assembly.
    """
    s._require_part()
    abs_path = os.path.abspath(path)
    extension = os.path.splitext(abs_path)[1].lower()
    if extension != ".sldprt":
        raise SolidWorksError(f"insert_part takes a .sldprt part (got '{extension or 'no extension'}'); "
                              "a STEP/IGES file must be imported first (open_part), then saved.")
    if not os.path.isfile(abs_path):
        raise SolidWorksError(f"File not found: {abs_path}")
    current = s._model.GetPathName()
    if current and s._same_path(current, abs_path):
        raise SolidWorksError("That is the current part: insert a different part.")
    configuration = str(configuration or "").strip()
    options = SW_INSERT_PART_SOLIDS | (SW_INSERT_PART_PLANES if planes else 0)
    if break_link:
        options |= SW_INSERT_PART_BREAK_LINK
    before = s._part_bodies()
    part = binding.wrap(s._model, s._mod.IPartDoc)
    feature = part.InsertPart3(abs_path, options, configuration)
    if feature is None:
        raise SolidWorksError(
            f"SolidWorks could not insert {os.path.basename(abs_path)}. Check that the part has solid "
            "bodies, that the configuration name exists, and that it is not the current part.")
    feature = binding.wrap(feature, s._mod.IFeature)
    s._model.ForceRebuild3(False)
    bodies = s._part_bodies()
    # the bodies the feature brought in, from its own faces: names are not
    # identity (a source body may share a name with an existing one)
    solid_names = {body.Name for body in bodies}
    try:
        inserted = []
        for face in feature.GetFaces() or ():
            body = binding.wrap(face, s._mod.IFace2).GetBody()
            body = binding.wrap(body, s._mod.IBody2) if body is not None else None
            if (body is not None and body.Name in solid_names
                    and all(body.Name != seen.Name for seen in inserted)):
                inserted.append(body)
    except pythoncom.com_error:
        inserted = []
    if not inserted:
        before_names = {body.Name for body in before}
        inserted = [body for body in bodies if body.Name not in before_names]
    if not inserted:
        raise SolidWorksError(
            f"{os.path.basename(abs_path)} brought in no solid body (only surfaces, or the configuration "
            "has none). Nothing was inserted.")
    return {"ok": True, "feature": feature.Name, "path": abs_path,
            "configuration": configuration or "(default)", "linked": not break_link,
            "inserted_bodies": [body.Name for body in inserted],
            "inserted": [{"name": body.Name, "volume_mm3": round(s._body_volume(body), 4),
                          "bounding_box_mm": s._body_box(body)} for body in inserted],
            "bodies": [{"name": body.Name, "volume_mm3": round(s._body_volume(body), 4)}
                       for body in bodies]}


def combine_bodies(s, operation: str, main: str, tools: list | None = None, name: str = "Combine") -> dict:
    """Combine solid bodies of the part into `main` (a list_bodies name):
    'add' joins the tools to it, 'subtract' cuts them out of it, 'common'
    keeps only what it shares with them. tools: body names, every other body
    by default."""
    key = str(operation).lower()
    if key not in s._BODY_OPERATIONS:
        raise SolidWorksError(f"operation must be one of {sorted(s._BODY_OPERATIONS)} (got '{operation}').")
    model = s._require_model()
    s._require_part()
    bodies = {body.Name: body for body in s._part_bodies()}
    if main not in bodies:
        raise SolidWorksError(f"No body '{main}' (there are: {', '.join(bodies) or 'none'}).")
    names = list(tools) if tools else [n for n in bodies if n != main]
    unknown = [n for n in names if n not in bodies or n == main]
    if unknown or not names:
        raise SolidWorksError(f"Give other bodies of the part to combine with '{main}' "
                              f"(there are: {', '.join(bodies)}; got {names}).")
    volumes_before = {body_name: s._body_volume(body) for body_name, body in bodies.items()}
    # copy now: the combine consumes the tool bodies; Operations2 needs copies
    copies = {}
    for body_name in names:
        try:
            copies[body_name] = (bodies[main].Copy(), bodies[body_name].Copy())
        except Exception:  # noqa: BLE001
            copies[body_name] = None
    model.ClearSelection2(True)
    # the list holds the main body too: add and common fail without it (verified)
    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    combined = feat_mgr.InsertCombineFeature(
        s._BODY_OPERATIONS[key], bodies[main],
        win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH,
                                [bodies[n]._oleobj_ for n in [main, *names]]))
    if combined is None:
        raise SolidWorksError(f"SolidWorks could not {key} {', '.join(names)} and '{main}': do they overlap?")
    result = s._finish_feature(binding.wrap(combined, s._mod.IFeature), name,
                                  combined=[main, *names])
    remaining = s._part_bodies()
    main_before = volumes_before[main]
    # the main body may come out as several pieces (a cut that splits it), so
    # sum everything left and subtract the bodies the combine did not touch
    untouched = [body_name for body_name in bodies if body_name not in {main, *names}]
    try:
        main_after_volume = (sum(s._body_volume(body) for body in remaining)
                             - sum(volumes_before[body_name] for body_name in untouched))
    except Exception:  # noqa: BLE001
        main_after_volume = None
    volumes = {"main_before_mm3": round(main_before, 4)}
    if main_after_volume is not None:
        volumes["main_after_mm3"] = round(main_after_volume, 4)
        if key == "subtract":
            volumes["removed_mm3"] = round(main_before - main_after_volume, 4)
        elif key == "add":
            volumes["added_mm3"] = round(main_after_volume - main_before, 4)
        else:
            volumes["kept_mm3"] = round(main_after_volume, 4)
            volumes["removed_mm3"] = round(main_before - main_after_volume, 4)
    result["volumes"] = volumes
    overlaps = {body_name: (s._overlap_of_copies(*copies[body_name])
                           if copies.get(body_name) else None)
                for body_name in names}
    result["tools_detail"] = [
        {"name": body_name,
         "volume_mm3": round(volumes_before[body_name], 4),
         "overlap_mm3": overlaps[body_name]["volume_mm3"] if overlaps[body_name] else None,
         "overlap_box_mm": overlaps[body_name]["bounding_box_mm"] if overlaps[body_name] else None}
        for body_name in names]
    result["bodies"] = [body.Name for body in remaining]
    return result


def _delete_keep_bodies(s, bodies, keep: bool, name: str) -> dict:
    """Delete the named bodies, or keep only them (Delete/Keep Body feature)."""
    model = s._require_model()
    s._require_part()
    existing = {body.Name: body for body in s._part_bodies()}
    names = [bodies] if isinstance(bodies, str) else list(bodies or ())
    if not names:
        raise SolidWorksError("Name the bodies to " + ("keep" if keep else "delete") +
                              f" (there are: {', '.join(existing) or 'none'}).")
    unknown = [body_name for body_name in names if body_name not in existing]
    if unknown:
        raise SolidWorksError(f"No body {', '.join(unknown)} (there are: {', '.join(existing)}).")
    if keep and len(set(names)) == len(existing):
        return {"ok": True, "feature": None, "note": "All bodies are kept; nothing was deleted.",
                "bodies": [body.Name for body in s._part_bodies()]}
    if not keep and len(set(names)) == len(existing):
        raise SolidWorksError("That would delete every body; keep at least one.")
    model.ClearSelection2(True)
    for body_name in names:
        if not existing[body_name].Select2(True, None):
            raise SolidWorksError(f"Could not select body '{body_name}' to "
                                  + ("keep" if keep else "delete") + " it.")
    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    feature = feat_mgr.InsertDeleteBody2(bool(keep))
    if feature is None:
        raise SolidWorksError(
            f"SolidWorks could not {'keep' if keep else 'delete'} "
            f"{', '.join(names)}; the part is unchanged.")
    result = s._finish_feature(binding.wrap(feature, s._mod.IFeature), name)
    result["bodies"] = [body.Name for body in s._part_bodies()]
    return result


def delete_bodies(s, bodies, name: str = "DeleteBody") -> dict:
    """Delete solid bodies by list_bodies name, as one Delete Body feature.

    Use it on bodies that came in with insert_part and cannot be combined
    away (no overlap with the part): a blank or a flow domain that misses
    the core. At least one body must remain.
    """
    return s._delete_keep_bodies(bodies, False, name)


def keep_bodies(s, bodies, name: str = "KeepBody") -> dict:
    """Keep only the named solid bodies and delete every other one.

    The inverse of delete_bodies: after inserting several parts, name the
    bodies the result needs (the core, the blank) and the rest goes. All
    bodies being kept is a no-op.
    """
    return s._delete_keep_bodies(bodies, True, name)


def split_body(s, plane: str, name: str = "Split") -> dict:
    """Split the part's body in two along a plane (front/top/right or a plane
    by name, such as one add_plane made): two bodies, named in the result,
    to combine differently or check apart."""
    model = s._require_model()
    s._require_part()
    ref, label = s._named_plane(plane)
    model.ClearSelection2(True)
    if not ref.Select2(False, 0):
        raise SolidWorksError(f"Could not select the {label}.")
    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    pieces = feat_mgr.PreSplitBody() or ()
    if len(pieces) < 2:
        model.ClearSelection2(True)
        raise SolidWorksError(f"The {label} does not cut through the part.")
    # one empty origin and save path per piece: keep them all in this part (verified)
    split = feat_mgr.PostSplitBody(
        win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, [getattr(p, "_oleobj_", p) for p in pieces]),
        False,
        win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, [None] * len(pieces)),
        win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_BSTR, [""] * len(pieces)))
    if split is None:
        raise SolidWorksError(f"SolidWorks could not split the part along the {label}.")
    result = s._finish_feature(split, name)
    result["bodies"] = [body.Name for body in s._part_bodies()]
    return result
