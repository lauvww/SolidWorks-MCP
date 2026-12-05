"""Imported bodies: break links and recognise features."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session
import os
import re
try:
    import pythoncom
    import win32com.client
    import win32gui
except ImportError:  # off Windows the server still lists its tools
    pythoncom = win32com = win32gui = None
from .. import binding
from ..constants import FW_CREATE_ADD_CONSTRAINTS, FW_CREATE_ALLOW_FAIL, FW_RECOGNITION_OPTIONS
from ..errors import SolidWorksError


@tool(domain="parts.imported")
async def break_import_links() -> dict:
    """Break the 3D Interconnect links of imported features in the current part.

    A STEP/IGES/Parasolid part imported with 3D Interconnect on carries an
    MBimport feature linked to its source file. Break the link so the body is a
    plain BaseBody that FeatureWorks and normal feature editing can work on.
    Breaking is irreversible: the link to the source is gone. Returns the
    features that were broken (and the BaseBody features now in the tree).
    """
    return await _call(_session.break_import_links)


@tool(domain="parts.imported")
async def recognize_features(features: str | list = "all", faces: str = "all",
                             create: bool = True, add_constraints: bool = True,
                             allow_fail: bool = True) -> dict:
    """Recognize an imported body's features with FeatureWorks, into a native tree.

    FeatureWorks must be installed and licensed; the tool loads it on demand.
    features: 'all' (the default) or names from 'extrude', 'volume', 'revolve',
    'holes', 'chamfers', 'ribs' (and the sheet-metal types). On this build the
    engine needs the sheet-metal bits in the mask to run at all (solid-only masks
    recognized 0 in testing), which is why 'all' is the safe choice; a plate-like
    body may then be recognized as sheet metal. faces: 'all' (default) or a point
    '@x,y,z' on the face to start from. create builds the features; add_constraints
    asks FeatureWorks to constrain their sketches; allow_fail keeps features that
    need a rebuild. Recognition can take minutes on a complex part (the call waits
    up to 15 minutes). Recognized sketches are often still under-defined: finish
    them with list_sketch_relations, add_sketch_relation and add_sketch_dimension.
    Returns the features it added, and the sketches still under-defined and any
    feature that fails to rebuild in the whole part (not only the new features).
    """
    return await _call(_session.recognize_features, features, faces, create, add_constraints,
                       allow_fail, timeout=900)

# --- session operations -----------------------------------------------------

def break_import_links(s) -> dict:
    """Break the 3D Interconnect links of imported features in the current part.

    A STEP/IGES/Parasolid part opened with 3D Interconnect on arrives as an
    MBimport feature linked to its source file. FeatureWorks and normal feature
    editing work on the body once that link is broken; the feature becomes a
    BaseBody. Breaking is irreversible: the link to the source is gone.
    """
    s._require_part()
    links = []
    for feature in s._iter_features():
        try:
            if feature.Is3DInterconnectFeature:
                links.append(feature)
                continue
        except pythoncom.com_error:
            pass
        if feature.GetTypeName2() == "MBimport":
            links.append(feature)
    if not links:
        raise SolidWorksError(
            "No 3D Interconnect link to break in this part. The import was either made with 3D "
            "Interconnect off (a dumb body already) or its link is already broken.")
    broken, failed = [], []
    for feature in links:
        name = feature.Name
        try:
            status = feature.BreakLink(False, True)
        except pythoncom.com_error as exc:
            failed.append(f"{name} ({exc})")
            continue
        if status == 0:
            broken.append(name)
        else:
            failed.append(f"{name} (status {status})")
    s._model.ForceRebuild3(False)
    if failed:
        raise SolidWorksError(
            f"Broke {len(broken)} import link(s) ({', '.join(broken) or 'none'}), but could not break "
            f"{', '.join(failed)}. The part is partly broken; check it in SolidWorks.")
    return {"ok": True, "broken": broken, "broken_count": len(broken),
            "bodies": [{"name": feature.Name, "type": feature.GetTypeName2()}
                       for feature in s._iter_features()
                       if feature.GetTypeName2() == "BaseBody"]}


def _featureworks(s):
    """The FeatureWorks add-in object, loaded on demand."""
    sw = s._ensure()
    try:
        app = sw.GetAddInObject("FeatureWorks.FeatureWorksApp")
    except pythoncom.com_error:
        app = None
    if app is not None:
        return app
    dll = os.path.join(sw.GetExecutablePath(), "fworks", "fworks.dll")
    if not os.path.isfile(dll):
        raise SolidWorksError(
            f"FeatureWorks is not installed where this SOLIDWORKS expects it ({dll}). It comes with "
            "SOLIDWORKS Professional/Premium; install it or enable it in Tools > Add-Ins.")
    status = sw.LoadAddIn(dll)
    try:
        app = sw.GetAddInObject("FeatureWorks.FeatureWorksApp")
    except pythoncom.com_error:
        app = None
    if app is None:
        loaded = (" It reported itself already loaded, but its object is not available."
                  if status == 2 else "")
        raise SolidWorksError(
            f"FeatureWorks could not be loaded (LoadAddIn returned {status}).{loaded} Enable FeatureWorks "
            "in Tools > Add-Ins and check that its license is available.")
    return app


def _recognition_mask(cls, features) -> int:
    """The FeatureWorks automatic-recognition bitmask for 'all' or feature names."""
    if features is None:
        features = "all"
    if isinstance(features, int) and not isinstance(features, bool):
        if not 0 < features <= sum(FW_RECOGNITION_OPTIONS.values()):
            raise SolidWorksError(f"features as a mask must be 1..{sum(FW_RECOGNITION_OPTIONS.values())} "
                                  f"(got {features}).")
        return features
    if isinstance(features, str):
        text = features.strip().lower()
        if text == "all":
            return sum(FW_RECOGNITION_OPTIONS.values())
        features = [part for part in re.split(r"[,\s]+", text) if part]
    if not isinstance(features, (list, tuple)) or not features:
        raise SolidWorksError("features must be 'all' or a list of names such as ['extrude', 'holes'].")
    mask = 0
    for name in features:
        key = str(name).strip().lower().replace("_", "-")
        key = cls._FW_ALIASES.get(key, key)
        if key not in FW_RECOGNITION_OPTIONS:
            raise SolidWorksError(f"Unknown FeatureWorks feature '{name}'. Use 'all' or: "
                                  f"{', '.join(FW_RECOGNITION_OPTIONS)}.")
        mask |= FW_RECOGNITION_OPTIONS[key]
    return mask


def _select_faces_for_recognition(s, body, faces) -> int:
    """Select the faces FeatureWorks starts from: all of them, or the face at '@x,y,z'."""
    s._model.ClearSelection2(True)
    if str(faces).strip().lower() == "all":
        count = 0
        for face in body.GetFaces() or ():
            if binding.wrap(face, s._mod.IEntity).Select4(True, None):
                count += 1
        return count
    point = s._point_selector(faces)
    face = s._part_face_at(point)
    if face is None or not binding.wrap(face, s._mod.IEntity).Select4(True, None):
        raise SolidWorksError(f"No face at '{faces}' to select for FeatureWorks; use 'all' or a point "
                              "'@x,y,z' on a face.")
    return 1


def recognize_features(s, features="all", faces="all", create=True,
                       add_constraints=True, allow_fail=True) -> dict:
    """Recognize an imported body's features with FeatureWorks, into a native tree.

    The part must be a solid body, imported or dumb (break_import_links first for
    a linked STEP). features: 'all' (the default) or the feature types to look
    for; on this build the sheet-metal bits in the mask are what make the engine
    run at all (solid-only masks recognized 0 in testing), so 'all' is the safe
    choice. faces: 'all', or a point '@x,y,z' on a face to start from. create
    makes the features (add_constraints asks FeatureWorks to constrain their
    sketches; allow_fail keeps features that need a rebuild). Recognition can
    take minutes on a complex part. under_defined and failing_features describe
    the whole part, not only the features this call added.
    """
    s._require_part()
    mask = s._recognition_mask(features)
    body = s._solid_body(visible_only=False)
    app = s._featureworks()
    selected = s._select_faces_for_recognition(body, faces)
    if selected == 0:
        raise SolidWorksError("No face of the body could be selected; FeatureWorks needs a face selection.")
    before = {feature.Name for feature in s._iter_features()}
    recognized = int(app.RecognizeFeatureAutomatic(mask))
    if recognized <= 0:
        s._model.ClearSelection2(True)
        raise SolidWorksError(
            "FeatureWorks recognized no feature. It needs the FeatureWorks add-in enabled and licensed "
            "(Tools > Add-Ins), a face selected (faces='all' is the default) and usually the full mask "
            "(features='all'); solid-only masks returned 0 in testing. If the body still carries a "
            "3D Interconnect link, call break_import_links first.")
    created = None
    if create:
        options = ((FW_CREATE_ADD_CONSTRAINTS if add_constraints else 0)
                   | (FW_CREATE_ALLOW_FAIL if allow_fail else 0))
        created = bool(app.CreateFeatures(options))
        if not created:
            raise SolidWorksError(
                f"FeatureWorks recognized {recognized} feature(s) but CreateFeatures returned False. "
                "Try allow_fail=True, or recognize on a simpler body.")
    s._model.ClearSelection2(True)
    s._model.ForceRebuild3(False)
    added = [feature for feature in s._iter_features() if feature.Name not in before]
    return {"ok": True, "recognized": recognized, "created": created,
            "features": [{"name": feature.Name, "type": feature.GetTypeName2()} for feature in added],
            "under_defined": s._under_defined_sketches(),
            "failing_features": s._failing_features()}
