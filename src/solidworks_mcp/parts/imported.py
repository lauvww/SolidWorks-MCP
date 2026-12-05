"""Imported bodies: break links and recognise features."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session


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
