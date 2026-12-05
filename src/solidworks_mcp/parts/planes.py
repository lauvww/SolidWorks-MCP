"""Reference planes and profiles built on them."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session
import itertools
import math
from .. import binding
from ..constants import SW_REF_PLANE_ANGLE, SW_REF_PLANE_COINCIDENT, SW_REF_PLANE_DISTANCE, SW_REF_PLANE_FLIP
from ..errors import SolidWorksError
from ..units import mm_to_m


@tool(domain="parts.planes")
async def cut_profile_through_plane(points_mm: list, plane: str, depth_mm: float | None = None,
                                    name: str = "Cut", corner_radii_mm: float | list | None = None,
                                    keep_inside: bool = False) -> dict:
    """Cut a polygon sketched on a reference plane, symmetric about that plane.

    plane: 'front' (z = 0), 'top' (y = 0), 'right' (x = 0) or the name of another
    plane in the part ('Plane1'); points_mm = 3D [x, y, z] points ON that plane
    (e.g. x = 0 for 'right'), or all [u, v] in the plane's own frame (as
    add_plane and add_sketch give it). Cuts through all in
    both directions (depth_mm omitted) or depth_mm in total, centred on the
    plane. For shapes seen from the side: wedges, windows, symmetric recesses.
    corner_radii_mm rounds the corners as for add_extruded_profile.
    keep_inside=True cuts away everything OUTSIDE the profile (through all):
    extrude the front view, cut the side view with keep_inside, and the part is
    the 3D shape both views agree on. Returns mass properties.
    """
    return await _call(_session.cut_profile_through_plane, points_mm, plane, depth_mm, name, corner_radii_mm,
                       keep_inside)


@tool(domain="parts.planes")
async def add_plane(base: str = "front", offset_mm: float = 0.0, angle_deg: float = 0.0,
                    about: str | None = None, name: str | None = None) -> dict:
    """Make a reference plane to sketch on: an offset or a turned plane, its position a dimension.

    base moved offset_mm along its normal (base: front/top/right or a plane by
    name), or a default plane turned angle_deg about a model axis it holds,
    about='x'/'y'/'z' (front holds x and y, top x and z, right y and z), by the
    right-hand rule. For both, turn first, then offset that plane. Returns its
    name for plane= arguments, and origin_mm, normal, x_axis and y_axis: a point
    (u, v) on it is origin + u x_axis + v y_axis.
    """
    return await _call(_session.add_plane, base, offset_mm, angle_deg, about, name)


@tool(domain="parts.planes")
async def add_extruded_profile_on_plane(points_mm: list, plane: str, depth_mm: float, reverse: bool = False,
                                        name: str = "Extrude",
                                        corner_radii_mm: float | list | None = None, draft_deg: float = 0.0,
                                        merge: bool = True) -> dict:
    """Extrude a polygon drawn on a reference plane, such as one add_plane made at an angle.

    points_mm = 3D [x, y, z] points ON the plane (origin + u x_axis + v y_axis
    from add_plane), or all [u, v] in that frame. depth_mm along the plane's normal, or the other way with
    reverse=True; merged with the part. corner_radii_mm, draft_deg and merge
    work as for add_extruded_profile. Returns mass properties.
    """
    return await _call(_session.add_extruded_profile_on_plane, points_mm, plane, depth_mm, reverse, name,
                       corner_radii_mm, draft_deg, merge)

# --- session operations -----------------------------------------------------

def _first_ref_plane(s):
    """The Front plane, where new geometry starts (see _default_plane)."""
    return s._default_plane("front")


def _default_plane(s, key: str):
    """The default plane 'front' / 'top' / 'right' by where it lies: through
    the origin, with the axes the sketches on it are drawn in. Not by name,
    which changes with the language, nor by place in the tree: a template
    held another plane first, and every part came out turned."""
    axes = s._DEFAULT_PLANE_AXES[key]
    planes = s._ref_planes()
    transforms = []
    for feat in planes:
        transforms.append(s._plane_transform(feat))
        if s._lies_along(transforms[-1], axes):
            return feat
    if any(s._lies_along(data, s._Z_UP_FRONT_AXES) for data in transforms):
        raise SolidWorksError("This part comes from a Z-up part template (an option since SolidWorks 2025): "
                              "its Front, Top and Right planes are turned, and the tools build in SolidWorks' "
                              "standard Y-up frame. Make new parts Y-up: make a part with Y-up chosen in the "
                              "New Document dialog, save it as a part template (.prtdot), and set that file "
                              "as the part template under Tools > Options > System Options > Default "
                              "Templates. Choosing Y-up in the dialog alone is not used for parts made "
                              "through the API.")
    raise SolidWorksError(f"The part has no {key} plane: none of {', '.join(f.Name for f in planes)} lies "
                          f"through the origin facing {axes[2]}. Is its template unusual?")


def _lies_along(data, axes) -> bool:
    """Whether a plane with Transform `data` runs through the origin with these axes."""
    through_origin = abs(sum(o * n for o, n in zip(data[9:12], data[6:9]))) < 1e-9
    return through_origin and all(abs(a - b) < 1e-9 for a, b in zip(data[:9], itertools.chain(*axes)))


def _plane_transform(s, feat) -> tuple:
    """A reference plane's IRefPlane.Transform: x axis, y axis, normal, origin (metres)."""
    return binding.wrap(binding.wrap(feat.GetSpecificFeature2(), s._mod.IRefPlane).Transform,
                        s._mod.IMathTransform).ArrayData


def add_extruded_profile_on_plane(s, points_mm: list, plane: str, depth_mm: float,
                                  reverse: bool = False, name: str = "Extrude",
                                  corner_radii_mm=None, draft_deg: float = 0.0, merge: bool = True) -> dict:
    """Extrude a polygon sketched on a reference plane, merged with the body.

    plane: 'front', 'top', 'right' or a plane by name, such as one add_plane
    made at an angle. points_mm are 3D [x, y, z] vertices ON that plane, or
    all [u, v] in the plane: for 'front' (x, y), 'top' (x, z), 'right'
    (y, z); for a named plane, its own frame (origin + u x_axis + v y_axis
    from add_plane).
    depth_mm along the plane's normal, or the other way with reverse=True.
    corner_radii_mm, draft_deg and merge work as for add_extruded_profile.
    Returns mass properties.
    """
    if depth_mm <= 0:
        raise SolidWorksError(f"depth must be > 0 (got {depth_mm}).")
    if not points_mm:
        raise SolidWorksError("No profile points given.")
    in_plane = s._plane_point_size(points_mm) == 2
    s._check_draft(draft_deg)
    corners = s._profile_corners(points_mm, corner_radii_mm)
    model = s._require_model()
    ref, label = s._named_plane(plane)
    model.ClearSelection2(True)
    if not ref.Select2(False, 0):
        raise SolidWorksError(f"Could not select the {label}.")
    sk = binding.wrap(model.SketchManager, s._mod.ISketchManager)
    sketch = s._open_face_sketch(sk, label)
    try:
        if in_plane and str(plane).lower() in ("front", "top", "right"):
            # [u, v] on a default plane are model coordinates in that plane:
            # front (x, y), top (x, z), right (y, z). The sketch's own frame
            # may run v the other way (the Top plane's v is -Z), so map the
            # model point instead of taking [u, v] as the sketch's (u, v).
            key = str(plane).lower()
            model_points = ([[u, v, 0.0] for u, v in points_mm] if key == "front" else
                            [[u, 0.0, v] for u, v in points_mm] if key == "top" else
                            [[0.0, u, v] for u, v in points_mm])
            uv_m = [s._model_to_sketch_uv(sketch, *(mm_to_m(c) for c in point), label)
                    for point in model_points]
        else:
            uv_m = s._plane_points_uv(sketch, points_mm, in_plane, label)
        defined = s._draw_defined_polygon(sk, s._clean_polygon(uv_m), corners)
    finally:
        model.ClearSelection2(True)
        sk.InsertSketch(True)  # close the sketch, also when a point is rejected
    return s._extrude_sketch(depth_mm, name, defined, f"Is the profile on the {label} closed?", reverse=reverse,
                                draft_deg=draft_deg, merge=merge)


def _named_plane(s, plane: str):
    """A reference plane: 'front' / 'top' / 'right' (the default planes, in
    any template language) or the name of a plane in the tree, such as one a
    person made. Returns (plane, label)."""
    key = str(plane).lower()
    if key in s._DEFAULT_PLANE_AXES:
        return s._default_plane(key), f"{key} plane"
    planes = s._ref_planes()
    named = [p for p in planes if p.Name == plane] or [p for p in planes if p.Name.lower() == key]
    if len(named) != 1:
        raise SolidWorksError(f"No plane '{plane}'. Use 'front', 'top', 'right' or a plane of the part: "
                              f"{', '.join(p.Name for p in planes)}.")
    return named[0], f"plane '{named[0].Name}'"


def _plane_at(s, plane: str, offset_mm: float):
    """The plane `plane` (see _named_plane), or a new plane parallel to it
    offset_mm along its normal (negative: the other way). Returns (plane, created)."""
    model = s._require_model()
    base, label = s._named_plane(plane)
    if offset_mm == 0:
        return base, False
    model.ClearSelection2(True)
    if not base.Select2(False, 0):
        raise SolidWorksError(f"Could not select the {label}.")
    constraint = SW_REF_PLANE_DISTANCE | (SW_REF_PLANE_FLIP if offset_mm < 0 else 0)
    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    if feat_mgr.InsertRefPlane(constraint, mm_to_m(abs(offset_mm)), 0, 0.0, 0, 0.0) is None:
        raise SolidWorksError(f"Could not create a plane {offset_mm:g} mm from the {label}.")
    # InsertRefPlane's return is a generic dispatch without Select2; take the
    # new plane from the tree instead.
    return s._last_ref_plane(), True


def add_plane(s, base: str = "front", offset_mm: float = 0.0, angle_deg: float = 0.0,
              about: str | None = None, name: str | None = None) -> dict:
    """A reference plane to build on, its position a dimension.

    Either `base` (front/top/right or a plane by name) moved offset_mm along
    its normal, or a default plane turned angle_deg about the model axis
    `about` that it holds (front holds x and y, top x and z, right y and z),
    by the right-hand rule. For both, turn first and offset that plane next.
    Returns the plane's name and how a sketch on it lies in the model:
    origin_mm, normal, x_axis and y_axis, so a point (u, v) on it is
    origin + u x_axis + v y_axis.
    """
    if bool(offset_mm) == bool(angle_deg):
        raise SolidWorksError("Give offset_mm or angle_deg (for both: turn first, then offset that plane).")
    key = axis = None
    if angle_deg:
        key, axis = str(base).lower(), str(about or "").lower()
        if axis not in s._AXIS_PLANES:
            raise SolidWorksError(f"about must be 'x', 'y' or 'z' (got {about!r}).")
        if key not in s._AXIS_PLANES[axis]:
            raise SolidWorksError(f"The {axis} axis lies in the {' and '.join(s._AXIS_PLANES[axis])} planes: "
                                  f"turn one of those about it (got '{base}').")
        if not 0.0 < abs(angle_deg) < 180.0:
            raise SolidWorksError(f"angle_deg must be between -180 and 180, not 0 (got {angle_deg}).")
    s._require_model()
    if angle_deg:
        plane = s._turned_plane(key, axis, angle_deg)
    else:
        plane, _ = s._plane_at(base, offset_mm)
    if name:
        plane.Name = name
        if plane.Name != name:
            raise SolidWorksError(f"The plane could not be named '{name}' (it is '{plane.Name}'): is the name taken?")
    dimension = s._first_dimension_name(plane)
    return {"ok": True, "plane": plane.Name, "dimensions": {"angle" if angle_deg else "offset": dimension},
            **s._plane_frame(plane)}


def _turned_plane(s, base: str, axis: str, angle_deg: float):
    """The default plane `base` turned angle_deg about the model axis `axis`
    (right-hand rule). SolidWorks picks its own sense, so the normal is
    checked and the plane built the other way round when it is wrong."""
    model = s._model
    base_plane, _ = s._named_plane(base)
    expected = s._turned_normal(s._PLANE_NORMALS[base], axis, angle_deg)
    reference_axis = s._model_axis(axis)
    feat_mgr = binding.wrap(model.FeatureManager, s._mod.IFeatureManager)
    for flip in (False, True):
        before = {f.Name for f in s._history()}
        model.ClearSelection2(True)
        if not (base_plane.Select2(False, 0) and reference_axis.Select2(True, 1)):
            raise SolidWorksError(f"Could not select the {base} plane and the {axis} axis.")
        constraint = SW_REF_PLANE_ANGLE | (SW_REF_PLANE_FLIP if flip else 0)
        if feat_mgr.InsertRefPlane(constraint, math.radians(abs(angle_deg)), SW_REF_PLANE_COINCIDENT,
                                   0.0, 0, 0.0) is None:
            raise SolidWorksError(f"Could not turn the {base} plane {angle_deg:g} degrees about {axis}.")
        plane = s._last_ref_plane()
        normal = s._plane_frame(plane)["normal"]
        if abs(sum(n * e for n, e in zip(normal, expected))) > 1 - 1e-6:
            return plane
        s._remove_features_since(before)  # turned the wrong way: build it the other way round
    raise SolidWorksError(f"SolidWorks did not turn the {base} plane {angle_deg:g} degrees about {axis}.")


def _turned_normal(normal, axis: str, angle_deg: float) -> list:
    """`normal` turned angle_deg about the model axis `axis` by the right-hand
    rule; pure, unit-tested."""
    c, s = math.cos(math.radians(angle_deg)), math.sin(math.radians(angle_deg))
    x, y, z = normal
    if axis == "x":
        return [x, c * y - s * z, s * y + c * z]
    if axis == "y":
        return [c * x + s * z, y, -s * x + c * z]
    return [c * x - s * y, s * x + c * y, z]


def _model_axis(s, axis: str):
    """A reference axis along the model axis `axis`, where its two default
    planes meet; made once, named 'Axis X' etc., and hidden."""
    label = f"Axis {axis.upper()}"
    found = [f for f in s._history() if f.Name == label and f.GetTypeName2() == "RefAxis"]
    if found:
        return found[0]
    model = s._model
    first, second = (s._named_plane(key)[0] for key in s._AXIS_PLANES[axis])
    model.ClearSelection2(True)
    if not (first.Select2(False, 0) and second.Select2(True, 0)) or not model.InsertAxis2(True):
        raise SolidWorksError(f"Could not make a reference axis along {axis}.")
    made = [f for f in s._history() if f.GetTypeName2() == "RefAxis"][-1]
    made.Name = label
    if made.Select2(False, 0):
        model.BlankRefGeom()  # construction geometry; keep screenshots clean
    model.ClearSelection2(True)
    return made
