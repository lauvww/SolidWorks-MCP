"""SolidWorks operations.

A thin, stateful wrapper over the COM API. Every method here must run on the COM
worker thread (see com_worker). Methods return plain JSON-serialisable dicts so
the MCP tools can hand them straight back to the agent.

The call sequences (enum values, FeatureExtrusion3 argument order, the
language-independent plane walk, forced-SI mass properties) are the ones proven
green by scripts/m1_block.py and scripts/m2_parametric.py.
"""

import contextlib
import difflib
import functools
import html
import itertools
import json
import math
import os
import re
import shutil
import tempfile
import time
import uuid
from importlib import resources
from xml.sax.saxutils import quoteattr

import pythoncom
import win32com.client
import win32gui

from . import __version__, binding, body_kit, feature_kit, free_sketch, selection
from .constants import (
    FEATURE_ERRORS,
    DRAWING_FORMATS,
    EXPORT_FORMATS,
    FW_CREATE_ADD_CONSTRAINTS,
    FW_CREATE_ALLOW_FAIL,
    FW_RECOGNITION_OPTIONS,
    IMPORT_FORMATS,
    SW_BODY_INTERSECT,
    SW_BODY_SHEET,
    SW_INSERT_PART_BREAK_LINK,
    SW_INSERT_PART_PLANES,
    SW_INSERT_PART_SOLIDS,
    SW_SAVE_ASM_AS_PART_MODES,
    SW_SAVE_ASM_AS_PART_PREFERENCE,
    LENGTH_UNITS,
    MATE_TYPES,
    MCP_MATERIAL_DATABASE,
    RAY_HIT_WIDTH,
    SW_ANGULAR_DIMENSION,
    SW_DIMENSION_DRIVING,
    SW_DIMENSION_PARAM_ANGULAR,
    SW_ADD_COMPONENT_CURRENT_CONFIG,
    SW_ADD_MATE_NO_ERROR,
    SW_BODY_SOLID,
    SCREW_FITS,
    SKETCH_RELATION_TYPES,
    SKETCH_STATUSES,
    SW_CHAMFER_ANGLE_DISTANCE,
    SW_COMPONENT_LIGHTWEIGHT_STATES,
    SW_COMPONENT_SUPPRESSED,
    SW_CONSTRAINED_CORNER_KEEP,
    SW_CONSTRAINT_COINCIDENT,
    SW_CONSTRAINT_COLINEAR,
    SW_CONSTRAINT_CONCENTRIC,
    SW_CONSTRAINT_EQUAL,
    SW_CONSTRAINT_FIXED,
    SW_CONSTRAINT_HORIZONTAL,
    SW_CONSTRAINT_HORIZONTAL_POINTS,
    SW_CONSTRAINT_MERGE_POINTS,
    SW_CONSTRAINT_MIDPOINT,
    SW_CONSTRAINT_PARALLEL,
    SW_CONSTRAINT_PERPENDICULAR,
    SW_CONSTRAINT_RADIUS,
    SW_CONSTRAINT_SYMMETRIC,
    SW_CONSTRAINT_TANGENT,
    SW_CONSTRAINT_VERTICAL,
    SW_CONSTRAINT_VERTICAL_POINTS,
    SW_COSMETIC_THREAD_WITH_CALLOUT,
    SW_DELETE_ABSORBED,
    SW_DELETE_CHILDREN,
    SW_DETAILING_NO_OPTION,
    SW_DOC_ASSEMBLY,
    SW_DOC_DRAWING,
    SW_DOC_PART,
    SW_DONT_REBUILD_ACTIVE_DOC,
    SW_DWG_PAPER_A4,
    SW_END_COND_BLIND,
    SW_END_COND_MID_PLANE,
    SW_END_COND_THROUGH_ALL,
    SW_END_COND_UP_TO_NEXT,
    SW_END_COND_UP_TO_SURFACE,
    SW_FEATURE_CHAMFER_FLIP,
    SW_FEATURE_SCOPE_ALL_BODIES,
    SW_FILE_LOCATIONS_MATERIALS,
    SW_FILLET_OPT_PROPAGATE,
    SW_FILLET_OPT_STRAIGHT_TRANSITION,
    SW_FILLET_OPT_UNIFORM_RADIUS,
    SW_FILLET_TYPE_FULL_ROUND,
    SW_FILLET_TYPE_SIMPLE,
    SW_FILLET_TYPE_VARIABLE,
    SW_MARK_FULL_ROUND_CENTRE,
    SW_MARK_FULL_ROUND_SIDE_1,
    SW_MARK_FULL_ROUND_SIDE_2,
    SW_MARK_MIRROR_BODY,
    SW_MARK_MIRROR_FEATURE,
    SW_MARK_MIRROR_PLANE,
    SW_MATE_ALIGN_CLOSEST,
    SW_MOVE_BEFORE,
    SW_OPEN_DOC_SILENT,
    SW_PREF_DEFAULT_TEMPLATE_ASSEMBLY,
    SW_PREF_DEFAULT_TEMPLATE_PART,
    SW_FM_SWEEP_THREAD,
    SW_FULLY_CONSTRAINED,
    SW_OVER_DEFINED,
    SW_HOR_LINEAR_DIMENSION,
    SW_IMPORT_ENTIRE_MODEL,
    SW_INSERT_DIMENSIONS,
    SW_ISO_SCREW_CLEARANCES,
    SW_ISO_SOCKET_COUNTERSUNK,
    SW_ISO_SOCKET_HEAD_CAP,
    SW_ISO_TAPPED_HOLE,
    SW_PREF_DEFAULT_TEMPLATE_DRAWING,
    SW_RAY_HIT_EXIT,
    SW_RAY_NORMALS_ENTRY_EXIT,
    SW_REF_PLANE_ANGLE,
    SW_REF_PLANE_COINCIDENT,
    SW_REF_PLANE_DISTANCE,
    SW_REF_PLANE_FLIP,
    SW_RELATIONS_ALL,
    SW_SKETCH_ARC,
    SW_SKETCH_LINE,
    SW_SKETCH_SPLINE,
    SW_SKETCH_TEXT,
    SW_SAVE_AS_CURRENT_VERSION,
    SW_SAVE_AS_OPTIONS_SILENT,
    SW_SEL_EXT_SKETCH_POINTS,
    SW_SEL_FACES,
    SW_SEL_SKETCH_POINTS,
    SW_SLOT_CREATION_LINE,
    SW_SLOT_LENGTH_CENTER,
    SW_START_SKETCH_PLANE,
    SW_STL_ANGLE_TOLERANCE,
    SW_STL_DEVIATION,
    SW_STL_QUALITY,
    SW_STL_QUALITY_COARSE,
    SW_STL_QUALITY_CUSTOM,
    SW_STL_QUALITY_FINE,
    SW_SUPPRESS_FEATURE,
    SW_TEXT_JUSTIFY_LEFT,
    SW_THIS_CONFIGURATION,
    SW_THREAD_END_BLIND,
    SW_THREAD_METHOD_CUT,
    SW_TOGGLE_3D_INTERCONNECT,
    SW_TOGGLE_INPUT_DIM_VAL_ON_CREATE,
    SW_TOGGLE_STL_DONT_TRANSLATE,
    SW_TOGGLE_DISPLAY_AXES,
    SW_TOGGLE_DISPLAY_PLANES,
    SW_TOGGLE_STL_ONE_FILE,
    SW_UNITS_LINEAR,
    SW_UNSUPPRESS_DEPENDENT,
    SW_VERT_LINEAR_DIMENSION,
    SW_WZD_COUNTERBORE,
    SW_WZD_COUNTERSINK,
    SW_WZD_HOLE,
    SW_WZD_STANDARD_ISO,
    SW_WZD_TAP,
    THREAD_PROFILE_EXTERNAL,
    THREAD_PROFILE_INTERNAL,
    VIEWS,
)
from . import assemblies, documents, drawings, parts
from .assemblies import components as _assemblies_components  # noqa: F401 - load package paths
from .assemblies import convert as _assemblies_convert  # noqa: F401
from .assemblies import create as _assemblies_create  # noqa: F401
from .assemblies import inspect as _assemblies_inspect  # noqa: F401
from .assemblies import mates as _assemblies_mates  # noqa: F401
from .documents import close as _documents_close  # noqa: F401
from .documents import exchange as _documents_exchange  # noqa: F401
from .documents import open as _documents_open  # noqa: F401
from .documents import save as _documents_save  # noqa: F401
from .drawings import create as _drawings_create  # noqa: F401
from .parts import appearance as _parts_appearance  # noqa: F401
from .parts import bodies as _parts_bodies  # noqa: F401
from .parts import create as _parts_create  # noqa: F401
from .parts import cut as _parts_cut  # noqa: F401
from .parts import features as _parts_features  # noqa: F401
from .parts import history as _parts_history  # noqa: F401
from .parts import holes as _parts_holes  # noqa: F401
from .parts import imported as _parts_imported  # noqa: F401
from .parts import inspect as _parts_inspect  # noqa: F401
from .parts import params as _parts_params  # noqa: F401
from .parts import planes as _parts_planes  # noqa: F401
from .parts import sketch as _parts_sketch  # noqa: F401
from .errors import SolidWorksError
from .runtime import _reads_only
from .mesh_tools import area, compare_sections, extents, load_mesh, section, simplify
from .region_tools import swept_outline
from .sketch_constraints import MAX_DIMENSIONED_VERTICES, SketchDefiner
from .units import deg_to_rad, m_to_mm, mm_to_m


class SolidWorksSession:
    """Holds the SolidWorks connection and the current part document."""

    def __init__(self) -> None:
        self._sw = None       # early-bound ISldWorks
        self._mod = None      # generated wrapper module
        self._model = None    # current IModelDoc2
        self._quiet_depth = 0  # inside _quiet_ui
        self._reading = 0      # inside a tool that only reads (_reads_only)
        self._to_wake = []     # (document, [(object, property)]) to switch back on after it
        self._guard_depth = 0  # inside run_guarded
        self._previous_active = None  # title of the document a call took the front from

    # --- connection -----------------------------------------------------------

    def _ensure(self):
        if self._sw is None:
            self.connect()
        return self._sw

    def connect(self) -> dict:
        """Attach to the running SolidWorks instance and configure it for automation."""
        self._sw = binding.connect()
        self._mod = binding.module()
        self._configure_for_automation()
        return self.get_status()

    def _configure_for_automation(self) -> None:
        # Suppress the modal "enter dimension value" popup so an unattended run
        # cannot deadlock waiting for a click. Best-effort.
        try:
            self._sw.SetUserPreferenceToggle(SW_TOGGLE_INPUT_DIM_VAL_ON_CREATE, False)
        except pythoncom.com_error:
            pass

    def _revision(self):
        # On the early-bound wrapper RevisionNumber may come back as a property
        # (string) or as a method, depending on how makepy generated it; handle
        # both. See Docs/PROGRESS.md.
        rev = self._sw.RevisionNumber
        return rev() if callable(rev) else rev

    def _require_model(self):
        """The current document, made SolidWorks' active one first.

        Sketching in a document that is open but not active fails at the first
        relation ('refused a horizontal relation'); that happened after
        open_part returned a part that was already open behind another document,
        and would after any switch of window in SolidWorks itself.

        When that takes the front from another document, its title is noted:
        run_guarded brings it back at the end of the call. A call that finds its
        document active already switches nothing, and brings nothing back.
        """
        if self._reading:
            # not activated, but kept still all the same: the guard against
            # SP4.0's random crash in slduiu.dll is the stilled view, not activation
            model = self._current_model()
            if self._quiet_depth:
                self._quiet(model)
            return model
        if self._model is None:
            raise SolidWorksError("No active document. Call 'new_part' or 'new_assembly' first.")
        title = self._model.GetTitle()
        active = binding.wrap(self._sw.ActiveDoc, self._mod.IModelDoc2)
        if active is None or active.GetTitle() != title:
            if active is not None and self._previous_active is None:
                self._previous_active = active.GetTitle()
            self._sw.ActivateDoc3(title, False, SW_DONT_REBUILD_ACTIVE_DOC, 0)
        if self._quiet_depth:
            self._quiet(self._model)
        if int(self._model.GetType()) == SW_DOC_ASSEMBLY and not self._model.IsEditingSelf():
            # left editing one of its parts (a double click in SolidWorks): the other
            # components show see-through and AddComponent5 returns None
            binding.wrap(self._model, self._mod.IAssemblyDoc).EditAssembly()
            if not self._model.IsEditingSelf():
                raise SolidWorksError(f"'{title}' is editing one of its parts and would not go back to editing "
                                      "the assembly; choose Edit Assembly in SolidWorks.")
        return self._model

    def _current_model(self):
        """The current document as it is, without making it SolidWorks' active one:
        enough to read it (features, dimensions, faces, mass properties)."""
        if self._model is None:
            raise SolidWorksError("No active document. Call 'new_part' or 'new_assembly' first.")
        return self._model

    @contextlib.contextmanager
    def _writing(self):
        """Within a read-only tool, a step that writes after all (the temporary
        sketch line measure_distance measures to): the document is made the
        active one and stilled first, as for every tool that writes."""
        reading, self._reading = self._reading, 0
        try:
            self._require_model()
            yield
        finally:
            self._reading = reading

    def _require_part(self):
        """The current document as an IPartDoc; raises if it is an assembly.

        Part tools would otherwise sketch into an assembly and fail much later
        with an opaque message, so the doc type is checked at the choke points
        every part builder passes through (_first_ref_plane / _solid_body).
        """
        model = self._require_model()
        if int(model.GetType()) != SW_DOC_PART:
            raise SolidWorksError(
                f"The current document '{model.GetTitle()}' is an assembly, not a part. "
                "Call 'new_part' or 'open_part', or use the assembly tools."
            )
        return binding.wrap(model, self._mod.IPartDoc)

    def _require_assembly(self):
        """The current document as an IAssemblyDoc; raises if it is a part."""
        model = self._require_model()
        if int(model.GetType()) != SW_DOC_ASSEMBLY:
            raise SolidWorksError(
                f"The current document '{model.GetTitle()}' is not an assembly. "
                "Call 'new_assembly' or 'open_assembly' first."
            )
        return binding.wrap(model, self._mod.IAssemblyDoc)

    # --- status ---------------------------------------------------------------

    def get_status(self) -> dict:
        sw = self._ensure()
        active = binding.wrap(sw.ActiveDoc, self._mod.IModelDoc2)
        active_title = active.GetTitle() if active is not None else None
        return {
            "ok": True,
            "connected": True,
            "server_version": __version__,
            "revision": self._revision(),
            "active_document": active_title,
            "current_part": self._model.GetTitle() if self._model is not None else None,
        }

    def describe_installation(self) -> dict:
        """What differs between SolidWorks installations: release, language,
        default templates and the part template's length unit.

        For the selftest. Opens a new part to read the unit and closes it again.
        """
        sw = self._ensure()
        templates = {}
        for kind, preference in (("part", SW_PREF_DEFAULT_TEMPLATE_PART),
                                 ("assembly", SW_PREF_DEFAULT_TEMPLATE_ASSEMBLY)):
            path = sw.GetUserPreferenceStringValue(preference)
            templates[f"{kind}_template"] = {"path": path, "found": bool(path) and os.path.isfile(path)}
        self.new_part()
        try:
            extension = binding.wrap(self._model.Extension, self._mod.IModelDocExtension)
            unit = extension.GetUserPreferenceInteger(SW_UNITS_LINEAR, SW_DETAILING_NO_OPTION)
        finally:
            self.close_part()
        return {"revision": self._revision(), "language": sw.GetCurrentLanguage(),
                "units": LENGTH_UNITS.get(unit, f"unit {unit}"), **templates}

    # --- document lifecycle ---------------------------------------------------



    _DOC_TYPES = {SW_DOC_PART: "part", SW_DOC_ASSEMBLY: "assembly", SW_DOC_DRAWING: "drawing"}









    _IMPORT_LIMIT_MB = 30  # a 77 MB STEP ran past the 120 s call limit




    # --- imported bodies: break the 3D Interconnect link, FeatureWorks ----------



    _FW_ALIASES = {"hole": "holes", "chamfer": "chamfers", "fillet": "chamfers",
                   "fillets": "chamfers", "rib": "ribs", "extrudes": "extrude",
                   "revolves": "revolve"}





    # --- geometry -------------------------------------------------------------


    # each default plane by its axes: x axis, y axis, normal (as IRefPlane.Transform gives them)
    _DEFAULT_PLANE_AXES = {
        "front": ((1, 0, 0), (0, 1, 0), (0, 0, 1)),
        "top": ((1, 0, 0), (0, 0, -1), (0, 1, 0)),
        "right": ((0, 0, -1), (0, 1, 0), (1, 0, 0)),
    }


    # the Front plane of a part from a Z-up template, which turns every default
    # plane: it faces +x, and a sketch on it runs along +y and +z
    _Z_UP_FRONT_AXES = ((0, 1, 0), (0, 0, 1), (1, 0, 0))




    # A face's normal alone does not identify it: a shelled/walled part has SEVERAL
    # planar faces with the same outward normal (e.g. for +Z the outer top face and
    # the inner floor of the opposite wall). They are told apart by WHERE they sit
    # along that normal, so every face lookup picks an extreme: 'outer' = furthest
    # along the direction (the part's outside skin), 'inner' = least far (the
    # cavity side). Picking whichever face the API happened to list first -- what
    # this used to do -- silently returned the wrong one on any hollow part.
    _FACE_SIDES = ("outer", "inner")







    _DIRECTIONS = {
        "+x": (1.0, 0.0, 0.0), "-x": (-1.0, 0.0, 0.0),
        "+y": (0.0, 1.0, 0.0), "-y": (0.0, -1.0, 0.0),
        "+z": (0.0, 0.0, 1.0), "-z": (0.0, 0.0, -1.0),
    }





    _EDGE_AXES = {"x": (1.0, 0.0, 0.0), "y": (0.0, 1.0, 0.0), "z": (0.0, 0.0, 1.0)}






















































    # A point given to add_hole_on_face / cut_profile_on_face must LIE on the
    # chosen face. ModelToSketchTransform's out-of-plane component (local[2]) is
    # exactly 0 for an on-face point (verified) and equals the off-face distance
    # otherwise; without this guard the 2D projection silently relocates the
    # feature onto the face. 1 um catches any real mistake by orders of magnitude
    # while absorbing transform round-off.
    _ON_FACE_TOLERANCE_MM = 1e-3

    # where a ray that picks a face at a point starts, above it along the normal
    _PICK_ABOVE_MM = 0.01

    _EDGE_POINT_TOLERANCE_MM = 0.01
    _THREAD_DIAMETER_TOLERANCE_MM = 0.01





    # --- Hole Wizard: SolidWorks' own ISO tables -----------------------------------

    # kind -> (swWzdGeneralHoleTypes_e, fastener type): ISO 273 clearances,
    # counterbores for ISO 4762 socket head cap screws, countersinks for ISO 10642
    # socket countersunk screws, ISO tapped holes.
    _WIZARD_KINDS = {
        "clearance": (SW_WZD_HOLE, SW_ISO_SCREW_CLEARANCES),
        "counterbore": (SW_WZD_COUNTERBORE, SW_ISO_SOCKET_HEAD_CAP),
        "countersink": (SW_WZD_COUNTERSINK, SW_ISO_SOCKET_COUNTERSUNK),
        "tapped": (SW_WZD_TAP, SW_ISO_TAPPED_HOLE),
    }
    _WIZARD_THREADS = ("cosmetic", "modeled")




































    _MAX_FILLET_TRIALS = 200


    # bisection steps for the largest round an edge takes: radius / 2^8, 0.01 mm at R2.5
    _RADIUS_STEPS = 8
    _MAX_RADIUS_SEARCHES = 6


    _VERTEX_TOLERANCE_MM = 0.01












    _CHAMFER_ANGLE_TOLERANCE_DEG = 0.5






    # Feature types that are NOT valid pattern seeds (folders, sketches, reference
    # geometry, and finishing/repeat features). Patterning these is a no-op or
    # nonsensical, so the default-seed walk skips them.
    _NON_SEED_TYPES = {
        "DetailCabinet", "Fillet", "Chamfer", "Shell",
        "LPattern", "CircPattern", "LocalLPattern", "LocalCirPattern",
        "MirrorSolid", "MirrorPattern", "RefPlane", "RefAxis",
        "ProfileFeature", "OriginProfileFeature",
    }










    # A cylinder axis is accepted as a pattern axis only if its centre is within
    # this many mm of the requested (cx, cy) -- avoids silently grabbing a far or
    # unrelated curved face.
    _CYL_AXIS_TOLERANCE_MM = 1.0





    # The default planes that hold each model axis, and each default plane's normal.
    _AXIS_PLANES = {"x": ("front", "top"), "y": ("front", "right"), "z": ("top", "right")}
    _PLANE_NORMALS = {"front": (0.0, 0.0, 1.0), "top": (0.0, 1.0, 0.0), "right": (1.0, 0.0, 0.0)}









    def run_guarded(self, fn, *args, **kwargs):
        """Run a tool; when it fails, delete what it added to the current part.

        Every MCP tool call goes through here, so a refused or failed call leaves
        the part as it was: no stray sketch, which would also count in the
        bounding box. A tool that switched documents is not rolled back.

        A call that had to bring its document to the front gives it back
        afterwards, also when it failed: a person or another session working in
        SolidWorks keeps the window they were in.
        """
        if not self._guard_depth:
            self._previous_active = None
        self._guard_depth += 1
        try:
            self._reattach_if_gone()
            snapshot = self._history_snapshot()
            busy = self._command_in_progress(True)
            try:
                with self._quiet_ui():
                    return fn(*args, **kwargs)
            except SolidWorksError as exc:
                left = self._roll_back(snapshot)
                if left:
                    raise SolidWorksError(f"{exc} Could not remove what the call added: {', '.join(left)}.") from exc
                raise
            except Exception:
                self._roll_back(snapshot)
                raise
            finally:
                self._command_in_progress(busy)
        finally:
            self._guard_depth -= 1
            if not self._guard_depth:
                self._bring_back_previous_active()

    def _bring_back_previous_active(self) -> None:
        """Make the document a call took the front from the active one again,
        when it is still open and not in front already. Best-effort: a failure
        here must not hide what the tool returned or raised."""
        title, self._previous_active = self._previous_active, None
        if title is None or self._sw is None:
            return
        try:
            active = binding.wrap(self._sw.ActiveDoc, self._mod.IModelDoc2)
            if active is not None and active.GetTitle() == title:
                return
            if not any(d.GetTitle() == title for d in self._open_documents()):
                return  # closed during the call
            self._sw.ActivateDoc3(title, False, SW_DONT_REBUILD_ACTIVE_DOC, 0)
        except pythoncom.com_error:
            pass

    # A link into a SolidWorks that is gone (restarted or closed): RPC server
    # unavailable, RPC call failed, object disconnected from its clients
    _GONE_HRESULTS = {-2147023174, -2147023170, -2147417848}

    def _reattach_if_gone(self) -> None:
        """Attach to the running SolidWorks when the one this server held was
        restarted: the old link answers every call with an RPC error. The
        current document went with the old SolidWorks."""
        if self._sw is None:
            return
        try:
            self._sw.CommandInProgress
        except pythoncom.com_error as exc:
            if exc.hresult not in self._GONE_HRESULTS:
                raise
            self._sw = self._model = None
            self.connect()

    @contextlib.contextmanager
    def _quiet_ui(self):
        """Keep SolidWorks' window still while tools work on its documents.

        SOLIDWORKS 2026 SP4.0 crashed at random while the API sketched: an
        access violation in slduiu.dll, in its window message loop, also with
        CommandInProgress set. With the view, the feature tree and new sketch
        entities left undrawn it did not (6 crashes in 7 runs before, none in
        15 calls after). Everything is switched on and redrawn afterwards.
        """
        self._quiet_depth += 1
        try:
            yield
        finally:
            self._quiet_depth -= 1
            if not self._quiet_depth:
                self._wake_all()

    def _quiet(self, model) -> None:
        """Stop `model`'s view, feature tree and sketcher from redrawing, noting
        what was on so _wake_all switches just that back on."""
        view = binding.wrap(model.ActiveView, self._mod.IModelView)
        features = binding.wrap(model.FeatureManager, self._mod.IFeatureManager)
        sketches = binding.wrap(model.SketchManager, self._mod.ISketchManager)
        switched = []
        for target, prop in ((view, "EnableGraphicsUpdate"), (features, "EnableFeatureTree"),
                             (features, "EnableFeatureTreeWindow"), (sketches, "DisplayWhenAdded")):
            if target is not None and getattr(target, prop):
                setattr(target, prop, False)
                switched.append((target, prop))
        if switched:
            self._to_wake.append((model, switched))

    def _wake_all(self) -> None:
        to_wake, self._to_wake = self._to_wake, []
        for model, switched in to_wake:
            try:
                for target, prop in switched:
                    setattr(target, prop, True)
                model.GraphicsRedraw2()
            except pythoncom.com_error:
                pass  # the document was closed during the call: nothing left to show

    def _command_in_progress(self, flag):
        """Set ISldWorks.CommandInProgress; return what it was when this changed
        it, else None, which leaves it alone when passed back. Set, SolidWorks
        stops redrawing between the calls of one command: COM calls ran 100
        times faster (144 edges read in 0.01 s, not 1.5 s; verified). It counts,
        every True needing its own False (verified), so it is only set when it
        is not already, and only that change is undone."""
        if self._sw is None or flag is None:
            return None
        before = bool(self._sw.CommandInProgress)
        if before == bool(flag):
            return None
        self._sw.CommandInProgress = bool(flag)
        return before

    @_reads_only  # before every tool call: reading the history needs no activation
    def _history_snapshot(self):
        """(title, history names) of the current part, or None without one."""
        if self._model is None or int(self._model.GetType()) != SW_DOC_PART:
            return None
        return self._model.GetTitle(), {f.Name for f in self._history()}

    def _roll_back(self, snapshot) -> list:
        if snapshot is None or self._model is None or self._model.GetTitle() != snapshot[0]:
            return []
        return self._remove_features_since(snapshot[1])

    def _remove_features_since(self, before: set) -> list:
        """Delete what the history gained since `before`, newest first; returns
        the names that could not be removed."""
        model = self._require_model()
        extension = binding.wrap(model.Extension, self._mod.IModelDocExtension)
        for feat in reversed([f for f in self._history() if f.Name not in before]):
            model.ClearSelection2(True)
            if feat.Select2(False, 0):
                extension.DeleteSelection2(SW_DELETE_ABSORBED)
        model.ForceRebuild3(False)
        return [f.Name for f in self._history() if f.Name not in before]

    _MIRROR_AXES = {"front": "z", "top": "y", "right": "x"}



    # --- parametric edit ------------------------------------------------------






















    # --- a person's sketches: read, extrude, cut ---------------------------------





    # --- sketch relations: read, break, dimension --------------------------------
    #
    # A person's sketch often holds a shape together with relations (symmetric,
    # collinear, coincident) and one shared dimension. Changing one side of it then
    # means editing what holds the sketch: list the relations, break the ones that
    # tie the sides, and dimension the side that must move -- not stacking cuts to
    # imitate the shape the sketch should have had.

    _POINT_TOLERANCE_MM = 0.01
    _DIMENSION_TEXT_OFFSET_M = 0.002  # the dimension is placed this far off its point
    _DIMENSION_DIRECTIONS = {"x": "horizontal", "y": "vertical", "aligned": "aligned"}








    # swSketchRelationEntityTypes_e: what ISketchRelation.GetEntitiesType reports
    _RELATION_ENTITY_KINDS = {
        0: "unknown", 1: "sub-sketch", 2: "point", 3: "line", 4: "arc", 5: "ellipse",
        6: "parabola", 7: "spline", 8: "hatch", 9: "text", 10: "plane", 11: "cylinder",
        12: "sphere", 13: "surface", 14: "dimension",
    }











    # --- sketch entities: constrain, convert, offset, trim, delete, dimension ----
    #
    # A person's sketch is not just lines: entities carry relations, converted
    # edges follow the body, offsets keep a wall thickness, and a shape is edited
    # by trimming and re-dimensioning it. These tools work on the sketch itself,
    # so the feature tree stays the shape's history rather than a pile of patches.

    _SKETCH_RELATIONS = {
        "coincident": (SW_CONSTRAINT_COINCIDENT, 2, 2),
        "collinear": (SW_CONSTRAINT_COLINEAR, 2, None),
        "parallel": (SW_CONSTRAINT_PARALLEL, 2, 2),
        "perpendicular": (SW_CONSTRAINT_PERPENDICULAR, 2, 2),
        "tangent": (SW_CONSTRAINT_TANGENT, 2, None),
        "concentric": (SW_CONSTRAINT_CONCENTRIC, 2, 2),
        "equal": (SW_CONSTRAINT_EQUAL, 2, None),
        "midpoint": (SW_CONSTRAINT_MIDPOINT, 2, 2),
        "symmetric": (SW_CONSTRAINT_SYMMETRIC, 3, 3),
        "horizontal": (SW_CONSTRAINT_HORIZONTAL, 1, 2),
        "vertical": (SW_CONSTRAINT_VERTICAL, 1, 2),
        "fixed": (SW_CONSTRAINT_FIXED, 1, 1),
        "merge-points": (SW_CONSTRAINT_MERGE_POINTS, 2, 2),
    }

















    # --- history: list, delete and suppress features ---------------------------









    _REFERENCE_TYPES = ("RefPlane", "RefAxis", "RefPoint")




    # --- meshes: slice a reference, compare the part with it ---------------------






    # red, green, blue, ambient, diffuse, specular, shininess, transparency, emission (0..1)
    _DEFAULT_APPEARANCE = (0.8, 0.8, 0.8, 1.0, 1.0, 0.5, 0.4, 0.0, 0.0)













    # --- measurement ----------------------------------------------------------









    _CURVE_TYPES = {3001: "line", 3002: "circle"}  # ICurve.Identity






    # --- bodies: separate, combined, split -------------------------------------------

    _BODY_OPERATIONS = {"add": 15903, "subtract": 15902, "common": 15901}  # swBodyOperationType_e














    # --- 3D printing --------------------------------------------------------------

    _MAX_WALL_SAMPLES = 100_000  # rays per check; beyond that the samples spread out







    _EDGE_PROBE_MM = 0.4      # how far below an edge its support must be: two layers
    _EDGE_SAMPLE_MM = 0.5     # spacing of the probes along an edge
    _EDGE_MIN_STRETCH_MM = 1.0  # shorter loose bits a slicer bridges: on curved parts they were noise





    _WALL_BATCH_RAYS = 2000   # rays per call to SolidWorks
    _WALL_TIME_S = 60.0       # a call may take 120 s: 24064 rays on a small cap took 151



    # --- output ---------------------------------------------------------------

    _MESH_EXPORT_FORMATS = {"stl", "3mf"}












    # --- assemblies -----------------------------------------------------------
    #
    # Everything below drives an ASSEMBLY document (M6). Three API facts were
    # cracked empirically against this build and the code depends on all three:
    #
    # 1. AddComponent5 returns None unless the part is already LOADED, so each
    #    component is opened silently first and the assembly re-activated.
    # 2. AddComponent5's X/Y/Z do NOT place the part's origin: it drops the
    #    component with its bounding-box CENTRE at that point. Positioning
    #    therefore always goes through the component transform, which is written
    #    and then read back and compared.
    # 3. IMathTransform.ArrayData holds the rotation COLUMN-major (data[0:3] is
    #    the first column, not the first row) -- the transpose of the obvious
    #    reading, verified by rotating a component 90 deg and checking its box.
    #
    # A component's own faces come back in COMPONENT-local coordinates even when
    # the component is rotated, so a face selector like '-x' always means "the
    # part's own -X face", independent of how it is turned in the assembly.






    # --- component placement (pure maths, unit-tested) ------------------------






    # Read-back tolerances for a written transform. SolidWorks stores the matrix
    # as doubles and hands it back unchanged, so anything above round-off means
    # the write did NOT take (a fixed component, or a mate already driving it).
    _TRANSFORM_TOLERANCE_MM = 1e-6
    _ROTATION_TOLERANCE = 1e-9


    # --- components -----------------------------------------------------------


























    # --- faces inside a component --------------------------------------------







    _ON_COMPONENT_FACE_MM = 0.01



    # --- mates ----------------------------------------------------------------

    # A mate that builds but resolves to the wrong side is a silent geometry
    # error, so every mate is measured back from the geometry afterwards: the
    # perpendicular distance between the two mated planes (coincident/distance),
    # the angle between their normals (parallel/perpendicular/angle), or how far
    # apart two cylinders' axes lie (concentric).
    _MATE_DISTANCE_TOLERANCE_MM = 1e-3
    _MATE_ANGLE_TOLERANCE_DEG = 0.01
    _MATE_EXPECTED_ANGLE_DEG = {"parallel": 0.0, "perpendicular": 90.0}











    # --- interference ---------------------------------------------------------














    # --- shared helpers, implemented in selection / body_kit / feature_kit ---
    _planar_faces_facing = selection._planar_faces_facing
    _pick_planar_face = selection._pick_planar_face
    _body_faces = selection._body_faces
    _planar_face_by_normal = selection._planar_face_by_normal
    _select_face_through = selection._select_face_through
    _off_face_mm = selection._off_face_mm
    _parse_direction = selection._parse_direction
    _parse_face_selector = selection._parse_face_selector
    _edge_parallel_to = selection._edge_parallel_to
    _select_edges = selection._select_edges
    _select_feature_edges = selection._select_feature_edges
    _select_outline = selection._select_outline
    _select_planar_face = selection._select_planar_face
    _face_index = staticmethod(selection._face_index)
    _parse_edge_indices = staticmethod(selection._parse_edge_indices)
    _plane_point_size = staticmethod(selection._plane_point_size)
    _part_bodies = body_kit._part_bodies
    _body_box = body_kit._body_box
    _body_overlap = body_kit._body_overlap
    _overlap_of_copies = body_kit._overlap_of_copies
    _component_box = body_kit._component_box
    _part_box = body_kit._part_box
    _solid_bodies = body_kit._solid_bodies
    _body_volume = staticmethod(body_kit._body_volume)
    _joined_box = staticmethod(body_kit._joined_box)
    _extreme_point = staticmethod(body_kit._extreme_point)
    _finish_feature = feature_kit._finish_feature
    _extrude_sketch = feature_kit._extrude_sketch
    _loft_section = feature_kit._loft_section
    _origin_point = feature_kit._origin_point
    _open_sketch_definer = feature_kit._open_sketch_definer
    _define_sketch = feature_kit._define_sketch
    _fix_sketch = feature_kit._fix_sketch
    _sketch_closed_polygon = feature_kit._sketch_closed_polygon
    _profile_corners = feature_kit._profile_corners
    _draw_defined_polygon = feature_kit._draw_defined_polygon
    _round_corners = feature_kit._round_corners
    _radius_dimensions = feature_kit._radius_dimensions
    _arc_count = feature_kit._arc_count
    _open_face_sketch = feature_kit._open_face_sketch
    _sketch_coords = feature_kit._sketch_coords
    _plane_points_uv = feature_kit._plane_points_uv
    _model_to_sketch_uv = feature_kit._model_to_sketch_uv
    _open_sketch_on_face = feature_kit._open_sketch_on_face
    _open_sketch_on_face_of = feature_kit._open_sketch_on_face_of
    _sketch_circle_on_face = feature_kit._sketch_circle_on_face
    _define_from_edges = feature_kit._define_from_edges
    _sketch_polygon_on_face = feature_kit._sketch_polygon_on_face
    _with_depth = staticmethod(feature_kit._with_depth)
    _clean_polygon = staticmethod(feature_kit._clean_polygon)
    _loft_start = staticmethod(feature_kit._loft_start)
    _check_draft = staticmethod(feature_kit._check_draft)
    _turned_points = staticmethod(feature_kit._turned_points)
    _corner_groups = staticmethod(feature_kit._corner_groups)
    _check_corner_radii = staticmethod(feature_kit._check_corner_radii)
    _round_polyline = staticmethod(feature_kit._round_polyline)
    _draw_polyline = staticmethod(feature_kit._draw_polyline)
    _draw_circle = staticmethod(feature_kit._draw_circle)
    _draw_centerline = staticmethod(feature_kit._draw_centerline)
    _require_path_starts_along_x = staticmethod(feature_kit._require_path_starts_along_x)
    _rib_material_reversed = staticmethod(feature_kit._rib_material_reversed)
    _parse_thread_size = staticmethod(feature_kit._parse_thread_size)
    _thread_minor_diameter = staticmethod(feature_kit._thread_minor_diameter)
    _wizard_values = staticmethod(feature_kit._wizard_values)

    # --- domain operations, implemented in parts / documents / assemblies ---
    # They are plain functions taking the session as their first argument;
    # assigning them here keeps every existing method call and signature.

    # documents/open
    _open_documents = documents.open._open_documents
    _document_entry = documents.open._document_entry
    list_documents = documents.open.list_documents
    activate_document = documents.open.activate_document
    _close_active_document = documents.open._close_active_document
    open_part = documents.open.open_part
    _native_or_neutral = documents.open._native_or_neutral
    _import_document = documents.open._import_document
    _close_new_documents = documents.open._close_new_documents
    _load_file = staticmethod(documents.open._load_file)
    open_assembly = documents.open.open_assembly

    # documents/save
    _write_via_saveas3 = documents.save._write_via_saveas3
    save_part = documents.save.save_part
    save_assembly = documents.save.save_assembly

    # documents/close
    close_part = documents.close.close_part

    # documents/exchange
    _apply_stl_resolution = documents.exchange._apply_stl_resolution
    _restore_stl_resolution = documents.exchange._restore_stl_resolution
    export = documents.exchange.export
    _write_stl_per_component = documents.exchange._write_stl_per_component

    # parts/imported
    break_import_links = parts.imported.break_import_links
    _featureworks = parts.imported._featureworks
    _recognition_mask = classmethod(parts.imported._recognition_mask)
    _select_faces_for_recognition = parts.imported._select_faces_for_recognition
    recognize_features = parts.imported.recognize_features

    # parts/create
    new_part = parts.create.new_part
    add_box = parts.create.add_box
    add_extruded_profile = parts.create.add_extruded_profile
    add_extruded_spline = parts.create.add_extruded_spline
    add_disc = parts.create.add_disc
    add_cylinder = parts.create.add_cylinder
    add_cone = parts.create.add_cone
    add_revolved_profile = parts.create.add_revolved_profile
    _revolve_axis = staticmethod(parts.create._revolve_axis)
    _offset_from_line = staticmethod(parts.create._offset_from_line)
    _draw_path_on_front = parts.create._draw_path_on_front
    add_swept_pipe = parts.create.add_swept_pipe
    _draw_spline_path_3d = parts.create._draw_spline_path_3d
    _draw_spline_path_on_front = parts.create._draw_spline_path_on_front
    add_swept_profile = parts.create.add_swept_profile
    add_lofted_solid = parts.create.add_lofted_solid
    loft_sketches = parts.create.loft_sketches
    _loft_pick_point = parts.create._loft_pick_point

    # parts/planes
    _first_ref_plane = parts.planes._first_ref_plane
    _default_plane = parts.planes._default_plane
    _lies_along = staticmethod(parts.planes._lies_along)
    _plane_transform = parts.planes._plane_transform
    add_extruded_profile_on_plane = parts.planes.add_extruded_profile_on_plane
    _named_plane = parts.planes._named_plane
    _plane_at = parts.planes._plane_at
    add_plane = parts.planes.add_plane
    _turned_plane = parts.planes._turned_plane
    _turned_normal = staticmethod(parts.planes._turned_normal)
    _model_axis = parts.planes._model_axis

    # parts/holes
    add_rib = parts.holes.add_rib
    _cut_circle_on_z = parts.holes._cut_circle_on_z
    add_hole = parts.holes.add_hole
    add_counterbore_hole = parts.holes.add_counterbore_hole
    _circular_edges_at = parts.holes._circular_edges_at
    add_thread = parts.holes.add_thread
    _coarse_thread_size = parts.holes._coarse_thread_size
    _through_length = parts.holes._through_length
    _pin_wizard_position = parts.holes._pin_wizard_position
    _wizard_hole_info = parts.holes._wizard_hole_info
    add_hole_wizard = parts.holes.add_hole_wizard
    add_hole_on_face = parts.holes.add_hole_on_face
    add_boss_on_face = parts.holes.add_boss_on_face
    add_extruded_profile_on_face = parts.holes.add_extruded_profile_on_face
    _require_installed_font = staticmethod(parts.holes._require_installed_font)
    add_text_on_face = parts.holes.add_text_on_face

    # parts/cut
    cut_profile = parts.cut.cut_profile
    cut_profile_on_face = parts.cut.cut_profile_on_face
    cut_offset_pocket = parts.cut.cut_offset_pocket
    _offset_outline = parts.cut._offset_outline
    _rename_first_dimension = parts.cut._rename_first_dimension
    cut_profile_through_plane = parts.cut.cut_profile_through_plane
    _define_slot = parts.cut._define_slot
    _sketch_slot = parts.cut._sketch_slot
    add_extruded_slot = parts.cut.add_extruded_slot
    cut_slot = parts.cut.cut_slot

    # parts/features
    add_fillet = parts.features.add_fillet
    _uniform_fillet = parts.features._uniform_fillet
    _selected_objects = parts.features._selected_objects
    _deselect_short_edges = parts.features._deselect_short_edges
    _fillet_refusal = parts.features._fillet_refusal
    _largest_rounds = parts.features._largest_rounds
    _variable_fillet = parts.features._variable_fillet
    _vertex_mm = parts.features._vertex_mm
    _selected_edge_ends = parts.features._selected_edge_ends
    _vertex_radii = classmethod(parts.features._vertex_radii)
    _vertex_radius_dimension = staticmethod(parts.features._vertex_radius_dimension)
    _check_vertex_radii = parts.features._check_vertex_radii
    add_full_round = parts.features.add_full_round
    _side_faces = parts.features._side_faces
    _plane_point_mm = parts.features._plane_point_mm
    _full_round_sides = staticmethod(parts.features._full_round_sides)
    add_chamfer = parts.features.add_chamfer
    _insert_chamfer = parts.features._insert_chamfer
    _tilt_deg = parts.features._tilt_deg
    add_shell = parts.features.add_shell
    _open_faces = parts.features._open_faces
    _first_edge_along = parts.features._first_edge_along
    add_linear_pattern = parts.features.add_linear_pattern
    _cylindrical_face_near = parts.features._cylindrical_face_near
    add_circular_pattern = parts.features.add_circular_pattern
    add_mirror = parts.features.add_mirror
    _mirror_problem = staticmethod(parts.features._mirror_problem)

    # parts/history
    _iter_features = parts.history._iter_features
    _profile_feature_names = parts.history._profile_feature_names
    _sub_features = parts.history._sub_features
    _under_defined_sketches = parts.history._under_defined_sketches
    _ref_planes = parts.history._ref_planes
    _last_ref_plane = parts.history._last_ref_plane
    _first_dimension_name = parts.history._first_dimension_name
    _last_feature_name = parts.history._last_feature_name
    _history = parts.history._history
    _history_feature = parts.history._history_feature
    _is_suppressed = staticmethod(parts.history._is_suppressed)
    list_features = parts.history.list_features
    delete_feature = parts.history.delete_feature
    _goes_along = parts.history._goes_along
    suppress_feature = parts.history.suppress_feature
    reorder_feature = parts.history.reorder_feature
    _later_parents = parts.history._later_parents
    _reference_chain = parts.history._reference_chain
    _restore_order = parts.history._restore_order
    rebuild = parts.history.rebuild

    # parts/params
    set_dimension = parts.params.set_dimension
    _write_dimension = parts.params._write_dimension
    _joint_angle = parts.params._joint_angle
    _why_not_taken = parts.params._why_not_taken
    _coordinate_of = parts.params._coordinate_of
    _dimension = parts.params._dimension
    _dimension_unit = staticmethod(parts.params._dimension_unit)
    set_equation = parts.params.set_equation
    set_equations = parts.params.set_equations
    list_equations = parts.params.list_equations
    _equation_entries = parts.params._equation_entries
    delete_equation = parts.params.delete_equation
    _equation_mgr = parts.params._equation_mgr
    _equation_index = parts.params._equation_index
    _equation_lhs = staticmethod(parts.params._equation_lhs)
    _equation_names = staticmethod(parts.params._equation_names)
    _same_equation = staticmethod(parts.params._same_equation)
    _error_entry = staticmethod(parts.params._error_entry)
    _failing_features = parts.params._failing_features
    list_dimensions = parts.params.list_dimensions
    _dimension_entries = parts.params._dimension_entries

    # parts/sketch
    add_sketch = parts.sketch.add_sketch
    _draw_chain = staticmethod(parts.sketch._draw_chain)
    _chain_sketch_points = parts.sketch._chain_sketch_points
    _plane_frame = parts.sketch._plane_frame
    _sketch_by_name = parts.sketch._sketch_by_name
    read_sketch = parts.sketch.read_sketch
    _segment_entry = parts.sketch._segment_entry
    _to_model_mm = parts.sketch._to_model_mm
    _sketch_transforms = parts.sketch._sketch_transforms
    _sketch_points_model = parts.sketch._sketch_points_model
    _sketch_point_at = parts.sketch._sketch_point_at
    _sketch_point_by_id = parts.sketch._sketch_point_by_id
    _sketch_segment_entries = parts.sketch._sketch_segment_entries
    _sketch_segments_model = parts.sketch._sketch_segments_model
    _segment_index = staticmethod(parts.sketch._segment_index)
    _relation_entities = parts.sketch._relation_entities
    _relation_entity = parts.sketch._relation_entity
    _relation_dimension = parts.sketch._relation_dimension
    _relation_entry = parts.sketch._relation_entry
    list_sketch_relations = parts.sketch.list_sketch_relations
    _editing_sketch = parts.sketch._editing_sketch
    delete_sketch_relations = parts.sketch.delete_sketch_relations
    _relation_indices = staticmethod(parts.sketch._relation_indices)
    _delete_dimension_relation = parts.sketch._delete_dimension_relation
    add_sketch_dimension = parts.sketch.add_sketch_dimension
    _sketch_entity = parts.sketch._sketch_entity
    _segment_indices = staticmethod(parts.sketch._segment_indices)
    _entity_array = staticmethod(parts.sketch._entity_array)
    _relation_kind = classmethod(parts.sketch._relation_kind)
    add_sketch_relation = parts.sketch.add_sketch_relation
    convert_sketch_entities = parts.sketch.convert_sketch_entities
    offset_sketch_entities = parts.sketch.offset_sketch_entities
    trim_sketch_entities = parts.sketch.trim_sketch_entities
    delete_sketch_entities = parts.sketch.delete_sketch_entities
    _sketch_line_midpoint_uv = parts.sketch._sketch_line_midpoint_uv
    add_sketch_entity_dimension = parts.sketch.add_sketch_entity_dimension
    extrude_sketch = parts.sketch.extrude_sketch
    _face_ahead = parts.sketch._face_ahead
    _part_face_at = parts.sketch._part_face_at
    cut_sketch = parts.sketch.cut_sketch
    _select_person_sketch = parts.sketch._select_person_sketch

    # parts/bodies
    list_bodies = parts.bodies.list_bodies
    _same_path = staticmethod(parts.bodies._same_path)
    insert_part = parts.bodies.insert_part
    combine_bodies = parts.bodies.combine_bodies
    _delete_keep_bodies = parts.bodies._delete_keep_bodies
    delete_bodies = parts.bodies.delete_bodies
    keep_bodies = parts.bodies.keep_bodies
    split_body = parts.bodies.split_body

    # parts/inspect
    _loop_entry = staticmethod(parts.inspect._loop_entry)
    slice_mesh = parts.inspect.slice_mesh
    _part_triangles = parts.inspect._part_triangles
    compare_with_mesh = parts.inspect.compare_with_mesh
    get_mass_properties = parts.inspect.get_mass_properties
    _bounding_box = parts.inspect._bounding_box
    get_bounding_box = parts.inspect.get_bounding_box
    _axis_of = parts.inspect._axis_of
    list_faces = parts.inspect.list_faces
    _face_entry = parts.inspect._face_entry
    _cylinder_entry = staticmethod(parts.inspect._cylinder_entry)
    list_edges = parts.inspect.list_edges
    _edge_entry = parts.inspect._edge_entry
    _persist_refs = parts.inspect._persist_refs
    _face_edges = parts.inspect._face_edges
    _feature_edges = parts.inspect._feature_edges
    _box_corners = staticmethod(parts.inspect._box_corners)
    check_printability = parts.inspect.check_printability
    _face_triangles = staticmethod(parts.inspect._face_triangles)
    _triangle_area = staticmethod(parts.inspect._triangle_area)
    _overhangs = parts.inspect._overhangs
    _islands = staticmethod(parts.inspect._islands)
    _lower_edges = staticmethod(parts.inspect._lower_edges)
    _unsupported_edges = parts.inspect._unsupported_edges
    _stretches = parts.inspect._stretches
    _triangle_samples = staticmethod(parts.inspect._triangle_samples)
    _wall_samples = classmethod(parts.inspect._wall_samples)
    _thin_walls = parts.inspect._thin_walls
    _ray_hits = parts.inspect._ray_hits
    screenshot = parts.inspect.screenshot
    _take_screenshot = parts.inspect._take_screenshot
    _view_rotation = staticmethod(parts.inspect._view_rotation)
    _box_along_screen = staticmethod(parts.inspect._box_along_screen)
    _isometric_view_name = parts.inspect._isometric_view_name
    _standard_view_like = staticmethod(parts.inspect._standard_view_like)

    # parts/appearance
    set_appearance = parts.appearance.set_appearance
    _appearance_values = staticmethod(parts.appearance._appearance_values)
    _doubles = staticmethod(parts.appearance._doubles)
    set_material = parts.appearance.set_material
    _material_name = staticmethod(parts.appearance._material_name)
    _same_name = staticmethod(parts.appearance._same_name)
    _english_material_ids = staticmethod(parts.appearance._english_material_ids)
    _materials_by_id = staticmethod(parts.appearance._materials_by_id)
    _localized_material = classmethod(parts.appearance._localized_material)
    _local_materials = parts.appearance._local_materials
    _assign_own_material = parts.appearance._assign_own_material
    _material_xml = staticmethod(parts.appearance._material_xml)

    # assemblies/create
    new_assembly = assemblies.create.new_assembly

    # assemblies/components
    _rotation_columns = staticmethod(assemblies.components._rotation_columns)
    _euler_from_columns = staticmethod(assemblies.components._euler_from_columns)
    _make_transform = assemblies.components._make_transform
    _transform_data = assemblies.components._transform_data
    _placement = assemblies.components._placement
    _apply_transform = assemblies.components._apply_transform
    _component_dispatches = assemblies.components._component_dispatches
    _components = assemblies.components._components
    _component_by_name = assemblies.components._component_by_name
    _nested_components = assemblies.components._nested_components
    _part_components = assemblies.components._part_components
    _solid_parts = assemblies.components._solid_parts
    _frame = assemblies.components._frame
    _component_entry = assemblies.components._component_entry
    replace_component = assemblies.components.replace_component
    _fix_component = assemblies.components._fix_component
    insert_component = assemblies.components.insert_component
    list_components = assemblies.components.list_components
    delete_component = assemblies.components.delete_component
    rename_component = assemblies.components.rename_component
    rename_component_file = assemblies.components.rename_component_file
    rename_component_files = assemblies.components.rename_component_files
    set_component_transform = assemblies.components.set_component_transform

    # assemblies/mates
    _mate_entry = assemblies.mates._mate_entry
    _mate_trouble = assemblies.mates._mate_trouble
    _refuse_broken_mates = assemblies.mates._refuse_broken_mates
    _mate_by_name = assemblies.mates._mate_by_name
    delete_mate = assemblies.mates.delete_mate
    suppress_mate = assemblies.mates.suppress_mate
    _component_faces = assemblies.mates._component_faces
    _face_order = assemblies.mates._face_order
    _part_frame_in = assemblies.mates._part_frame_in
    _relative_frame = staticmethod(assemblies.mates._relative_frame)
    _component_face = assemblies.mates._component_face
    _point_selector = staticmethod(assemblies.mates._point_selector)
    _component_face_at = assemblies.mates._component_face_at
    _face_plane_in_assembly = assemblies.mates._face_plane_in_assembly
    _measure_mate = assemblies.mates._measure_mate
    _axis_in_assembly = assemblies.mates._axis_in_assembly
    _axes_apart = assemblies.mates._axes_apart
    _check_mate_faces = assemblies.mates._check_mate_faces
    _mates = assemblies.mates._mates
    _undo_mate = assemblies.mates._undo_mate
    _transform_from_data = assemblies.mates._transform_from_data
    _mate_problem = assemblies.mates._mate_problem
    _mate_dimension = assemblies.mates._mate_dimension
    add_mate = assemblies.mates.add_mate

    # assemblies/inspect
    check_interference = assemblies.inspect.check_interference
    measure_distance = assemblies.inspect.measure_distance
    _axis_line = staticmethod(assemblies.inspect._axis_line)
    _distance_to_line = assemblies.inspect._distance_to_line
    _distance_between = assemblies.inspect._distance_between
    _measured_apart = assemblies.inspect._measured_apart
    _distance_to_point = assemblies.inspect._distance_to_point
    _on_material_side = assemblies.inspect._on_material_side
    check_motion = assemblies.inspect.check_motion
    _moved = assemblies.inspect._moved
    swept_region = assemblies.inspect.swept_region
    _placement_into = assemblies.inspect._placement_into
    get_assembly_bounding_box = assemblies.inspect.get_assembly_bounding_box

    # assemblies/convert
    _assembly_component_paths = assemblies.convert._assembly_component_paths
    save_assembly_as_part = assemblies.convert.save_assembly_as_part

    # drawings/create
    make_drawing = drawings.create.make_drawing

    # body_kit
    _solid_body = body_kit._solid_body
