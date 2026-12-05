"""MCP server exposing SolidWorks part-modelling tools over stdio.

All tools delegate to a single SolidWorksSession that runs on one dedicated COM
thread (ComWorker). Failures are returned as {"ok": false, "error": "..."} so
the agent can read and react to them in the build -> measure -> correct loop,
rather than getting an opaque stack trace.

The tool functions themselves live in the domain modules under parts/,
documents/, assemblies/ and drawings/; this module only creates the FastMCP
app, mounts the registry and runs it.
"""

import argparse
import sys
from importlib import resources

from mcp.server.fastmcp import FastMCP

from . import registry, runtime
from .selftest import main as run_selftest

INSTRUCTIONS = """\
Builds, measures and verifies parametric parts and assemblies in the user's running SolidWorks.

Conventions
- Millimetres and degrees. New geometry starts on the Front plane (XY) and extrudes along +Z from z = 0. add_box spans x 0..w, y 0..h; add_disc is centred on the origin; revolves turn about Y.
- Faces are picked by direction: '+z', '-x', ... *_on_face tools take 3D points on the face and use the face facing that way through them (the top, a pocket floor, a step); '+z:outer' / '+z:inner' force the outermost / innermost one. Other tools use the outermost face.
- Every sketch is fully defined. Tools return `dimensions` ({role: 'width@Sketch1', ...}): change one with set_dimension, or drive several from a global variable via set_equation.
- Other orientations: add_plane (an offset, or turned about x/y/z) and build on it with add_extruded_profile_on_plane or cut_profile_through_plane.
- In a part a person drew, their sketches and planes work by name: read_sketch, extrude_sketch, cut_sketch; plane='Plane1' in add_mirror and cut_profile_through_plane.
- A shared dimension or a symmetric/collinear relation tying two sides of a sketch: list_sketch_relations, delete what ties them with delete_sketch_relations, then add_sketch_dimension the side that must differ; never stack a cut to imitate the shape.
- A sketch's entities can be edited too: add_sketch_relation (put a relation back), convert_sketch_entities, offset_sketch_entities, trim_sketch_entities, delete_sketch_entities, and add_sketch_entity_dimension (radius/diameter/angle).
- A STEP/IGES import arrives linked to its source (3D Interconnect): break_import_links makes it a plain body, then recognize_features (FeatureWorks) builds a native feature tree. Recognized sketches are often still under-defined: finish them with the sketch tools.
- Flowing outlines (an S-bend, a hub running into a beam): add_sketch with lines, tangent arcs and splines, then extrude_sketch / cut_sketch.
- A joint: concentric mate (cylinders by list_faces index, '#5') + coincident + angle mate; the angle mate's dimension turns it (set_dimension, check_motion).

Design intent
- Plan the feature tree before the first call and show it to the user: base sketch, main shape (extrude, revolve or loft), shell, openings, bosses and details, fillets last (fillets that shape the body before the shell).
- To change a shape, change what makes it: set_dimension, set_equation, or the sketch (read_sketch). Do not stack bodies and cuts at the end of the tree to imitate a new shape: every call succeeds, and the part ends up with slivers, slots and fins. Rebuild the part when its source cannot change safely.
- Details that must meet a surface (bosses, ribs, walls) extrude up to it (extrude_sketch up_to='next'), not a fixed depth, so they follow later changes.
- When an operation is missing or refused (a reorder that will not move), stop and tell the user; do not approximate it with other tools.

Work in small verified steps
- Every modelling call returns volume, mass and bounding box: check them against your own hand calculation after each step, and fix the first mismatch before adding more. Where a hand calculation cannot judge the shape, measure it: slice_mesh on an export, check_printability, check_interference, a screenshot.
- Look before selecting by index: list_faces / list_edges; screenshot to see the shape.
- Undo a wrong step with delete_feature; list_features shows the history, also of a part opened from disk.
- {ok: false, error} means the tool refused or SolidWorks failed; the error names the cause, and the part is left as it was.

Pitfalls
- Walls shared by successive polygon cuts must use identical points: sections a few micrometres apart leave sliver faces and the next cut fails.
- Round polygon corners with corner_radii_mm (real sketch fillets; equal radii share one dimension). Other curves: revolves, splines, slots and holes.
- add_mirror needs its plane where the copies land in material: add_box spans x 0..w, so mirror about offset_mm = w / 2, not x = 0.
- SolidWorks' memory grows in long sessions: on a low-memory warning, save and restart SolidWorks (never during a run).

Read the resource solidworks://guide for the full guide: recipes (holes, ribs, threads, patterns, assemblies), 3D printing, and reverse-engineering a part from a mesh.
"""

mcp = FastMCP("solidworks-mcp", instructions=INSTRUCTIONS)


@mcp.resource("solidworks://guide", name="guide", mime_type="text/markdown",
              description="Modelling guide: conventions, verification, recipes, 3D printing, "
                          "reverse-engineering from a mesh, limits.")
def guide() -> str:
    return resources.files("solidworks_mcp").joinpath("guide.md").read_text(encoding="utf-8")


if sys.platform == "win32":
    import pythoncom

    from .com_worker import ComWorker
    from .session import SolidWorksSession

    runtime.configure(ComWorker(), SolidWorksSession(), pythoncom.com_error)
else:
    runtime.configure(None, runtime._NoSolidWorks(), ())

registry.mount(mcp)
# The tool functions used to live here; keep them importable from this module.
globals().update(registry.namespace())

_COMPAT = {
    "_worker", "_session", "_COM_ERROR", "_call", "_call_without_solidworks",
    "_failure", "_NoSolidWorks",
}


def __getattr__(name):
    """Expose the runtime names that used to be defined in this module."""
    if name in _COMPAT:
        return getattr(runtime, name)
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")


def main() -> None:
    """Entry point: run the MCP server over stdio, or the selftest with --selftest."""
    parser = argparse.ArgumentParser(prog="solidworks-mcp", description="MCP server for a running SolidWorks.")
    parser.add_argument("--selftest", action="store_true",
                        help="check this machine's SolidWorks with a few small parts, print a report and exit")
    selftest = parser.parse_args().selftest
    try:
        if not selftest:
            mcp.run()
        elif runtime.worker is None:
            sys.exit(run_selftest(runtime.session))
        else:
            sys.exit(runtime.worker.submit(lambda: run_selftest(runtime.session)).result())
    finally:
        if runtime.worker is not None:
            runtime.worker.shutdown()


if __name__ == "__main__":
    main()
