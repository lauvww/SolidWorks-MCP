# Architecture

The server is one MCP process with one COM thread and one `SolidWorksSession`.
Tools are grouped by domain; the session keeps the state, and each domain module
implements the operations for that part of the SolidWorks API.

## Layers

```
                       server.py
          FastMCP app, INSTRUCTIONS, guide, main()
                    |               |
                    v               v
               registry.py      runtime.py
        @tool collector      worker + session + call()
                    |               |
                    v               v
   +--------------------------------------------------+
   |  documents/   parts/   assemblies/   drawings/   |   MCP tools
   +--------------------------------------------------+   and operations
                    |
                    v
   selection.py   body_kit.py   feature_kit.py          shared helpers
                    |
                    v
   binding.py  com_worker.py  constants.py  units.py    COM + primitives
   errors.py   mesh_tools.py  region_tools.py
   sketch_constraints.py  free_sketch.py
```

`session.py` holds the connection, the current document, `run_guarded`, the
quiet/active-document handling and the history snapshot. Every session method
that belongs to a domain is a one-line delegate to the module function, which
takes the session as its first argument:

```python
# session.py
add_box = parts.create.add_box
```

The module function is `def add_box(s, width_mm, ...)`: the same body that used
to be a method, with `self.` written as `s.`. Calls between operations keep
going through `s.<method>`, so the delegate is the only entry point and no
domain module needs to import another.

## Module responsibilities

| Module | Responsibility |
| --- | --- |
| `server.py` | FastMCP instance, `INSTRUCTIONS`, `solidworks://guide`, runtime setup, `main()`. No tools. |
| `registry.py` | `@tool(domain=...)` records a function unchanged; `mount(mcp)` registers all tools. |
| `runtime.py` | One worker/session, `_call`, `_call_without_solidworks`, `_failure`, `_NoSolidWorks`, `_reads_only`. |
| `selection.py` | Face, edge and point selectors (`+z`, `+z:inner`, `#5`, `@x,y,z`, edge indices). |
| `body_kit.py` | Solid bodies, volumes, boxes, overlaps, assembly component boxes. |
| `feature_kit.py` | Shared sketch/feature tail: draw, define, round, extrude, finish, face sketches. |
| `documents/` | Open/import, save, export, close. |
| `parts/` | Part creation, planes, sketches, cuts, holes, features, bodies, imported bodies, history, parameters, inspection, appearance. |
| `assemblies/` | Create, components, mates, measurement, convert to part. |
| `drawings/` | `make_drawing`. |

The tool files under `documents/`, `parts/`, `assemblies/` and `drawings/`
contain both the MCP tool function (`@tool`, `async def`, unchanged docstring)
and the session operations for that domain.

## Dependency rules

- `documents/`, `parts/`, `assemblies/` and `drawings/` depend only on the
  shared modules (`selection`, `body_kit`, `feature_kit`, constants, units,
  errors, binding). They do not import one another.
- `parts` never imports `assemblies`; `documents` never imports `parts`.
- `session.py` imports the domain packages to bind the delegates. No domain
  module imports `session`, so there is no cycle.
- `com_worker`, `binding` and the domain modules tolerate a machine without
  pywin32 at import time. Off Windows the server still starts and lists all
  tools; calls fail with the readable "only works on Windows" error.

## Adding a tool

1. Add the tool function to the module for its domain, e.g.
   `parts/holes.py`:

   ```python
   @tool(domain="parts.holes")
   async def add_dowel(...) -> dict:
       """... the agent-facing description ..."""
       return await _call(_session.add_dowel, ...)
   ```

2. Add the operation to the same module as `def add_dowel(s, ...)` (or to the
   module that owns the shared mechanism), and keep a one-line delegate in
   `session.py`:

   ```python
   add_dowel = parts.holes.add_dowel
   ```

3. Add tests. `registry.load()` imports the module, so no list needs editing.
   The tool name, parameters and docstring are the MCP contract; do not wrap
   the function in another decorator that changes its signature.

## Invariants

- All COM work stays on the one `ComWorker` STA thread.
- Every tool call runs through `SolidWorksSession.run_guarded`, which rolls
  back features added by a failed call where that is possible.
- Read-only tools carry `@_reads_only`, so they do not make their document the
  active one.
- The MCP tool surface is a contract: 103 tools with fixed names, parameters
  and docstrings. The registry returns each function unchanged so FastMCP reads
  the original signature.
