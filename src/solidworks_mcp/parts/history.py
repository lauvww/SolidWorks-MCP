"""Feature history: list, delete, suppress, reorder, rebuild."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session


@tool(domain="parts.history")
async def list_features() -> dict:
    """List the current part's modelling history in tree order: name, type, suppressed.

    For a part opened from disk, or to find the step to undo. Flags features
    that fail to rebuild and names sketches that are not fully defined.
    """
    return await _call(_session.list_features)


@tool(domain="parts.history")
async def delete_feature(name: str, with_children: bool = False, with_equations: bool = False,
                         dry_run: bool = False) -> dict:
    """Delete a feature (a list_features name) with its sketch, then rebuild and remeasure.

    The way to undo a step. Refuses when other features are built on it and
    names them, and what is built on those; with_children=True deletes them
    all. dry_run=True only lists what would go (would_delete). Equations that
    named its dimensions break and come back as broken_equations;
    with_equations=True deletes them (global variables stay).
    """
    return await _call(_session.delete_feature, name, with_children, with_equations, dry_run)


@tool(domain="parts.history")
async def suppress_feature(name: str, suppress: bool = True) -> dict:
    """Suppress a feature, or bring it back with suppress=False; rebuild and remeasure.

    Keeps the feature and its dimensions, unlike delete_feature, so it suits
    trying a variant. Features that depend on it follow both ways.
    """
    return await _call(_session.suppress_feature, name, suppress)


@tool(domain="parts.history")
async def reorder_feature(name: str, before: str) -> dict:
    """Move a feature (a list_features name), with its sketch, to just before another one; rebuild and remeasure.

    For a boss added last that filled holes cut earlier: build it at the end
    as usual, then move it before the first of those cuts, and they cut
    through it again. Reference planes and axes it is built on move along
    (moved_along); refused, the part as it was, when it is built on another
    feature at or after that place. Returns the new order (features) and the
    features that fail to rebuild (failing_features).
    """
    return await _call(_session.reorder_feature, name, before)


@tool(domain="parts.history")
async def rebuild(top_only: bool = False) -> dict:
    """Force a rebuild of the current part or assembly and report whether it rebuilt without errors.

    In an assembly, mate_errors names each mate SolidWorks flags, and each
    mate that lost a face or edge it used (it rebuilds fine, but holds nothing).
    """
    return await _call(_session.rebuild, top_only)
