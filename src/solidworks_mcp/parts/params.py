"""Dimensions and equations."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session


@tool(domain="parts.params")
async def set_dimension(dimension_name: str, value_mm: float) -> dict:
    """Set a named driving dimension (e.g. 'D1@BlockExtrude') in mm, rebuild, and remeasure.

    This is the parametric edit at the heart of the correction loop. The result's
    broken_features names the features that fail since the change (a later cut
    now off the part, a split whose bodies moved): fix or undo them first. Every
    modelling tool returns its dimensions by role in `dimensions`. An angle (a
    revolve, an angle mate) takes degrees; list_dimensions shows the unit. A
    point's coordinate from the origin (a sketch's 'x3', 'y2') takes a sign,
    -5 being across the origin; any other length is a size, refused below 0.
    A value SolidWorks does not take (a dimension an equation drives, a size
    of 0) is refused with the reason, and the part is left as it was.
    """
    return await _call(_session.set_dimension, dimension_name, value_mm)


@tool(domain="parts.params")
async def list_dimensions(contains: str | None = None) -> dict:
    """List every dimension in the current part: name (for set_dimension), feature, value, unit.

    For a part opened from disk, or when the names the tools returned are gone.
    contains (e.g. 'Sketch3' or 'Pad') keeps those whose name or feature holds
    that text; use it on a large part, whose full list is too long to read.
    """
    return await _call(_session.list_dimensions, contains)


@tool(domain="parts.params")
async def set_equation(equation: str) -> dict:
    """Add an equation, or replace the one that sets the same name; rebuild and remeasure.

    A SolidWorks equation string, e.g. '"D1@BlockExtrude" = 25' or
    '"D1@BlockExtrude" = 2 * "D1@Sketch1"'. A global variable is '"W" = 40';
    link a dimension to it with '"width@Sketch1" = "W"', and set '"W" = 45'
    again to change it. Persists a relation (unlike set_dimension). Returns
    the index, whether it replaced one, the features that fail to rebuild
    (failing_features) and mass properties.
    """
    return await _call(_session.set_equation, equation)


@tool(domain="parts.params")
async def set_equations(equations: list) -> dict:
    """Add or replace a list of equations at once, with one rebuild at the end.

    As set_equation for each, in order (later ones may use earlier ones). A
    refused equation undoes the whole list. Returns per equation its index and
    whether it replaced one, failing_features and mass properties.
    """
    return await _call(_session.set_equations, equations)


@tool(domain="parts.params")
async def list_equations() -> dict:
    """List the equations and global variables: index, equation, name it sets, value, global.

    `broken` marks an equation that names a dimension or variable that is gone,
    as one left behind by delete_feature; delete_equation removes it.
    automatic_solve_order False means SolidWorks solves them as listed: one
    above the line that sets its variable then warns and lags a rebuild. Any
    set_equation turns it on.
    """
    return await _call(_session.list_equations)


@tool(domain="parts.params")
async def delete_equation(equation: str) -> dict:
    """Delete an equation by the name it sets ("L_thigh", "D1@Boss") or its list_equations index.

    Rebuilds and returns what was deleted, failing_features and mass properties.
    """
    return await _call(_session.delete_equation, equation)
