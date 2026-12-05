"""Appearance and material."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session


@tool(domain="parts.appearance")
async def set_appearance(rgb: list | None = None, transparency: float | None = None,
                         component: str | None = None) -> dict:
    """Colour and/or see-through of the current part, or of one component in an assembly.

    rgb: [r, g, b], 0..255 each; transparency: 0 solid .. 1 clear (0 makes a
    see-through component solid again). In an assembly, component names it
    ('Bracket-1', 'Leg-1/Thigh-1'); the colour then belongs to the assembly and
    the part keeps its own. What is left out stays as it was.
    """
    return await _call(_session.set_appearance, rgb, transparency, component)


@tool(domain="parts.appearance")
async def set_material(name: str, database: str = "", density_kg_m3: float | None = None) -> dict:
    """Assign a material by name (e.g. "6061 Alloy", "AISI 1020", "ABS").

    Makes mass and density reflect a real material instead of the 1000 kg/m³
    default. One SolidWorks does not have (say "TPU") comes with its density:
    density_kg_m3=1210 makes it, by that name, carrying only the density.
    The English names work on a SolidWorks in another language too.
    Returns mass properties including density.
    """
    return await _call(_session.set_material, name, database, density_kg_m3)
