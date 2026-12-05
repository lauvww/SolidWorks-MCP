"""Open and activate documents."""

from ..registry import tool
from ..runtime import _call, _call_without_solidworks, _session


@tool(domain="documents.open")
async def list_documents() -> dict:
    """List the documents open in SolidWorks: title, path (empty until saved), type, unsaved changes.

    `current` marks the one the tools work on, `active` SolidWorks' own. Parts
    an open assembly loaded come along, with visible false.
    """
    return await _call(_session.list_documents)


@tool(domain="documents.open")
async def activate_document(title: str) -> dict:
    """Make an open document current again by its title, also a new one that was never saved.

    For after open_part / close_part on another document; list_documents gives
    the titles.
    """
    return await _call(_session.activate_document, title)


@tool(domain="documents.open")
async def open_part(path: str, allow_large: bool = False) -> dict:
    """Open a .sldprt, or import a STEP/IGES/Parasolid file as a new part; it becomes the current part.

    list_features shows its history, list_dimensions its dimensions. An
    imported body has no history, but the tools work on it (holes and pockets
    on its faces, bosses, fillets); an import returns its solid body count and
    mass properties. With 3D Interconnect on, an import is linked to its source:
    break_import_links makes it a plain body, then recognize_features builds a
    native tree. A file holding an assembly is refused, and an import over
    30 MB unless allow_large=True (it can outlast the 2-minute call limit).
    """
    return await _call(_session.open_part, path, allow_large)


@tool(domain="documents.open")
async def open_assembly(path: str, allow_large: bool = False) -> dict:
    """Open a .sldasm, or import a STEP/IGES/Parasolid assembly; it becomes the current document.

    An imported assembly's parts arrive as components at their places, ready
    for list_components and add_mate; the result gives the component count.
    A file holding a single part is refused (use open_part), and an import over
    30 MB unless allow_large=True (it can outlast the 2-minute call limit).
    """
    return await _call(_session.open_assembly, path, allow_large)
