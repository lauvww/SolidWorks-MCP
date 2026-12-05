"""Collect the MCP tools of every domain and register them with FastMCP.

`@tool(domain=...)` only records the function and returns it unchanged. FastMCP
reads the tool schema from that original function, so wrapping it here (with
functools.wraps or anything else) would change the published signature.
"""

from dataclasses import dataclass


@dataclass(frozen=True)
class RegisteredTool:
    name: str
    fn: object
    domain: str


_TOOLS: list[RegisteredTool] = []
_LOADED = False
_MOUNTED = False


def tool(domain: str):
    """Record a tool function under a domain, and return it untouched."""

    def register(fn):
        _TOOLS.append(RegisteredTool(fn.__name__, fn, domain))
        return fn

    return register


def load() -> None:
    """Import every domain module once, which fills the registry."""
    global _LOADED
    if _LOADED:
        return
    from . import system
    from .assemblies import components, convert, create, inspect, mates
    from .documents import close, exchange, open, save
    from .drawings import create as drawings_create
    from .parts import (appearance, bodies, create as parts_create, cut, features,
                        history, holes, imported, inspect as parts_inspect, params,
                        planes, sketch)
    _LOADED = True


def registered() -> tuple[RegisteredTool, ...]:
    """The tools collected so far, in source order."""
    return tuple(_TOOLS)


def namespace() -> dict:
    """Tool functions by name, for compatibility imports from server.py."""
    load()
    return {entry.name: entry.fn for entry in _TOOLS}


def mount(mcp) -> None:
    """Register every collected tool on a FastMCP instance."""
    global _MOUNTED
    load()
    if _MOUNTED:
        return
    for entry in _TOOLS:
        mcp.tool()(entry.fn)
    _MOUNTED = True
