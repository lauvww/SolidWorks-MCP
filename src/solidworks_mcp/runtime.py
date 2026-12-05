"""Shared runtime for the MCP tools: the one COM worker and the session.

Kept apart from server.py so tool modules can import it without importing the
FastMCP app (and without importing pywin32 off Windows).
"""

import asyncio
import functools
import sys

from .errors import SolidWorksError


def _reads_only(method):
    """Mark a tool that only reads the current document. It is not made
    SolidWorks' active document first, so a person or another session working
    in SolidWorks keeps the window they are in. Tools that sketch, add
    features, export or take screenshots still activate it (_require_model).
    """
    @functools.wraps(method)
    def tool(self, *args, **kwargs):
        self._reading += 1
        try:
            return method(self, *args, **kwargs)
        finally:
            self._reading -= 1
    return tool


class _NoSolidWorks:
    """Stand-in session off Windows: every method fails with a readable error.

    The server still starts and lists its tools there, because MCP directories
    introspect servers in a Linux container before listing them.
    """

    def __getattr__(self, name):
        def unavailable(*args, **kwargs):
            raise SolidWorksError(
                f"SolidWorks MCP only works on Windows with SolidWorks installed (this is {sys.platform})."
            )
        return unavailable


worker = None
session = _NoSolidWorks()
_COM_ERROR = ()
_worker = None


class _SessionProxy:
    """Forwards attribute lookup to the configured session.

    Tool modules bind this once at import time; server.configure() swaps the
    real session in later, when (and only when) pywin32 is available.
    """

    def __getattr__(self, name):
        return getattr(session, name)


_session = _SessionProxy()


def configure(com_worker, com_session, com_error=()):
    """Install the process-wide worker and session (called by server.py)."""
    global worker, session, _COM_ERROR, _worker
    worker = _worker = com_worker
    session = com_session
    _COM_ERROR = com_error


async def _call(fn, *args, timeout: float | None = None, **kwargs) -> dict:
    """Run a session method on the COM thread and normalise errors to a result dict.

    It runs guarded: a call that fails rolls back the features it added, as far
    as that is possible (an unlinked import, a written file or a timed-out call
    cannot be undone). timeout (seconds) overrides the default for one call.
    """
    try:
        if worker is None:
            return fn(*args, **kwargs)
        return await worker.call(lambda: session.run_guarded(fn, *args, **kwargs), timeout_s=timeout)
    except Exception as exc:  # noqa: BLE001 - never leak a stack trace to the agent
        return _failure(exc)


async def _call_without_solidworks(fn, *args) -> dict:
    """Run a session method that only reads files, off the COM thread and
    without attaching to SolidWorks: it works while SolidWorks is gone."""
    try:
        return await asyncio.to_thread(fn, *args)
    except Exception as exc:  # noqa: BLE001 - never leak a stack trace to the agent
        return _failure(exc)


def _failure(exc) -> dict:
    """A failed call as the result dict the agent reads."""
    if isinstance(exc, SolidWorksError):
        return {"ok": False, "error": str(exc)}
    if isinstance(exc, _COM_ERROR):
        # Extract the human-readable description if SolidWorks supplied one;
        # raw HRESULT tuples are useless as a correction-loop signal.
        info = getattr(exc, "excepinfo", None)
        desc = info[2] if info and len(info) > 2 and info[2] else getattr(exc, "strerror", None)
        return {"ok": False, "error": f"SolidWorks COM error: {desc or exc}"}
    return {"ok": False, "error": f"{type(exc).__name__}: {exc}"}
