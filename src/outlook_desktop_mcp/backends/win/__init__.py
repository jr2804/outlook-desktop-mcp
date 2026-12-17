"""Windows-only backend package: COM bridge + :class:`ComBackend`.

The bridge imports pywin32 at module load time, which is only available on
Windows. Exports are resolved lazily so that cross-platform unit tests can
import pure helpers such as ``backends.win.formatting`` on Linux/macOS.
"""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

if TYPE_CHECKING:
    from outlook_desktop_mcp.backends.win.backend import ComBackend
    from outlook_desktop_mcp.backends.win.bridge import OutlookBridge

__all__ = ["ComBackend", "OutlookBridge"]


def __getattr__(name: str) -> Any:
    """Resolve Windows-only exports on first access (PEP 562)."""
    if name == "ComBackend":
        from outlook_desktop_mcp.backends.win.backend import ComBackend  # noqa: PLC0415

        return ComBackend
    if name == "OutlookBridge":
        from outlook_desktop_mcp.backends.win.bridge import OutlookBridge  # noqa: PLC0415

        return OutlookBridge
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
