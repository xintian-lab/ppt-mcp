"""Platform backend factory."""

from __future__ import annotations

import sys

from ppt_mcp.backends.base import PlatformBackend

_backend: PlatformBackend | None = None


def get_backend() -> PlatformBackend:
    global _backend
    if _backend is not None:
        return _backend
    if sys.platform == "win32":
        from ppt_mcp.backends.win_backend import WindowsBackend

        _backend = WindowsBackend()
    elif sys.platform == "darwin":
        from ppt_mcp.backends.mac_backend import MacBackend

        _backend = MacBackend()
    else:
        raise RuntimeError(
            f"Unsupported platform: {sys.platform}. ppt-mcp requires Windows or macOS."
        )
    return _backend
