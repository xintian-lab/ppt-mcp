"""List templates tool router."""

from ppt_mcp.backends.factory import get_backend


def list_templates() -> str:
    return get_backend().list_templates()
