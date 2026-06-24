"""Analyze template tool router."""

from ppt_mcp.backends.factory import get_backend


def analyze_template(source: str = "current", detailed: bool = False) -> str:
    return get_backend().analyze_template(source, detailed)
