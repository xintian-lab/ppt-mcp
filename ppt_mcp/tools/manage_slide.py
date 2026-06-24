"""Manage slide tool router."""

from typing import Optional, Union

from ppt_mcp.backends.factory import get_backend


def manage_slide(
    operation: str,
    slide_number: Union[str, int],
    target_position: Optional[int] = None,
) -> str:
    return get_backend().manage_slide(operation, slide_number, target_position)
