"""Evaluate tool router."""

from typing import Optional, Union

from ppt_mcp.backends.factory import get_backend


def evaluate(
    code: str,
    slide_number: Optional[Union[str, int]] = None,
    shape_ref: Optional[str] = None,
    description: Optional[str] = None,
) -> str:
    return get_backend().evaluate(code, slide_number, shape_ref, description)
