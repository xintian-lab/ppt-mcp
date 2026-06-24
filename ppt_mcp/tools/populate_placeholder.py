"""Populate placeholder tool router."""

from typing import Optional, Union

from ppt_mcp.backends.factory import get_backend


def populate_placeholder(
    placeholder_name: str,
    content: str,
    content_type: str = "auto",
    slide_number: Optional[Union[str, int]] = None,
) -> str:
    return get_backend().populate_placeholder(
        placeholder_name, content, content_type, slide_number
    )
