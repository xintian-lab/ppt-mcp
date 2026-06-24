"""Add animation tool router."""

from typing import Optional, Union

from ppt_mcp.backends.factory import get_backend


def add_animation(
    shape_name: str,
    effect: str = "fade",
    animate_text: str = "all_at_once",
    slide_number: Optional[Union[str, int]] = None,
) -> str:
    return get_backend().add_animation(shape_name, effect, animate_text, slide_number)
