"""Switch slide tool router."""

from typing import Union

from ppt_mcp.backends.factory import get_backend


def switch_slide(slide_number: Union[str, int]) -> str:
    return get_backend().switch_slide(slide_number)
