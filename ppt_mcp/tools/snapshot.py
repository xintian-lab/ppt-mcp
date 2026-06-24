"""Slide snapshot tool router."""

from typing import Optional, Union

from ppt_mcp.backends.factory import get_backend


def slide_snapshot(
    slide_number: Optional[Union[str, int]] = None,
    include_screenshot: Optional[bool] = False,
    screenshot_filename: Optional[str] = None,
) -> str:
    return get_backend().slide_snapshot(slide_number, include_screenshot, screenshot_filename)
