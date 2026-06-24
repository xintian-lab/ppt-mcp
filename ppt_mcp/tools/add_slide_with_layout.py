"""Add slide with layout tool router."""

from ppt_mcp.backends.factory import get_backend


def add_slide_with_layout(template_name: str, layout_name: str, after_slide: int) -> str:
    return get_backend().add_slide_with_layout(template_name, layout_name, after_slide)
