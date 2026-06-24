"""Presentation management tool router."""

from typing import Optional

from ppt_mcp.backends.factory import get_backend


def manage_presentation(
    action: str,
    file_path: Optional[str] = None,
    save_path: Optional[str] = None,
    template_path: Optional[str] = None,
    presentation_name: Optional[str] = None,
) -> str:
    return get_backend().manage_presentation(
        action, file_path, save_path, template_path, presentation_name
    )
