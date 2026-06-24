"""Remap to template tool router."""

from ppt_mcp.backends.remap import remap_to_template as _remap_to_template


def remap_to_template(
    old_pptx: str,
    template_pptx: str,
    output_pptx: str,
    clear_template_slides: bool = True,
    layout_mapping: str | None = None,
    open_in_powerpoint: bool = False,
) -> str:
    try:
        return _remap_to_template(
            old_pptx=old_pptx,
            template_pptx=template_pptx,
            output_pptx=output_pptx,
            clear_template_slides=clear_template_slides,
            layout_mapping=layout_mapping,
            open_in_powerpoint=open_in_powerpoint,
        )
    except Exception as exc:
        return f"Error: {exc}"
