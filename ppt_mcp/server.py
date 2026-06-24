"""
Cross-platform PowerPoint MCP Server.

Automates Microsoft PowerPoint on Windows (COM) and macOS (AppleScript + python-pptx).
Tool API aligned with powerpoint-mcp for cross-platform agent compatibility.
"""

from typing import Optional, Union

from mcp.server.fastmcp import FastMCP

from ppt_mcp.tools.add_animation import add_animation as _add_animation
from ppt_mcp.tools.add_slide_with_layout import add_slide_with_layout as _add_slide_with_layout
from ppt_mcp.tools.add_speaker_notes import add_speaker_notes as _add_speaker_notes
from ppt_mcp.tools.analyze_template import analyze_template as _analyze_template
from ppt_mcp.tools.evaluate import evaluate as _evaluate
from ppt_mcp.tools.list_templates import list_templates as _list_templates
from ppt_mcp.tools.manage_slide import manage_slide as _manage_slide
from ppt_mcp.tools.populate_placeholder import populate_placeholder as _populate_placeholder
from ppt_mcp.tools.presentation import manage_presentation as _manage_presentation
from ppt_mcp.tools.remap_to_template import remap_to_template as _remap_to_template
from ppt_mcp.tools.snapshot import slide_snapshot as _slide_snapshot
from ppt_mcp.tools.switch_slide import switch_slide as _switch_slide

mcp = FastMCP("PPT MCP Server")


@mcp.tool()
def manage_presentation(
    action: str,
    file_path: Optional[str] = None,
    save_path: Optional[str] = None,
    template_path: Optional[str] = None,
    presentation_name: Optional[str] = None,
) -> str:
    """
    Comprehensive PowerPoint presentation management tool.

    Args:
        action: "open", "close", "create", "save", "save_as", or "reload"
        file_path: Path for open/create/reload operations
        save_path: New path for save_as operation
        template_path: Template file for create operation
        presentation_name: Specific presentation name for close (optional)

    Returns:
        Success message with operation details, or error message
    """
    return _manage_presentation(action, file_path, save_path, template_path, presentation_name)


@mcp.tool()
def slide_snapshot(
    slide_number: Optional[Union[str, int]] = None,
    include_screenshot: Optional[bool] = False,
    screenshot_filename: Optional[str] = None,
) -> str:
    """
    Capture comprehensive context of a PowerPoint slide with optional screenshot.

    Args:
        slide_number: Slide number to capture (1-based). If None, uses first/current slide.
        include_screenshot: Whether to save a screenshot with bounding boxes (Windows only).
        screenshot_filename: Optional custom filename for screenshot.

    Returns:
        Slide context with objects and properties, or error message
    """
    return _slide_snapshot(slide_number, include_screenshot, screenshot_filename)


@mcp.tool()
def switch_slide(slide_number: Union[str, int]) -> str:
    """
    Switch to a specific slide in the active PowerPoint presentation.

    Args:
        slide_number: Slide number to switch to (1-based)

    Returns:
        Success message with slide information, or error message
    """
    return _switch_slide(slide_number)


@mcp.tool()
def add_speaker_notes(slide_number: Union[str, int], notes_text: str) -> str:
    """
    Add speaker notes to a specific slide in the active PowerPoint presentation.

    Args:
        slide_number: Slide number to add notes to (1-based)
        notes_text: Text content to add as speaker notes

    Returns:
        Success message with slide information, or error message
    """
    return _add_speaker_notes(slide_number, notes_text)


@mcp.tool()
def list_templates() -> str:
    """
    Discover and list available PowerPoint templates.

    Returns:
        Organized list of available templates with usage instructions
    """
    return _list_templates()


@mcp.tool()
def analyze_template(source: str = "current", detailed: bool = False) -> str:
    """
    Analyze PowerPoint template layouts with placeholder analysis.

    Args:
        source: "current", template name, or full path to template file
        detailed: If True, include position and size for each placeholder

    Returns:
        Template analysis with layout and placeholder details
    """
    return _analyze_template(source, detailed)


@mcp.tool()
def add_slide_with_layout(template_name: str, layout_name: str, after_slide: int) -> str:
    """
    Add a slide with a specific template layout at the specified position.

    Args:
        template_name: Name of the template
        layout_name: Name of the layout within the template
        after_slide: Insert the new slide after this position

    Returns:
        Success message with slide details, or error message
    """
    return _add_slide_with_layout(template_name, layout_name, after_slide)


@mcp.tool()
def populate_placeholder(
    placeholder_name: str,
    content: str,
    content_type: str = "auto",
    slide_number: Optional[Union[str, int]] = None,
) -> str:
    """
    Populate a PowerPoint placeholder with content.

    Supports text/HTML/LaTeX/plots on Windows. macOS supports plain text only.

    Args:
        placeholder_name: Name of the placeholder (e.g., "Title 1")
        content: Text, HTML, image path, or matplotlib code
        content_type: "text", "image", "plot", or "auto"
        slide_number: Target slide number (1-based). If None, uses slide 1 / current

    Returns:
        Success message with operation details, or error message
    """
    return _populate_placeholder(placeholder_name, content, content_type, slide_number)


@mcp.tool()
def manage_slide(
    operation: str,
    slide_number: Union[str, int],
    target_position: Optional[int] = None,
) -> str:
    """
    Manage slides: duplicate, delete, or move.

    Args:
        operation: "duplicate", "delete", or "move"
        slide_number: The slide number to operate on (1-based)
        target_position: Required for move; optional for duplicate

    Returns:
        Success message with operation details, or error message
    """
    return _manage_slide(operation, slide_number, target_position)


@mcp.tool()
def evaluate(
    code: str,
    slide_number: Optional[Union[str, int]] = None,
    shape_ref: Optional[str] = None,
    description: Optional[str] = None,
) -> str:
    """
    Execute arbitrary Python code in PowerPoint automation context (Windows only).

    On macOS, returns guidance to use explicit tools instead.

    Args:
        code: Python code to execute
        slide_number: Target slide (1-based). If None, uses current slide
        shape_ref: Optional shape ID/Name to operate on
        description: Human-readable description of operation intent

    Returns:
        Execution result with success/error status
    """
    return _evaluate(code, slide_number, shape_ref, description)


@mcp.tool()
def add_animation(
    shape_name: str,
    effect: str = "fade",
    animate_text: str = "all_at_once",
    slide_number: Optional[Union[str, int]] = None,
) -> str:
    """
    Add animation effects to shapes (Windows only).

    Args:
        shape_name: Name of the shape to animate
        effect: "fade", "appear", "fly", "wipe", or "zoom"
        animate_text: "all_at_once" or "by_paragraph"
        slide_number: Slide number (1-based). If None, uses current slide

    Returns:
        Success message with animation details, or error message
    """
    return _add_animation(shape_name, effect, animate_text, slide_number)


@mcp.tool()
def remap_to_template(
    old_pptx: str,
    template_pptx: str,
    output_pptx: str,
    clear_template_slides: bool = True,
    layout_mapping: str | None = None,
    open_in_powerpoint: bool = False,
) -> str:
    """
    Remap an old presentation onto a new template, choosing the best layout per slide.

    Reads each slide from old_pptx (title, body text, speaker notes, images), picks the
    closest matching layout from template_pptx, and writes a new deck to output_pptx.

    Args:
        old_pptx: Path to the source/old .pptx file
        template_pptx: Path to the new template (.potx or .pptx)
        output_pptx: Path for the generated presentation (.pptx)
        clear_template_slides: Remove sample slides from template before remapping (default True)
        layout_mapping: Optional JSON dict mapping slide numbers to layout names,
            e.g. '{"1": "Title Slide", "3": "Two Content"}'
        open_in_powerpoint: Open the result in PowerPoint when done (default False)

    Returns:
        Per-slide remapping report with chosen layouts and fill summary

    Example paths (project workspace):
        old_pptx: workspace/input/old/my-deck.pptx
        template_pptx: workspace/input/templates/corporate.potx
        output_pptx: workspace/output/my-deck-remapped.pptx
    """
    return _remap_to_template(
        old_pptx,
        template_pptx,
        output_pptx,
        clear_template_slides,
        layout_mapping,
        open_in_powerpoint,
    )


def main() -> None:
    """Main entry point for the PPT MCP server."""
    mcp.run()
