"""Windows PowerPoint backend using pywin32 COM automation."""

from __future__ import annotations

from typing import Optional, Union


class WindowsBackend:
    def manage_presentation(
        self,
        action: str,
        file_path: Optional[str] = None,
        save_path: Optional[str] = None,
        template_path: Optional[str] = None,
        presentation_name: Optional[str] = None,
    ) -> str:
        from ppt_mcp.tools.win.presentation import manage_presentation

        return manage_presentation(action, file_path, save_path, template_path, presentation_name)

    def slide_snapshot(
        self,
        slide_number: Optional[Union[str, int]] = None,
        include_screenshot: Optional[bool] = False,
        screenshot_filename: Optional[str] = None,
    ) -> str:
        from ppt_mcp.tools.win.snapshot import powerpoint_snapshot

        if slide_number is not None:
            try:
                slide_number = int(slide_number)
            except ValueError:
                return f"Error: slide_number must be a valid integer, got '{slide_number}'"
        if include_screenshot is None:
            include_screenshot = False

        result = powerpoint_snapshot(slide_number, include_screenshot, screenshot_filename)
        if "error" in result:
            return f"Error: {result['error']}"

        response_parts = [
            f"Slide context captured: {result['slide_number']} of {result['total_slides']}",
            f"Objects found: {result['object_count']}",
        ]
        if include_screenshot:
            if result.get("screenshot_saved"):
                response_parts.extend(
                    [
                        "",
                        f"Screenshot saved: {result['screenshot_path']}",
                        f"Image size: {result['image_size']}",
                        f"Objects annotated: {result['objects_annotated']}",
                        result.get("screenshot_message", ""),
                    ]
                )
            else:
                response_parts.append(
                    f"\nScreenshot failed: {result.get('screenshot_error', 'Unknown error')}"
                )
        response_parts.extend(["", result["context"]])
        return "\n".join(response_parts)

    def switch_slide(self, slide_number: Union[str, int]) -> str:
        from ppt_mcp.tools.win.switch_slide import powerpoint_switch_slide

        try:
            slide_number = int(slide_number)
        except ValueError:
            return f"Error: slide_number must be a valid integer, got '{slide_number}'"
        result = powerpoint_switch_slide(slide_number)
        if "error" in result:
            return f"Error: {result['error']}"
        return f"Successfully switched to slide {result['slide_number']} of {result['total_slides']}"

    def add_speaker_notes(self, slide_number: Union[str, int], notes_text: str) -> str:
        from ppt_mcp.tools.win.add_speaker_notes import powerpoint_add_speaker_notes

        try:
            slide_number = int(slide_number)
        except ValueError:
            return f"Error: slide_number must be a valid integer, got '{slide_number}'"
        result = powerpoint_add_speaker_notes(slide_number, notes_text)
        if "error" in result:
            return f"Error: {result['error']}"
        return (
            f"Successfully added speaker notes to slide {result['slide_number']} "
            f"of {result['total_slides']}\nNotes length: {result['notes_length']} characters"
        )

    def list_templates(self) -> str:
        from ppt_mcp.tools.win.list_templates import (
            generate_mcp_response,
            powerpoint_list_templates,
        )

        return generate_mcp_response(powerpoint_list_templates())

    def analyze_template(self, source: str = "current", detailed: bool = False) -> str:
        from ppt_mcp.tools.win.analyze_template import (
            generate_mcp_response,
            powerpoint_analyze_template,
        )

        return generate_mcp_response(powerpoint_analyze_template(source), detailed)

    def add_slide_with_layout(
        self, template_name: str, layout_name: str, after_slide: int
    ) -> str:
        from ppt_mcp.tools.win.add_slide_with_layout import (
            generate_mcp_response,
            powerpoint_add_slide_with_layout,
        )

        return generate_mcp_response(
            powerpoint_add_slide_with_layout(template_name, layout_name, after_slide)
        )

    def populate_placeholder(
        self,
        placeholder_name: str,
        content: str,
        content_type: str = "auto",
        slide_number: Optional[Union[str, int]] = None,
    ) -> str:
        from ppt_mcp.tools.win.populate_placeholder import (
            generate_mcp_response,
            powerpoint_populate_placeholder,
        )

        if slide_number is not None:
            try:
                slide_number = int(slide_number)
            except ValueError:
                return f"Error: slide_number must be a valid integer, got '{slide_number}'"
        result = powerpoint_populate_placeholder(
            placeholder_name, content, content_type, slide_number
        )
        return generate_mcp_response(result)

    def manage_slide(
        self,
        operation: str,
        slide_number: Union[str, int],
        target_position: Optional[int] = None,
    ) -> str:
        from ppt_mcp.tools.win.manage_slide import (
            generate_mcp_response,
            powerpoint_manage_slide,
        )

        try:
            slide_number = int(slide_number)
        except ValueError:
            return f"Error: slide_number must be a valid integer, got '{slide_number}'"
        return generate_mcp_response(
            powerpoint_manage_slide(operation, slide_number, target_position)
        )

    def evaluate(
        self,
        code: str,
        slide_number: Optional[Union[str, int]] = None,
        shape_ref: Optional[str] = None,
        description: Optional[str] = None,
    ) -> str:
        from ppt_mcp.tools.win.evaluate import generate_mcp_response, powerpoint_evaluate

        if slide_number is not None:
            try:
                slide_number = int(slide_number)
            except ValueError:
                return f"Error: slide_number must be a valid integer, got '{slide_number}'"
        return generate_mcp_response(
            powerpoint_evaluate(code, slide_number, shape_ref, description)
        )

    def add_animation(
        self,
        shape_name: str,
        effect: str = "fade",
        animate_text: str = "all_at_once",
        slide_number: Optional[Union[str, int]] = None,
    ) -> str:
        from ppt_mcp.tools.win.add_animation import (
            generate_mcp_response,
            powerpoint_add_animation,
        )

        if slide_number is not None:
            try:
                slide_number = int(slide_number)
            except ValueError:
                return f"Error: slide_number must be a valid integer, got '{slide_number}'"
        return generate_mcp_response(
            powerpoint_add_animation(shape_name, effect, animate_text, slide_number)
        )
