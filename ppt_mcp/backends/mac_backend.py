"""macOS PowerPoint backend using AppleScript + python-pptx."""

from __future__ import annotations

from pathlib import Path
from typing import Optional, Union

from ppt_mcp import state
from ppt_mcp.backends import applescript_ppt, pptx_backend, template_instantiate


class MacBackend:
    def _resolve_path(self) -> Path | None:
        path = state.get_last_active()
        if path is None:
            path = applescript_ppt.active_presentation_path()
        if path is not None and path.exists():
            return path
        return None

    def _resolve_template_source(self, source: str) -> Path | None:
        if source == "current":
            return self._resolve_path()
        p = Path(source).expanduser()
        if p.exists():
            return p
        return None

    def manage_presentation(
        self,
        action: str,
        file_path: Optional[str] = None,
        save_path: Optional[str] = None,
        template_path: Optional[str] = None,
        presentation_name: Optional[str] = None,
    ) -> str:
        _ = presentation_name
        action = (action or "").strip().lower()
        try:
            if action == "open":
                if not file_path:
                    return "Error: file_path required for open"
                p = Path(file_path).expanduser()
                applescript_ppt.presentation_open(p)
                state.set_last_active(p)
                return f"Opened presentation: {p}"

            if action == "create":
                if template_path:
                    if not file_path:
                        return (
                            "Error: when using template_path, file_path is required "
                            "(destination .pptx path)."
                        )
                    tp = Path(template_path).expanduser()
                    fp = Path(file_path).expanduser()
                    template_instantiate.copy_template_to_new_presentation(tp, fp)
                    applescript_ppt.presentation_open(fp)
                    state.set_last_active(fp)
                    return f"Created presentation from template {tp} → {fp} and opened it."
                if file_path:
                    fp = Path(file_path).expanduser()
                    fp.parent.mkdir(parents=True, exist_ok=True)
                    from pptx import Presentation

                    Presentation().save(str(fp))
                    applescript_ppt.presentation_open(fp)
                    state.set_last_active(fp)
                    return f"Created blank presentation and saved to: {fp}"
                applescript_ppt.presentation_create()
                ap = applescript_ppt.active_presentation_path()
                if ap:
                    state.set_last_active(ap)
                return "Created new presentation (unsaved). Use save_as with save_path when ready."

            if action == "save":
                applescript_ppt.presentation_save()
                ap = applescript_ppt.active_presentation_path()
                if ap:
                    state.set_last_active(ap)
                return "Saved active presentation."

            if action == "save_as":
                if not save_path:
                    return "Error: save_path required for save_as"
                p = Path(save_path).expanduser()
                p.parent.mkdir(parents=True, exist_ok=True)
                applescript_ppt.presentation_save_as(p)
                state.set_last_active(p)
                return f"Saved active presentation to: {p}"

            if action == "close":
                applescript_ppt.presentation_close(saving="yes")
                state.set_last_active(None)
                return "Closed active presentation (with save)."

            if action == "reload":
                p = Path(file_path).expanduser() if file_path else self._resolve_path()
                if p is None or not p.exists():
                    return "Error: file_path required for reload (or open a file first)."
                msg = applescript_ppt.presentation_reload(p)
                state.set_last_active(p)
                return msg

            return f"Error: unknown action {action!r}. Use open|create|save|save_as|close|reload."
        except Exception as exc:
            return f"Error: {exc}"

    def slide_snapshot(
        self,
        slide_number: Optional[Union[str, int]] = None,
        include_screenshot: Optional[bool] = False,
        screenshot_filename: Optional[str] = None,
    ) -> str:
        _ = screenshot_filename
        path = self._resolve_path()
        if path is None:
            return "Error: no .pptx path known. Open a file with manage_presentation first."
        try:
            sn = int(slide_number) if slide_number is not None else None
        except (TypeError, ValueError):
            return f"Error: slide_number must be integer or null, got {slide_number!r}"
        try:
            result = pptx_backend.slide_snapshot(path, sn)
            if include_screenshot:
                result += "\n\nNote: Screenshot capture is not supported on macOS. Text snapshot only."
            return result
        except Exception as exc:
            return f"Error: {exc}"

    def switch_slide(self, slide_number: Union[str, int]) -> str:
        try:
            n = int(slide_number)
        except (TypeError, ValueError):
            return f"Error: slide_number must be integer, got {slide_number!r}"
        try:
            applescript_ppt.switch_slide(n)
            return f"Switched to slide {n} (verify in PowerPoint)."
        except Exception as exc:
            return f"Error: {exc}"

    def add_speaker_notes(self, slide_number: Union[str, int], notes_text: str) -> str:
        path = self._resolve_path()
        if path is None:
            return "Error: no .pptx path known. Open a file with manage_presentation first."
        try:
            sn = int(slide_number)
        except (TypeError, ValueError):
            return f"Error: slide_number must be integer, got {slide_number!r}"
        try:
            return pptx_backend.add_speaker_notes(path, sn, notes_text)
        except Exception as exc:
            return f"Error: {exc}"

    def list_templates(self) -> str:
        return pptx_backend.list_templates()

    def analyze_template(self, source: str = "current", detailed: bool = False) -> str:
        path = self._resolve_template_source(source)
        if path is None or not path.exists():
            return f"Error: could not resolve source {source!r}. Pass a POSIX path or use 'current'."
        try:
            return pptx_backend.analyze_template(path, detailed)
        except Exception as exc:
            return f"Error: {exc}"

    def add_slide_with_layout(
        self, template_name: str, layout_name: str, after_slide: int
    ) -> str:
        _ = template_name, after_slide
        path = self._resolve_path()
        if path is None:
            return "Error: no .pptx path known. Open or create a presentation first."
        try:
            return pptx_backend.add_slide(path, layout_name)
        except Exception as exc:
            return f"Error: {exc}"

    def populate_placeholder(
        self,
        placeholder_name: str,
        content: str,
        content_type: str = "auto",
        slide_number: Optional[Union[str, int]] = None,
    ) -> str:
        if content_type not in ("auto", "text"):
            return (
                f"Error: content_type {content_type!r} not supported on macOS "
                "(use text or auto; image/plot/LaTeX require Windows)."
            )
        path = self._resolve_path()
        if path is None:
            return (
                "Error: no .pptx path known. Open with manage_presentation first. "
                "Close the deck in PowerPoint if save fails due to file lock."
            )
        try:
            sn = int(slide_number) if slide_number is not None else 1
        except (TypeError, ValueError):
            return f"Error: slide_number must be integer or null, got {slide_number!r}"
        try:
            return pptx_backend.populate_plain_text(path, sn, placeholder_name, content)
        except Exception as exc:
            return f"Error: {exc}"

    def manage_slide(
        self,
        operation: str,
        slide_number: Union[str, int],
        target_position: Optional[int] = None,
    ) -> str:
        path = self._resolve_path()
        if path is None:
            return "Error: no .pptx path known. Open a file with manage_presentation first."
        try:
            sn = int(slide_number)
        except (TypeError, ValueError):
            return f"Error: slide_number must be integer, got {slide_number!r}"
        try:
            return pptx_backend.manage_slide(path, operation, sn, target_position)
        except Exception as exc:
            return f"Error: {exc}"

    def evaluate(
        self,
        code: str,
        slide_number: Optional[Union[str, int]] = None,
        shape_ref: Optional[str] = None,
        description: Optional[str] = None,
    ) -> str:
        _ = code, slide_number, shape_ref, description
        return (
            "ppt-mcp on macOS does not execute arbitrary code against PowerPoint. "
            "Use explicit tools (populate_placeholder, manage_presentation, etc.)."
        )

    def add_animation(
        self,
        shape_name: str,
        effect: str = "fade",
        animate_text: str = "all_at_once",
        slide_number: Optional[Union[str, int]] = None,
    ) -> str:
        _ = shape_name, effect, animate_text, slide_number
        return (
            "Error: add_animation is not supported on macOS. "
            "PowerPoint for Mac does not expose animation APIs via AppleScript. "
            "Use Windows with COM automation for animations."
        )
