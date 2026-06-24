"""Abstract interface for platform PowerPoint backends."""

from __future__ import annotations

from typing import Optional, Protocol, Union


class PlatformBackend(Protocol):
    def manage_presentation(
        self,
        action: str,
        file_path: Optional[str] = None,
        save_path: Optional[str] = None,
        template_path: Optional[str] = None,
        presentation_name: Optional[str] = None,
    ) -> str: ...

    def slide_snapshot(
        self,
        slide_number: Optional[Union[str, int]] = None,
        include_screenshot: Optional[bool] = False,
        screenshot_filename: Optional[str] = None,
    ) -> str: ...

    def switch_slide(self, slide_number: Union[str, int]) -> str: ...

    def add_speaker_notes(self, slide_number: Union[str, int], notes_text: str) -> str: ...

    def list_templates(self) -> str: ...

    def analyze_template(self, source: str = "current", detailed: bool = False) -> str: ...

    def add_slide_with_layout(
        self, template_name: str, layout_name: str, after_slide: int
    ) -> str: ...

    def populate_placeholder(
        self,
        placeholder_name: str,
        content: str,
        content_type: str = "auto",
        slide_number: Optional[Union[str, int]] = None,
    ) -> str: ...

    def manage_slide(
        self,
        operation: str,
        slide_number: Union[str, int],
        target_position: Optional[int] = None,
    ) -> str: ...

    def evaluate(
        self,
        code: str,
        slide_number: Optional[Union[str, int]] = None,
        shape_ref: Optional[str] = None,
        description: Optional[str] = None,
    ) -> str: ...

    def add_animation(
        self,
        shape_name: str,
        effect: str = "fade",
        animate_text: str = "all_at_once",
        slide_number: Optional[Union[str, int]] = None,
    ) -> str: ...
