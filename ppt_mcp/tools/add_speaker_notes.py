"""Speaker notes tool router."""

from typing import Union

from ppt_mcp.backends.factory import get_backend


def add_speaker_notes(slide_number: Union[str, int], notes_text: str) -> str:
    return get_backend().add_speaker_notes(slide_number, notes_text)
