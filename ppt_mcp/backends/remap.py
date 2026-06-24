"""Remap an old presentation onto a new template (cross-platform, python-pptx)."""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER

from ppt_mcp.backends.template_instantiate import copy_template_to_new_presentation

try:
    from PIL import Image

    Image.MAX_IMAGE_PIXELS = max(getattr(Image, "MAX_IMAGE_PIXELS", 89478485), 200_000_000)
except Exception:
    pass

_TITLE_TYPES = {
    PP_PLACEHOLDER.TITLE,
    PP_PLACEHOLDER.CENTER_TITLE,
    PP_PLACEHOLDER.VERTICAL_TITLE,
}
_BODY_TYPES = {
    PP_PLACEHOLDER.BODY,
    PP_PLACEHOLDER.OBJECT,
    PP_PLACEHOLDER.SUBTITLE,
    PP_PLACEHOLDER.VERTICAL_BODY,
}
_PICTURE_TYPES = {PP_PLACEHOLDER.PICTURE, PP_PLACEHOLDER.MEDIA_CLIP, PP_PLACEHOLDER.SLIDE_IMAGE}
_SKIP_TEXT_TYPES = {
    PP_PLACEHOLDER.SLIDE_NUMBER,
    PP_PLACEHOLDER.FOOTER,
    PP_PLACEHOLDER.DATE,
    PP_PLACEHOLDER.HEADER,
}


def _iter_shapes(shapes):
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes(shape.shapes)
        else:
            yield shape


def _should_skip_text(shape, ph_type, text: str, slide_index: int) -> bool:
    if ph_type in _SKIP_TEXT_TYPES:
        return True
    name = (getattr(shape, "name", "") or "").lower()
    if "slide number" in name or name.startswith("footer") or name.startswith("date"):
        return True
    # Old deck page numbers copied into plain text boxes
    if text.strip().isdigit() and int(text.strip()) == slide_index:
        return True
    return False


def _save_picture(shape, index: int, temp_dir: Path, seq: int) -> Path | None:
    try:
        ext = getattr(shape.image, "ext", None) or ".png"
        if not ext.startswith("."):
            ext = f".{ext}"
        img_path = temp_dir / f"slide{index}_img{seq}{ext}"
        img_path.write_bytes(shape.image.blob)
        return img_path
    except Exception:
        return None


@dataclass
class ImageAsset:
    path: Path
    left: int
    top: int
    width: int
    height: int


@dataclass
class SlideContent:
    index: int
    old_layout: str
    title: str = ""
    body_texts: list[str] = field(default_factory=list)
    notes: str = ""
    images: list[ImageAsset] = field(default_factory=list)
    text_block_count: int = 0

    @property
    def has_title(self) -> bool:
        return bool(self.title.strip())

    @property
    def body_count(self) -> int:
        return len([t for t in self.body_texts if t.strip()])

    @property
    def image_paths(self) -> list[Path]:
        return [img.path for img in self.images]


@dataclass
class LayoutProfile:
    name: str
    title_slots: int = 0
    body_slots: int = 0
    picture_slots: int = 0
    subtitle_slots: int = 0
    total_placeholders: int = 0


def _ph_type_name(shape) -> str:
    try:
        return str(shape.placeholder_format.type).split(".")[-1].strip("()")
    except Exception:
        return "UNKNOWN"


def _extract_slide_content(slide, index: int, temp_dir: Path) -> SlideContent:
    content = SlideContent(index=index, old_layout=slide.slide_layout.name)
    seen_text: set[str] = set()
    img_seq = 0

    def add_body(text: str) -> None:
        text = text.strip()
        if text and text not in seen_text:
            seen_text.add(text)
            content.body_texts.append(text)
            content.text_block_count += 1

    for shape in _iter_shapes(slide.shapes):
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            img_path = _save_picture(shape, index, temp_dir, img_seq)
            img_seq += 1
            if img_path is not None:
                content.images.append(
                    ImageAsset(
                        path=img_path,
                        left=shape.left,
                        top=shape.top,
                        width=shape.width,
                        height=shape.height,
                    )
                )
            continue

        if not getattr(shape, "has_text_frame", False) or shape.text_frame is None:
            continue

        text = shape.text_frame.text.strip()
        if not text:
            continue

        ph_type = None
        try:
            if shape.is_placeholder:
                ph_type = shape.placeholder_format.type
        except Exception:
            ph_type = None

        if _should_skip_text(shape, ph_type, text, index):
            continue

        if ph_type in _TITLE_TYPES:
            if not content.title:
                content.title = text
            else:
                add_body(text)
        elif ph_type in _BODY_TYPES or ph_type in _PICTURE_TYPES:
            add_body(text)
        elif ph_type == PP_PLACEHOLDER.SUBTITLE:
            if not content.title:
                content.title = text
            else:
                add_body(text)
        else:
            if not content.title and len(text) < 120:
                content.title = text
            else:
                add_body(text)

    try:
        content.notes = slide.notes_slide.notes_text_frame.text.strip()
    except Exception:
        pass

    return content


def _profile_layout(layout) -> LayoutProfile:
    profile = LayoutProfile(name=layout.name)
    for ph in layout.placeholders:
        profile.total_placeholders += 1
        try:
            t = ph.placeholder_format.type
        except Exception:
            continue
        if t in _TITLE_TYPES:
            profile.title_slots += 1
        elif t in _BODY_TYPES:
            profile.body_slots += 1
        elif t in _PICTURE_TYPES:
            profile.picture_slots += 1
        elif t == PP_PLACEHOLDER.SUBTITLE:
            profile.subtitle_slots += 1
    return profile


def _layout_name_score(layout_name: str, content: SlideContent) -> float:
    name = layout_name.lower()
    score = 0.0

    title_kw = ("title slide", "title only", "标题", "封面")
    section_kw = ("section", "divider", "节标题", "章节")
    two_kw = ("two content", "comparison", "两栏", "比较", "双栏")
    pic_kw = ("picture", "photo", "image", "图片", "图文")
    blank_kw = ("blank", "空白")
    content_kw = ("title and content", "content", "标题和内容", "正文")

    if content.body_count == 0 and content.has_title and not content.image_paths:
        if any(k in name for k in title_kw):
            score += 40
        if any(k in name for k in blank_kw):
            score -= 10
    elif content.body_count >= 2 or content.text_block_count >= 3:
        if any(k in name for k in two_kw):
            score += 35
    elif content.image_paths:
        if any(k in name for k in pic_kw):
            score += 30
    elif content.has_title and content.body_count >= 1:
        if any(k in name for k in content_kw):
            score += 35
        if any(k in name for k in title_kw) and "content" not in name:
            score += 10
    elif not content.has_title and not content.body_texts:
        if any(k in name for k in blank_kw):
            score += 30

    if content.has_title and "title" in name:
        score += 8
    if content.body_count and ("content" in name or "body" in name or "正文" in name):
        score += 8
    if content.image_paths and ("picture" in name or "image" in name or "图片" in name):
        score += 8

    old = content.old_layout.lower()
    if old and old in name:
        score += 20
    elif old:
        old_tokens = set(re.split(r"[\s_\-]+", old))
        name_tokens = set(re.split(r"[\s_\-]+", name))
        overlap = len(old_tokens & name_tokens)
        score += overlap * 5

    return score


def _structure_score(profile: LayoutProfile, content: SlideContent) -> float:
    score = 0.0
    if content.has_title and profile.title_slots > 0:
        score += 20
    if content.has_title and profile.title_slots == 0 and profile.subtitle_slots > 0:
        score += 10
    if content.body_count > 0 and profile.body_slots > 0:
        score += min(profile.body_slots, content.body_count) * 10
    if content.body_count >= 2 and profile.body_slots >= 2:
        score += 15
    if content.images and profile.picture_slots > 0:
        score += 20
    if content.images and not profile.picture_slots:
        score += 5  # still usable; images placed at original coordinates
    if content.body_count == 0 and profile.body_slots == 0:
        score += 5
    score -= abs(profile.total_placeholders - max(1, content.text_block_count + int(content.has_title))) * 2
    return score


def pick_best_layout(
    layouts: list,
    content: SlideContent,
    override_name: str | None = None,
) -> str:
    if override_name:
        for layout in layouts:
            if layout.name.lower() == override_name.lower():
                return layout.name
        raise ValueError(f"Layout override {override_name!r} not found in template.")

    best_name = layouts[0].name
    best_score = float("-inf")
    for layout in layouts:
        profile = _profile_layout(layout)
        total = _layout_name_score(layout.name, content) + _structure_score(profile, content)
        if total > best_score:
            best_score = total
            best_name = layout.name
    return best_name


def _clear_all_slides(prs: Presentation) -> None:
    while len(prs.slides) > 0:
        rId = prs.slides._sldIdLst[0].rId
        prs.part.drop_rel(rId)
        del prs.slides._sldIdLst[0]


def _find_layout(prs: Presentation, layout_name: str):
    for layout in prs.slide_layouts:
        if layout.name.lower() == layout_name.lower():
            return layout
    available = [layout.name for layout in prs.slide_layouts]
    raise ValueError(f"Layout {layout_name!r} not found. Available: {available}")


def _populate_slide(slide, content: SlideContent) -> list[str]:
    filled: list[str] = []
    title_shapes = []
    body_shapes = []
    picture_shapes = []

    for shape in slide.placeholders:
        try:
            ph_type = shape.placeholder_format.type
        except Exception:
            continue
        if ph_type in _TITLE_TYPES:
            title_shapes.append(shape)
        elif ph_type in _BODY_TYPES:
            body_shapes.append(shape)
        elif ph_type in _PICTURE_TYPES:
            picture_shapes.append(shape)
        elif ph_type == PP_PLACEHOLDER.SUBTITLE and not title_shapes:
            title_shapes.append(shape)

    if content.title and title_shapes and title_shapes[0].has_text_frame:
        title_shapes[0].text_frame.text = content.title
        filled.append(f"title→{title_shapes[0].name}")

    bodies = [t for t in content.body_texts if t.strip()]
    if content.title and bodies and bodies[0] == content.title:
        bodies = bodies[1:]

    for shape, text in zip(body_shapes, bodies):
        if shape.has_text_frame:
            shape.text_frame.text = text
            filled.append(f"body→{shape.name}")

    leftover = bodies[len(body_shapes) :]
    if leftover and body_shapes and body_shapes[-1].has_text_frame:
        existing = body_shapes[-1].text_frame.text.strip()
        extra = "\n".join(leftover)
        body_shapes[-1].text_frame.text = f"{existing}\n{extra}".strip() if existing else extra
        filled.append(f"merged→{body_shapes[-1].name}")

    for shape, img_path in zip(picture_shapes, content.image_paths):
        try:
            if shape.has_text_frame:
                shape.text_frame.text = ""
        except Exception:
            pass

    placed = 0
    for img in content.images:
        try:
            slide.shapes.add_picture(str(img.path), img.left, img.top, img.width, img.height)
            placed += 1
            filled.append(f"image@{img.left},{img.top}")
        except Exception:
            pass
    if placed:
        filled.append(f"images_placed={placed}")

    if content.notes:
        try:
            slide.notes_slide.notes_text_frame.text = content.notes
            filled.append("speaker_notes")
        except Exception:
            pass

    return filled


def remap_to_template(
    old_pptx: str | Path,
    template_pptx: str | Path,
    output_pptx: str | Path,
    clear_template_slides: bool = True,
    layout_mapping: str | None = None,
    open_in_powerpoint: bool = False,
) -> str:
    """
    Copy old presentation content onto a new template, picking the best layout per slide.

    Returns a human-readable report.
    """
    old_path = Path(old_pptx).expanduser().resolve()
    template_path = Path(template_pptx).expanduser().resolve()
    output_path = Path(output_pptx).expanduser().resolve()

    if not old_path.is_file():
        raise FileNotFoundError(f"Old presentation not found: {old_path}")
    if not template_path.is_file():
        raise FileNotFoundError(f"Template not found: {template_path}")

    overrides: dict[str, str] = {}
    if layout_mapping:
        raw = json.loads(layout_mapping)
        overrides = {str(k): str(v) for k, v in raw.items()}

    output_path.parent.mkdir(parents=True, exist_ok=True)
    copy_template_to_new_presentation(template_path, output_path)

    old_prs = Presentation(str(old_path))
    new_prs = Presentation(str(output_path))

    if clear_template_slides:
        _clear_all_slides(new_prs)

    layouts = list(new_prs.slide_layouts)
    if not layouts:
        raise ValueError("Template has no slide layouts.")

    temp_dir = output_path.parent / ".remap_assets"
    temp_dir.mkdir(parents=True, exist_ok=True)

    report_lines = [
        f"Remapped: {old_path.name} → {output_path.name}",
        f"Template: {template_path.name}",
        f"Slides: {len(old_prs.slides)}",
        "",
    ]

    for i, old_slide in enumerate(old_prs.slides, start=1):
        content = _extract_slide_content(old_slide, i, temp_dir)
        override = overrides.get(str(i))
        layout_name = pick_best_layout(layouts, content, override)
        layout = _find_layout(new_prs, layout_name)
        new_slide = new_prs.slides.add_slide(layout)
        filled = _populate_slide(new_slide, content)

        report_lines.append(f"Slide {i}: {content.old_layout!r} → layout {layout_name!r}")
        if content.title:
            preview = content.title[:60] + ("…" if len(content.title) > 60 else "")
            report_lines.append(f"  title: {preview!r}")
        if content.body_count:
            report_lines.append(f"  bodies: {content.body_count}")
        if content.images:
            report_lines.append(f"  images: {len(content.images)}")
        if filled:
            report_lines.append(f"  filled: {', '.join(filled)}")

    new_prs.save(str(output_path))

    if open_in_powerpoint:
        try:
            import sys

            if sys.platform == "darwin":
                from ppt_mcp.backends import applescript_ppt
                from ppt_mcp import state

                applescript_ppt.presentation_open(output_path)
                state.set_last_active(output_path)
            elif sys.platform == "win32":
                from ppt_mcp.tools.win.presentation import manage_presentation

                manage_presentation("open", file_path=str(output_path))
        except Exception as exc:
            report_lines.append(f"\nNote: could not open in PowerPoint: {exc}")

    report_lines.extend(
        [
            "",
            f"Saved: {output_path}",
            "Tip: review slides in PowerPoint; complex formatting/images may need manual tweaks.",
        ]
    )
    return "\n".join(report_lines)
