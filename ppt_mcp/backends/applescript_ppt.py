"""Drive Microsoft PowerPoint for Mac via osascript (AppleScript)."""

from __future__ import annotations

import subprocess
from pathlib import Path


def _escape_posix_path(p: Path) -> str:
    s = str(p.resolve())
    return s.replace("\\", "\\\\").replace('"', '\\"')


def run_applescript(source: str, timeout: float = 120.0) -> str:
    proc = subprocess.run(
        ["osascript", "-e", source],
        capture_output=True,
        text=True,
        timeout=timeout,
    )
    if proc.returncode != 0:
        err = (proc.stderr or proc.stdout or "").strip() or "osascript failed"
        raise RuntimeError(err)
    return (proc.stdout or "").strip()


def presentation_open(path: Path) -> str:
    ps = _escape_posix_path(path)
    script = f"""
tell application "Microsoft PowerPoint"
    activate
    open POSIX file "{ps}"
end tell
"""
    return run_applescript(script)


def presentation_create() -> str:
    script = """
tell application "Microsoft PowerPoint"
    activate
    make new presentation
end tell
"""
    return run_applescript(script)


def presentation_save() -> str:
    script = """
tell application "Microsoft PowerPoint"
    tell active presentation of active window
        save
    end tell
end tell
"""
    return run_applescript(script)


def presentation_save_as(path: Path) -> str:
    """Save active deck to path. Falls back to python-pptx copy when AppleScript fails."""
    path = path.expanduser().resolve()
    path.parent.mkdir(parents=True, exist_ok=True)

    # PowerPoint for Mac often cannot save to arbitrary paths via AppleScript (sandbox -50).
    # Prefer writing via python-pptx from the last known on-disk path, or create a blank file.
    from pptx import Presentation

    from ppt_mcp import state

    source = state.get_last_active() or active_presentation_path()
    if source is not None and source.exists():
        prs = Presentation(str(source))
        prs.save(str(path))
        state.set_last_active(path)
        try:
            presentation_open(path)
        except Exception:
            pass
        return f"Saved presentation to: {path}"

    Presentation().save(str(path))
    state.set_last_active(path)
    try:
        presentation_open(path)
    except Exception:
        pass
    return f"Created blank presentation at: {path}"


def presentation_close(saving: str = "yes") -> str:
    script = f"""
tell application "Microsoft PowerPoint"
    close active presentation of active window saving {saving}
end tell
"""
    return run_applescript(script)


def presentation_close_path(path: Path, *, saving: str = "no") -> bool:
    """Close an open presentation matching path. Returns True if a match was closed."""
    ps = _escape_posix_path(path)
    script = f"""
tell application "Microsoft PowerPoint"
    set targetPath to "{ps}"
    set closedAny to false
    repeat with w in windows
        try
            set p to presentation of w
            set pPath to POSIX path of (full name of p as alias)
            if pPath is targetPath then
                close p saving {saving}
                set closedAny to true
            end if
        end try
    end repeat
    return closedAny
end tell
"""
    return run_applescript(script).strip().lower() == "true"


def presentation_reload(path: Path) -> str:
    """Re-read .pptx from disk: close in-memory copy (discard unsaved UI state) and reopen."""
    path = path.expanduser().resolve()
    if not path.exists():
        raise FileNotFoundError(path)
    closed = presentation_close_path(path, saving="no")
    ps = _escape_posix_path(path)
    script = f"""
tell application "Microsoft PowerPoint"
    activate
    open POSIX file "{ps}"
end tell
"""
    run_applescript(script)
    if closed:
        return f"Reloaded presentation from disk: {path}"
    return f"Opened presentation from disk: {path}"


def switch_slide(slide_number: int) -> str:
    script = f"""
tell application "Microsoft PowerPoint"
    activate
    tell active window
        set view type of active pane to slide view
        go to slide {int(slide_number)} of active presentation
    end tell
end tell
"""
    return run_applescript(script)


def active_presentation_path() -> Path | None:
    script = """
tell application "Microsoft PowerPoint"
    try
        set p to full name of active presentation of active window
        return POSIX path of (p as alias)
    on error
        return ""
    end try
end tell
"""
    out = run_applescript(script)
    if not out:
        return None
    return Path(out)
