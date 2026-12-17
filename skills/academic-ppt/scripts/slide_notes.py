"""Shared backup classification for timing and deck audits."""
import re

STAMP_RE = re.compile(r"^\[≤ \d+:\d{2}\]\s*")
BACKUP_RE = re.compile(r"^\s*(?:备用|Backup)", re.I)


def notes_text(slide):
    frame = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    return frame.text if frame is not None else ""


def is_backup(slide, notes):
    """Recognize native hidden slides and the note marker used by older decks."""
    return slide._element.get("show") in ("0", "false") or bool(
        BACKUP_RE.match(STAMP_RE.sub("", notes.lstrip()))
    )
