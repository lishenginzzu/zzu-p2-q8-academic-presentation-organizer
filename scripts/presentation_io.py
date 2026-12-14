#!/usr/bin/env python3
"""Open PPTX and genuine POTX files without modifying the organizer's input."""

from __future__ import annotations

import hashlib
import zipfile
from pathlib import Path
from typing import Any

_TEMPLATE_CONTENT_TYPE = b"application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
_PRESENTATION_CONTENT_TYPE = b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"


def open_presentation(
    path: Path,
    work_dir: Path | None = None,
    compatibility_log: list[dict[str, Any]] | None = None,
):
    """Open a presentation, converting POTX main content type in a work copy.

    python-pptx rejects the standard POTX package content type even though the
    slide-master object model is otherwise compatible. The source is never edited.
    """
    from pptx import Presentation

    path = Path(path)
    try:
        return Presentation(str(path))
    except ValueError as exc:
        if "content type" not in str(exc).lower():
            raise

    try:
        with zipfile.ZipFile(path, "r") as zin:
            content_types = zin.read("[Content_Types].xml")
            if _TEMPLATE_CONTENT_TYPE not in content_types:
                raise
            target_dir = (work_dir or path.parent) / "template_compat"
            target_dir.mkdir(parents=True, exist_ok=True)
            digest = hashlib.sha256(str(path.resolve()).encode("utf-8")).hexdigest()[:12]
            converted = target_dir / f"{path.stem}_{digest}.pptx"
            with zipfile.ZipFile(converted, "w") as zout:
                for info in zin.infolist():
                    data = zin.read(info.filename)
                    if info.filename == "[Content_Types].xml":
                        data = data.replace(_TEMPLATE_CONTENT_TYPE, _PRESENTATION_CONTENT_TYPE)
                    zout.writestr(info, data)
        prs = Presentation(str(converted))
        if compatibility_log is not None:
            compatibility_log.append({
                "action": "potx_content_type_compatibility_copy",
                "source": str(path),
                "work_copy": str(converted),
                "note": "Original POTX preserved; only the work copy main content type was changed.",
            })
        return prs
    except Exception:
        # Re-raise the original, more informative python-pptx error if conversion fails.
        raise exc
