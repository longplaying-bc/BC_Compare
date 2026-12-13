"""Namespaces, Clark-notation helper and zip package load/save."""
from __future__ import annotations

import zipfile
from pathlib import Path

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
}

CONTENT_TYPES = "[Content_Types].xml"


def qn(tag: str) -> str:
    """Convert "w:p" to Clark notation "{ns}p"."""
    prefix, local = tag.split(":", 1)
    return f"{{{NS[prefix]}}}{local}"


def load_package(path: str | Path) -> dict[str, bytes]:
    """Return every zip entry (name -> bytes), skipping directory entries."""
    with zipfile.ZipFile(path) as z:
        return {i.filename: z.read(i) for i in z.infolist()
                if not i.filename.endswith("/")}


def save_package(parts: dict[str, bytes], path: str | Path) -> None:
    """Write parts to a zip, with [Content_Types].xml first."""
    names = sorted(parts, key=lambda n: n != CONTENT_TYPES)  # stable sort
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name in names:
            z.writestr(name, parts[name])
