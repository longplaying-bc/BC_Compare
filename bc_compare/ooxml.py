"""Namespaces, Clark-notation helper and zip package load/save."""
from __future__ import annotations

import os
import posixpath
import tempfile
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


def rels_part_name(part: str) -> str:
    """Name of the relationships part of ``part`` ("word/_rels/x.xml.rels")."""
    folder, base = posixpath.split(part)
    return posixpath.join(folder, "_rels", base + ".rels")


def resolve_target(part: str, target: str) -> str:
    """Zip part name of a relationship target written in ``part``'s rels."""
    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target))


def load_package(path: str | Path) -> dict[str, bytes]:
    """Return every zip entry (name -> bytes), skipping directory entries."""
    with zipfile.ZipFile(path) as z:
        return {i.filename: z.read(i) for i in z.infolist()
                if not i.filename.endswith("/")}


def save_package(parts: dict[str, bytes], path: str | Path) -> None:
    """Write parts to a zip, with [Content_Types].xml first.

    The zip is written to a temporary file next to ``path`` and then moved
    over it, so a failed save never leaves a broken file at ``path``.
    """
    path = Path(path)
    names = sorted(parts, key=lambda n: n != CONTENT_TYPES)  # stable sort
    fd, tmp = tempfile.mkstemp(prefix=".bc_tmp_", suffix=".docx",
                               dir=path.parent)
    try:
        with os.fdopen(fd, "wb") as f, \
                zipfile.ZipFile(f, "w", zipfile.ZIP_DEFLATED) as z:
            for name in names:
                z.writestr(name, parts[name])
        os.chmod(tmp, 0o644)  # mkstemp makes it private to the user
        os.replace(tmp, path)
    except BaseException:
        try:
            os.remove(tmp)
        except OSError:
            pass
        raise
