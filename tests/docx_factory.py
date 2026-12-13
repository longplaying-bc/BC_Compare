"""Build small, valid .docx packages for tests."""
from __future__ import annotations

from pathlib import Path
from xml.sax.saxutils import escape

from bc_compare.ooxml import NS, save_package

W = NS["w"]
R = NS["r"]
_ROOT_NS = f'xmlns:w="{W}" xmlns:r="{R}"'
_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

_FLAGS = {"b": "w:b", "i": "w:i", "u": "w:u"}


def _rpr(props: dict | None) -> str:
    if not props:
        return ""
    out = []
    for key, val in props.items():
        if key == "u":
            out.append('<w:u w:val="single"/>')
        elif key in _FLAGS and val:
            out.append(f"<{_FLAGS[key]}/>")
        elif key == "color":
            out.append(f'<w:color w:val="{val}"/>')
    return f"<w:rPr>{''.join(out)}</w:rPr>" if out else ""


def _run(text: str, props: dict | None = None) -> str:
    return (f'<w:r>{_rpr(props)}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>')


def _para(item) -> str:
    """Convert a body item (str, dict or raw XML) to a w:p / w:tbl string."""
    if isinstance(item, dict):
        ppr = ""
        if item.get("style"):
            ppr += f'<w:pStyle w:val="{item["style"]}"/>'
        if item.get("num"):
            num_id, ilvl = item["num"]
            ppr += (f'<w:numPr><w:ilvl w:val="{ilvl}"/>'
                    f'<w:numId w:val="{num_id}"/></w:numPr>')
        runs = "".join(_run(t, p) for t, p in item.get("runs", []))
        return f"<w:p>{'<w:pPr>' + ppr + '</w:pPr>' if ppr else ''}{runs}</w:p>"
    if item.lstrip().startswith("<w:"):
        return item  # raw XML
    return f"<w:p>{_run(item)}</w:p>"


def _part(root_tag: str, inner: str) -> bytes:
    return (f"{_DECL}<w:{root_tag} {_ROOT_NS}>{inner}</w:{root_tag}>").encode()


def make_docx(path, body: list, *, headers=None, footers=None, footnotes=None,
              numbering=None, styles=None) -> Path:
    """Write a minimal valid .docx and return its path.

    headers/footers: lists of item lists (header1.xml, ...).
    footnotes: {id: [items]}.
    numbering: inner XML of w:numbering (abstractNum/num elements).
    styles: extra w:style XML appended to the default styles.
    """
    path = Path(path)
    headers, footers = headers or [], footers or []
    footnotes = footnotes or {}

    overrides = [
        ("/word/document.xml", "document.main"),
        ("/word/styles.xml", "styles"),
        ("/word/settings.xml", "settings"),
    ]
    rels = [
        ("rIdStyles", "styles", "styles.xml"),
        ("rIdSettings", "settings", "settings.xml"),
    ]
    parts: dict[str, bytes] = {}
    sect = ""

    for kind, lists in (("header", headers), ("footer", footers)):
        for i, items in enumerate(lists, 1):
            name = f"{kind}{i}.xml"
            parts[f"word/{name}"] = _part(
                "hdr" if kind == "header" else "ftr",
                "".join(_para(x) for x in items))
            overrides.append((f"/word/{name}", kind))
            rels.append((f"rId{kind}{i}", kind, name))
            sect += (f'<w:{kind}Reference w:type="default" r:id="rId{kind}{i}"/>')
    if footnotes:
        inner = "".join(
            f'<w:footnote w:id="{fid}">' + "".join(_para(x) for x in items)
            + "</w:footnote>" for fid, items in footnotes.items())
        parts["word/footnotes.xml"] = _part("footnotes", inner)
        overrides.append(("/word/footnotes.xml", "footnotes"))
        rels.append(("rIdFootnotes", "footnotes", "footnotes.xml"))
    if numbering is not None:
        parts["word/numbering.xml"] = _part("numbering", numbering)
        overrides.append(("/word/numbering.xml", "numbering"))
        rels.append(("rIdNumbering", "numbering", "numbering.xml"))

    parts["word/document.xml"] = _part(
        "document",
        f"<w:body>{''.join(_para(x) for x in body)}<w:sectPr>{sect}</w:sectPr></w:body>")
    parts["word/styles.xml"] = _part(
        "styles", '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
                  '<w:name w:val="Normal"/></w:style>' + (styles or ""))
    parts["word/settings.xml"] = _part("settings", "")

    ct_base = ("application/vnd.openxmlformats-officedocument.wordprocessingml."
               "{}+xml")
    ct_map = {"document.main": "document.main", "styles": "styles",
              "settings": "settings", "header": "header", "footer": "footer",
              "footnotes": "footnotes", "numbering": "numbering"}
    ct = (f'{_DECL}<Types xmlns="{NS["ct"]}">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          + "".join(f'<Override PartName="{n}" ContentType="{ct_base.format(ct_map[k])}"/>'
                    for n, k in overrides)
          + "</Types>")
    parts["[Content_Types].xml"] = ct.encode()
    parts["_rels/.rels"] = (
        f'{_DECL}<Relationships xmlns="{NS["rel"]}"><Relationship Id="rId1" '
        f'Type="{R}/officeDocument" Target="word/document.xml"/></Relationships>'
    ).encode()
    parts["word/_rels/document.xml.rels"] = (
        f'{_DECL}<Relationships xmlns="{NS["rel"]}">'
        + "".join(f'<Relationship Id="{i}" Type="{R}/{t}" Target="{tg}"/>'
                  for i, t, tg in rels) + "</Relationships>").encode()
    save_package(parts, path)
    return path
