"""Shared code to read, change and write the XML inside a .docx file."""
import os
import re
import tempfile
import zipfile
from pathlib import Path

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = "{%s}" % W_NS
NS = {"w": W_NS}
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# Word refuses, or "repairs", a file whose properties are not in this order.
PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
             "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
             "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
             "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
             "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
             "sectPr", "pPrChange"]
RPR_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline",
             "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
             "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText",
             "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange"]
TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize",
               "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar",
               "tblLook", "tblCaption", "tblDescription", "tblPrChange"]

_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True)


def parse_xml(data):
    return etree.fromstring(data, _PARSER)


class Package:
    """The files inside a .docx. `xml(name)` gives a tree; save() writes the changed trees back."""

    def __init__(self, path):
        with zipfile.ZipFile(path) as z:
            self.infos = z.infolist()
            self.files = {i.filename: z.read(i.filename) for i in self.infos}
        if "word/document.xml" not in self.files:
            raise ValueError(f"{path} is not a Word .docx file")
        self.trees = {}

    def xml(self, name):
        if name not in self.trees and name in self.files:
            self.trees[name] = parse_xml(self.files[name])
        return self.trees.get(name)

    @property
    def body(self):
        return self.xml("word/document.xml").find(W + "body")

    def styles_by_id(self):
        styles = self.xml("word/styles.xml")
        return {} if styles is None else {s.get(W + "styleId"): s for s in styles.findall(W + "style")}

    def save(self, path):
        for name, tree in self.trees.items():
            self.files[name] = etree.tostring(tree, xml_declaration=True, encoding="UTF-8", standalone=True)
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        # write a temporary file first, so an error never leaves half a document
        fd, tmp = tempfile.mkstemp(suffix=".tmp", dir=path.parent)
        os.close(fd)
        try:
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
                for info in self.infos:
                    z.writestr(info, self.files[info.filename], zipfile.ZIP_DEFLATED)
            os.chmod(tmp, 0o644)
            os.replace(tmp, path)
        finally:
            if os.path.exists(tmp):
                os.unlink(tmp)


def el(tag, **attrs):
    e = etree.Element(W + tag)
    for k, v in attrs.items():
        e.set(W + k, str(v))
    return e


def local(e):
    return etree.QName(e).localname if isinstance(e.tag, str) else ""


def schema_order(parent, order):
    kids = sorted(parent, key=lambda e: order.index(local(e)) if local(e) in order else len(order))
    for k in kids:
        parent.append(k)  # append moves the element


def text_of(e):
    return "".join(t.text or "" for t in e.iter(W + "t"))


def is_on(rpr, tag):
    e = rpr.find(W + tag) if rpr is not None else None
    return e is not None and e.get(W + "val", "1") not in ("0", "false", "off")


def style_id(p):
    s = p.find("w:pPr/w:pStyle", NS)
    return s.get(W + "val") if s is not None else None


def style_name(style):
    n = style.find(W + "name") if style is not None else None
    return n.get(W + "val", "") if n is not None else ""


def _chain(sid, styles):
    seen = set()
    while sid in styles and sid not in seen:
        seen.add(sid)
        yield styles[sid]
        based = styles[sid].find(W + "basedOn")
        sid = based.get(W + "val") if based is not None else None


def heading_level(p, styles):
    """1 to 9 for a heading paragraph, else 0."""
    for s in _chain(style_id(p), styles):
        m = re.fullmatch(r"heading ([1-9])", style_name(s).lower())
        if m:
            return int(m.group(1))
        ol = s.find("w:pPr/w:outlineLvl", NS)
        if ol is not None:
            level = int(ol.get(W + "val"))
            return level + 1 if level < 9 else 0
    return 0


def num_of(p, styles):
    """(numId, level) of a numbered or bulleted paragraph, from the paragraph or its styles, else None."""
    ilvl = None
    for src in [p, *_chain(style_id(p), styles)]:
        n = src.find("w:pPr/w:numPr", NS)
        if n is None:
            continue
        if ilvl is None and n.find(W + "ilvl") is not None:
            ilvl = int(n.find(W + "ilvl").get(W + "val"))
        num = n.find(W + "numId")
        if num is not None:
            return None if num.get(W + "val") == "0" else (num.get(W + "val"), ilvl or 0)
    return None


def is_code(p, styles, names):
    sid = style_id(p) or ""
    have = (sid.lower(), style_name(styles.get(sid)).lower())
    return any(h.startswith(n.lower()) for h in have for n in names)


def first_chapter(body, styles):
    """(index of the first chapter in body, are the chapters numbered).

    Everything before it is the cover, the sign-off tables and the table of contents. That part keeps
    its own look. A numbered Heading 1 wins; else the first Heading 1; without headings, the start.
    """
    h1 = [i for i, b in enumerate(body) if b.tag == W + "p" and heading_level(b, styles) == 1 and text_of(b).strip()]
    numbered = [i for i in h1 if num_of(body[i], styles)]
    if numbered:
        return numbered[0], True
    return (h1[0] if h1 else 0), False
