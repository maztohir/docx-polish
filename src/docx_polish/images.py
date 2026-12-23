"""Borders around pictures, and smaller pictures."""
import hashlib
import io
import posixpath
import zipfile

from lxml import etree
from PIL import Image

from .ooxml import W, first_chapter

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PIC = "{http://schemas.openxmlformats.org/drawingml/2006/picture}"


def template_pictures(template):
    """Fingerprints of the pictures in the template, such as the logo. They stay as they are."""
    if not template:
        return set()
    with zipfile.ZipFile(template) as z:
        return {hashlib.sha256(z.read(n)).hexdigest() for n in z.namelist() if n.startswith("word/media/")}


def border(pkg, cfg, template=None):
    """Give each picture from the first chapter on a thin border. Returns (added, skipped)."""
    width, color = round(cfg["pictures"]["border"] * 12700), cfg["pictures"]["border_color"]
    keep = template_pictures(template)
    rels = pkg.xml("word/_rels/document.xml.rels")
    media = {r.get("Id"): posixpath.normpath(posixpath.join("word", r.get("Target"))).lstrip("/")
             if not r.get("Target").startswith("/") else r.get("Target")[1:] for r in (rels if rels is not None else [])}
    start, _ = first_chapter(pkg.body, pkg.styles_by_id())
    added = skipped = 0
    for block in list(pkg.body)[start:]:
        for pic in block.iter(PIC + "pic"):
            blip, props = pic.find(f".//{A}blip"), pic.find(PIC + "spPr")
            data = pkg.files.get(media.get(blip.get(R + "embed"), "")) if blip is not None else None
            if data is None or props is None or hashlib.sha256(data).hexdigest() in keep or props.find(A + "ln") is not None:
                skipped += 1
                continue
            line = etree.Element(A + "ln", w=str(width))
            etree.SubElement(etree.SubElement(line, A + "solidFill"), A + "srgbClr", val=color)
            after = [e for e in props if e.tag in {A + t for t in ("effectLst", "effectDag", "scene3d", "sp3d", "extLst")}]
            if after:
                after[0].addprevious(line)  # Word wants the line before these
            else:
                props.append(line)
            added += 1
    return added, skipped


def shrink(pkg, cfg, template=None):
    """Make PNG pictures smaller: at most max_width_px wide, 256 colours. Returns (made smaller, kept).

    Pictures with transparent parts stay as they are, because flattening them makes those parts black.
    """
    keep, limit = template_pictures(template), cfg["pictures"]["max_width_px"]
    done = kept = 0
    for name, data in list(pkg.files.items()):
        if not name.startswith("word/media/"):
            continue
        kept += 1
        if not name.lower().endswith(".png") or hashlib.sha256(data).hexdigest() in keep:
            continue
        im = Image.open(io.BytesIO(data))
        if im.convert("RGBA").getextrema()[3][0] < 255:
            continue
        im = im.convert("RGB")
        if im.width > limit:
            im = im.resize((limit, round(im.height * limit / im.width)), Image.LANCZOS)
        im = im.quantize(colors=256, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.NONE)
        buf = io.BytesIO()
        im.save(buf, format="PNG", optimize=True)
        if buf.tell() < len(data):
            pkg.files[name] = buf.getvalue()
            done, kept = done + 1, kept - 1
    return done, kept
