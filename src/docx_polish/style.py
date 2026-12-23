"""Apply the standard look: fonts, headings, nested indents, lists, captions, tables and new pages."""
import re

from .ooxml import (NS, PPR_ORDER, RPR_ORDER, TBLPR_ORDER, W, el, first_chapter, heading_level, is_code, is_on,
                    local, num_of, schema_order, style_id, style_name, text_of)

WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
KEEP_FONTS = ("courier", "consolas", "mono", "menlo", "symbol", "wingdings", "webdings")  # code and check boxes


def tw(pt):
    """Points to twips (1/20 pt), the unit for positions and spacing."""
    return round(float(pt) * 20)


def half(pt):
    """Points to half-points, the unit for font sizes."""
    return round(float(pt) * 2)


class Look:
    """The settings, in the units that Word uses."""

    def __init__(self, cfg, numbered):
        t, h = cfg["text"], cfg["headings"]
        self.font, self.size, self.jc = t["font"], half(t["size"]), t["align"]
        self.line, self.before = round(t["line_spacing"] * 240), tw(t["space_before"])
        nested = numbered if h["nested"] == "auto" else h["nested"]
        self.levels = {n: h[str(n)] for n in (1, 2, 3)}
        self.number_at = {n: tw(v["number_at"]) if nested else 0 for n, v in self.levels.items()}
        self.text_at = {n: tw(v["text_at"]) if nested else 0 for n, v in self.levels.items()}
        self.nested = nested
        self.step, self.list_before = tw(cfg["lists"]["indent"]), tw(cfg["lists"]["space_before"])
        self.caption_size = half(cfg["captions"]["size"])
        labels = "|".join(re.escape(x) for x in cfg["captions"]["labels"])
        self.caption = re.compile(rf"({labels})\s+\d", re.I) if labels else None
        self.tables = cfg["tables"]["restyle"]
        self.new_page = {x.upper() for x in cfg["pages"]["new_page_before"]}
        self.drop_emphasis = cfg["cleanup"]["drop_full_paragraph_emphasis"]
        self.code = cfg["code"]["styles"]

    def fonts(self):
        return el("rFonts", ascii=self.font, hAnsi=self.font, cs=self.font, eastAsia=self.font)


def set_ppr(p, **parts):
    """Set paragraph properties. A dict sets the property, True adds it, False removes it."""
    ppr = p.find(W + "pPr")
    if ppr is None:
        ppr = el("pPr")
        p.insert(0, ppr)
    for tag, value in parts.items():
        for old in ppr.findall(W + tag):
            ppr.remove(old)
        if value is not False:
            ppr.append(el(tag, **value) if isinstance(value, dict) else el(tag))
    schema_order(ppr, PPR_ORDER)


def drop_fonts(rpr):
    for e in rpr.findall(W + "rFonts"):
        name = (e.get(W + "ascii") or e.get(W + "hAnsi") or "").lower()
        if not any(k in name for k in KEEP_FONTS):
            rpr.remove(e)


def clean_runs(p, drop_emphasis):
    """Remove the direct font and size from the text, so the style decides.

    Bold and italic on single words always stay. When the whole paragraph has them, drop_emphasis
    decides.
    """
    drop = ["sz", "szCs"]
    if drop_emphasis:
        runs = [r for r in p.iter(W + "r") if text_of(r).strip()]
        for flag in ("i", "b"):
            if runs and all(is_on(r.find(W + "rPr"), flag) for r in runs):
                drop += [flag, flag + "Cs"]
    for rpr in p.iter(W + "rPr"):
        drop_fonts(rpr)
        for tag in drop:
            for e in rpr.findall(W + tag):
                rpr.remove(e)


# ---------------------------------------------------------------- styles.xml
def set_style(s, look, *, size, bold=False, **ppr_parts):
    rpr = s.find(W + "rPr")
    if rpr is None:
        rpr = el("rPr")
        s.append(rpr)
    for tag in ("rFonts", "sz", "szCs", "b", "bCs", "i", "iCs", "color"):
        for e in rpr.findall(W + tag):
            rpr.remove(e)
    rpr.append(look.fonts())
    if bold:
        rpr.extend([el("b"), el("bCs")])
    rpr.extend([el("sz", val=size), el("szCs", val=size)])
    schema_order(rpr, RPR_ORDER)
    if s.find(W + "pPr") is None:
        s.insert(list(s).index(rpr), el("pPr"))
    set_ppr(s, **ppr_parts)


def fix_styles(styles, look):
    """Set the Normal, Heading 1 to 3 and Caption styles. Returns the id of the caption style."""
    for st in styles.findall(W + "style"):
        # Google Docs exports can hold styles without a name; Word then asks to "recover" the file
        if st.find(W + "name") is None:
            st.insert(0, el("name", val=st.get(W + "styleId")))
    defaults = styles.find("w:docDefaults/w:rPrDefault/w:rPr", NS)
    if defaults is not None:
        for e in defaults.findall(W + "rFonts"):
            defaults.remove(e)
        defaults.insert(0, look.fonts())
    paragraph = [s for s in styles.findall(W + "style") if s.get(W + "type") == "paragraph"]
    by_name = {style_name(s).lower(): s for s in reversed(paragraph)}
    normal = next((s for s in paragraph if s.get(W + "default") in ("1", "true")), by_name.get("normal"))
    if normal is None:
        normal = el("style", type="paragraph", default="1", styleId="Normal")
        normal.append(el("name", val="Normal"))
        styles.append(normal)
    set_style(normal, look, size=look.size, jc={"val": look.jc},
              spacing={"before": look.before, "after": 0, "line": look.line, "lineRule": "auto"})
    for lvl, v in look.levels.items():
        s = by_name.get(f"heading {lvl}")
        if s is not None:
            set_style(s, look, size=half(v["size"]), bold=True, jc={"val": "left"},
                      spacing={"before": tw(v["space_before"]), "after": 0, "line": look.line, "lineRule": "auto"})
    cap = by_name.get("caption")
    if cap is None:
        cap = el("style", type="paragraph", styleId="Caption")
        cap.append(el("name", val="caption"))
        for tag in ("basedOn", "next"):
            cap.append(el(tag, val=normal.get(W + "styleId")))
        cap.append(el("qFormat"))
        styles.append(cap)
    set_style(cap, look, size=look.caption_size, jc={"val": "center"}, ind={"left": 0, "firstLine": 0},
              spacing={"before": 60, "after": 120, "line": 240, "lineRule": "auto"})
    return cap.get(W + "styleId")


# ---------------------------------------------------------------- document.xml
def has_picture(p):
    return any(p.find(f".//w:{t}", NS) is not None for t in ("drawing", "pict", "object"))


def nesting(body, styles, look, caption):
    """Find the blocks that belong to a list item, and so sit under its text:

        1. First layer
           It does ...             <- paragraph under item 1
           a. A part of it ...     <- another list under item 1
        2. Second layer

    Everything between two items of the same list belongs to the first one. After the last item, the
    blocks that follow belong to it too when the list already had such content and they look the same (a
    list of its own, maybe after one intro paragraph). Returns {block: parent list item}.
    """
    seq = []  # (block, kind, number): h heading, o object, l list item, p paragraph
    for b in body:
        tag = local(b)
        if tag == "tbl":
            seq.append((b, "o", None))
        elif tag == "p":
            num = num_of(b, styles)
            if heading_level(b, styles) in (1, 2, 3):
                seq.append((b, "h", None))
            elif has_picture(b) or is_code(b, styles, look.code):
                seq.append((b, "o", None))
            elif not text_of(b).strip():
                continue
            elif num:
                seq.append((b, "l", num))
            else:
                seq.append((b, "o" if style_id(b) == caption else "p", None))

    def runs(kinds):
        return [k for i, k in enumerate(kinds) if i == 0 or kinds[i - 1] != k]

    def same_shape(idx, want):
        """The first blocks of idx whose runs of kinds are exactly `want`, or []."""
        got, take = [], []
        for m in idx:
            k = seq[m][1]
            if not got or got[-1] != k:
                if len(got) == len(want):
                    break
                got.append(k)
            take.append(m)
        return take if got == want and "l" not in got else []

    parent, had_children, shape = {}, set(), {}
    for i, (b, kind, num) in enumerate(seq):
        if kind != "l" or b in parent:
            continue
        j, between = i + 1, []
        while j < len(seq) and seq[j][1] != "h":
            n = seq[j][2]
            if n and n[0] == num[0] and n[1] <= num[1]:
                break
            between.append(j)
            j += 1
        sibling = j < len(seq) and seq[j][2] and seq[j][2][0] == num[0]
        kids = []
        if sibling:
            kids = between
        elif num[0] in had_children:
            # the last item holds the same kind of content as the item before it (label, code, label, code)
            kids = same_shape(between, shape[num[0]])
            if not kids:
                for k, m in enumerate(between):
                    n = seq[m][2]
                    before_list = k + 1 < len(between) and seq[between[k + 1]][1] == "l"
                    if (n and n[0] != num[0]) or (seq[m][1] in ("p", "o") and before_list):
                        kids.append(m)
                    else:
                        break
        kids = [m for m in kids if not (seq[m][2] and seq[m][2][0] == num[0])]  # deeper items of the same list
        if kids:
            had_children.add(num[0])
            shape[num[0]] = runs([seq[m][1] for m in kids])
        for m in kids:
            parent[seq[m][0]] = b
    return parent


def scale(e, attr, f):
    if e.get(attr):
        e.set(attr, str(int(float(e.get(attr)) * f)))


def fit_table(tbl, avail):
    """Scale the columns down when the table is wider than the space right of the indent."""
    tblw = tbl.find("w:tblPr/w:tblW", NS)
    if tblw is not None and tblw.get(W + "type") == "pct":
        # a width in % of the page would run past the right margin once indented
        tblw.set(W + "type", "dxa")
        tblw.set(W + "w", str(avail))
    cols = tbl.findall("w:tblGrid/w:gridCol", NS)
    total = sum(float(c.get(W + "w", "0")) for c in cols)
    if not total or total <= avail:
        return
    for c in cols:
        scale(c, W + "w", avail / total)
    for row in tbl.findall(W + "tr"):  # not the cells of a table inside a cell
        for tcw in row.findall("w:tc/w:tcPr/w:tcW", NS):
            if tcw.get(W + "type") in ("dxa", None):
                scale(tcw, W + "w", avail / total)
    if tblw is not None and tblw.get(W + "type") == "dxa":
        tblw.set(W + "w", str(avail))


def fit_pictures(p, avail):
    """Scale a picture down when it is wider than the space right of the indent (1 twip is 635 EMU)."""
    for ext in p.iter(WP + "extent"):
        cx = int(ext.get("cx"))
        if cx <= avail * 635:
            continue
        f = avail * 635 / cx
        for e in [ext, *(x for x in ext.getparent().iter(A + "ext") if x.get("cx") == str(cx))]:
            scale(e, "cx", f)
            scale(e, "cy", f)


def text_widths(body):
    """{block: width between the margins}. Each section of the document can have its own page size."""
    def width(sect):
        size = sect.find(W + "pgSz") if sect is not None else None
        mar = sect.find(W + "pgMar") if sect is not None else None
        if size is None or mar is None:
            return 9026  # A4 with margins of 2.54 cm
        return int(size.get(W + "w")) - int(float(mar.get(W + "left", "0"))) - int(float(mar.get(W + "right", "0")))

    out, now = {}, width(body.find(W + "sectPr"))
    for b in reversed(body):
        sect = b.find("w:pPr/w:sectPr", NS)  # the last paragraph of a section holds its page settings
        if sect is not None:
            now = width(sect)
        out[b] = now
    return out


def fix_body(body, styles, look, caption):
    counts = dict.fromkeys(("headings", "body", "lists", "captions", "pictures", "tables", "code"), 0)
    start, _ = first_chapter(body, styles)
    # a table or figure title written as a Heading 3 ("Table 1 ...") becomes a caption
    for p in list(body)[start:]:
        if p.tag == W + "p" and heading_level(p, styles) == 3 and look.caption and look.caption.match(text_of(p).strip()):
            set_ppr(p, pStyle={"val": caption}, numPr=False, outlineLvl=False)
    parent, widths = nesting(body, styles, look, caption), text_widths(body)
    normal = next((k for k, s in styles.items() if s.get(W + "type") == "paragraph" and s.get(W + "default") in ("1", "true")), None)
    level, text_pos = 1, {}  # text_pos: list item -> where its text starts

    for block in list(body)[start:]:
        base = text_pos.get(parent.get(block), look.text_at[level])
        avail = widths[block] - base
        if local(block) == "tbl" and look.tables:
            fix_table(block, base, avail, normal)
            counts["tables"] += 1
        if local(block) != "p":
            continue
        lvl = heading_level(block, styles)
        num = num_of(block, styles)
        if lvl in (1, 2, 3):
            if text_of(block).strip():
                level = lvl
            clean_runs(block, True)
            at = look.text_at[lvl]
            ind = {"left": at, "hanging": at - look.number_at[lvl]} if num else {"left": look.number_at[lvl], "firstLine": 0}
            if num and not look.nested:
                ind = False  # the numbering decides
            set_ppr(block, ind=ind, spacing=False, jc=False, keepNext=True)
            counts["headings"] += 1
        elif style_id(block) == caption:
            clean_runs(block, look.drop_emphasis)
            set_ppr(block, ind={"left": base, "firstLine": 0}, spacing=False, jc=False)
            counts["captions"] += 1
        elif has_picture(block):
            fit_pictures(block, avail)
            set_ppr(block, ind={"left": base, "firstLine": 0}, jc={"val": "center"}, keepNext=True,
                    spacing={"before": 120, "after": 0, "line": 240, "lineRule": "auto"})
            counts["pictures"] += 1
        elif is_code(block, styles, look.code):
            set_ppr(block, ind={"left": base, "firstLine": 0}, jc=False, spacing=False, keepNext=False)
            counts["code"] += 1
        elif not text_of(block).strip():
            continue
        elif lvl:  # Heading 4 and deeper: only the font and the place
            for rpr in block.iter(W + "rPr"):
                drop_fonts(rpr)
            set_ppr(block, ind={"left": base, "firstLine": 0}, jc={"val": "left"}, keepNext=True)
            counts["headings"] += 1
        elif num:
            clean_runs(block, look.drop_emphasis)
            left = base + look.step * (num[1] + 1)
            text_pos[block] = left
            set_ppr(block, ind={"left": left, "hanging": look.step}, jc={"val": look.jc}, keepNext=False,
                    spacing={"before": look.list_before, "after": 0, "line": look.line, "lineRule": "auto"})
            counts["lists"] += 1
        else:
            clean_runs(block, look.drop_emphasis)
            set_ppr(block, ind={"left": base, "firstLine": 0}, jc={"val": look.jc}, spacing=False, keepNext=False)
            counts["body"] += 1
    return counts


def fix_table(tbl, base, avail, normal):
    tblpr = tbl.find(W + "tblPr")
    if tblpr is None:
        tblpr = el("tblPr")
        tbl.insert(0, tblpr)
    for t in ("tblInd", "jc"):
        for e in tblpr.findall(W + t):
            tblpr.remove(e)
    # the table starts where the body text of its section starts
    tblpr.extend([el("tblInd", w=base, type="dxa"), el("jc", val="left")])
    schema_order(tblpr, TBLPR_ORDER)
    fit_table(tbl, avail)
    for p in tbl.iter(W + "p"):
        for rpr in p.iter(W + "rPr"):
            drop_fonts(rpr)
        parts = {"spacing": {"before": 20, "after": 20, "line": 240, "lineRule": "auto"}, "keepNext": False}
        if p.find("w:pPr/w:numPr", NS) is None:
            parts["ind"] = {"left": 0, "firstLine": 0}
        if p.find("w:pPr/w:jc", NS) is None and style_id(p) in (None, normal):
            parts["jc"] = {"val": "left"}  # justified text in a narrow cell gets big gaps
        set_ppr(p, **parts)


def fix_heading_numbers(numbering, body, styles, look):
    """Left-align the heading numbers and put them where the settings say.

    Some templates right-align the number, which pushes the title away from it.
    """
    used = {num_of(p, styles)[0] for p in body.iter(W + "p") if heading_level(p, styles) in (1, 2, 3) and num_of(p, styles)}
    abstract = {a.get(W + "abstractNumId"): a for a in numbering.findall(W + "abstractNum")}
    wanted = {n.find(W + "abstractNumId").get(W + "val") for n in numbering.findall(W + "num") if n.get(W + "numId") in used}
    for aid in wanted & set(abstract):
        for lvl in abstract[aid].findall(W + "lvl"):
            k = int(lvl.get(W + "ilvl")) + 1
            if k not in look.text_at:
                continue
            for e in lvl.findall(W + "lvlJc"):
                lvl.remove(e)
            lvl.append(el("lvlJc", val="left"))
            ppr = lvl.find(W + "pPr")
            if ppr is None:
                lvl.append(el("pPr"))
            set_ppr(lvl, tabs=False, ind={"left": look.text_at[k], "hanging": look.text_at[k] - look.number_at[k]})
            schema_order(lvl, ["start", "numFmt", "lvlRestart", "pStyle", "isLgl", "suff", "lvlText",
                               "lvlPicBulletId", "legacy", "lvlJc", "pPr", "rPr"])


def page_breaks(body, look):
    """Start the table of contents and the lists of tables and figures on a new page."""
    paras = list(body.iter(W + "p"))
    n = 0
    for i, p in enumerate(paras):
        if i == 0 or text_of(p).strip().upper() not in look.new_page or any(a.tag == W + "tc" for a in p.iterancestors()):
            continue
        prev = paras[i - 1]
        page = ".//w:br[@w:type='page']"
        if prev.find(page, NS) is not None or prev.find("w:pPr/w:sectPr", NS) is not None or p.find(page, NS) is not None:
            continue
        if p.find("w:pPr/w:pageBreakBefore", NS) is None:
            set_ppr(p, pageBreakBefore=True)
            n += 1
    return n


def apply(pkg, cfg):
    styles_xml = pkg.xml("word/styles.xml")
    if styles_xml is None:
        raise ValueError("the document has no styles.xml")
    _, numbered = first_chapter(pkg.body, pkg.styles_by_id())
    look = Look(cfg, numbered)
    caption = fix_styles(styles_xml, look)
    styles = pkg.styles_by_id()
    counts = fix_body(pkg.body, styles, look, caption)
    counts["new pages"] = page_breaks(pkg.body, look)
    numbering = pkg.xml("word/numbering.xml")
    if numbering is not None and look.nested:
        fix_heading_numbers(numbering, pkg.body, styles, look)
    # Word repairs (and renames) a file whose settings are out of order or double, so also fix what the
    # template had
    for root in (pkg.xml("word/document.xml"), styles_xml):
        for tag, order in (("pPr", PPR_ORDER), ("rPr", RPR_ORDER)):
            for e in root.iter(W + tag):
                last = {local(k): k for k in e}
                for k in list(e):
                    if last[local(k)] is not k:
                        e.remove(k)
                schema_order(e, order)
    if not counts["headings"]:
        counts["warning"] = "no Heading 1-3 styles found, so also the cover was changed. Give the headings real styles and run again from the original"
    return counts
