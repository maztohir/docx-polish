"""Helpers to fill a Word template from Python, for use with python-docx.

The idea: open a good existing document, copy its own paragraphs and tables as prototypes, and put your
text in the copies. So the cover, headers, footers and styles stay the template's own.

    import docx
    from docx_polish import template as t

    d = docx.Document("template.docx")
    blocks = t.blocks(d)
    h1, body, table = blocks[12], blocks[13], blocks[20]        # find the numbers with t.outline(d)
    new = [t.clone(h1, "Scope"), t.clone(body, "Start date: [[to confirm]]"),
           t.caption(body, "Table", 1, "Modules"), t.fill_table(t.clone(table), [["A", "B"], ["C", "D"]])]
    t.replace_blocks(d, 12, new)
    d.save("raw.docx")

Text between [[ and ]] gets a yellow highlight. Use it for facts that someone still has to fill in.
"""
import copy
import re

from .ooxml import PPR_ORDER, RPR_ORDER, W, XML_SPACE, el, local, schema_order, text_of


def blocks(d):
    """The paragraphs, tables and other blocks of the document, without the last page settings."""
    return [b for b in d.element.body if b.tag != W + "sectPr"]


def outline(d):
    """Print the number, kind, style and first words of each block, to find the prototypes."""
    for i, b in enumerate(blocks(d)):
        style = b.find(f"{W}pPr/{W}pStyle")
        print(i, local(b), style.get(W + "val") if style is not None else "-", repr(text_of(b)[:70]))


def first_format(p):
    """A copy of the format of the first text in p, or None."""
    for r in p.iter(W + "r"):
        if r.find(W + "t") is not None:
            return copy.deepcopy(r.find(W + "rPr"))
    return None


def add_text(p, text, rpr=None):
    """Add text to a paragraph. [[parts]] get a yellow highlight."""
    for i, part in enumerate(re.split(r"\[\[(.*?)\]\]", text)):
        if not part:
            continue
        r = el("r")
        pr = copy.deepcopy(rpr) if rpr is not None else el("rPr")
        if i % 2:
            for old in pr.findall(W + "highlight"):
                pr.remove(old)
            pr.append(el("highlight", val="yellow"))
            schema_order(pr, RPR_ORDER)
        if len(pr):
            r.append(pr)
        t = el("t")
        t.text = part
        t.set(XML_SPACE, "preserve")
        r.append(t)
        p.append(r)


def set_text(p, text):
    """Replace the text of a paragraph and keep the format of its first text."""
    rpr = first_format(p)
    for child in list(p):
        if child.tag != W + "pPr":
            p.remove(child)
    add_text(p, text, rpr)
    return p


def clone(block, text=None):
    """A copy of a paragraph or table, for a paragraph with new text."""
    c = copy.deepcopy(block)
    for tag in ("bookmarkStart", "bookmarkEnd"):  # bookmarks must be unique in a document
        for b in list(c.iter(W + tag)):
            b.getparent().remove(b)
    return c if text is None else set_text(c, text)


def set_cell(tc, text):
    """Replace the content of a table cell with one paragraph."""
    paras = tc.findall(W + "p")
    for extra in [e for e in tc if e.tag != W + "tcPr" and e is not paras[0]]:
        tc.remove(extra)
    set_text(paras[0], str(text))


def fill_table(tbl, rows, header_rows=1, merge_column=None):
    """Keep the header rows, then one row for each item of rows, each a copy of the first data row.

    merge_column: join cells below each other in this column when they hold the same text.
    """
    trs = tbl.findall(W + "tr")
    if len(trs) <= header_rows:
        raise ValueError("the table needs a data row to copy")
    proto = trs[header_rows]
    n = len(proto.findall(W + "tc"))
    for values in rows:
        if len(values) != n:
            raise ValueError(f"this table has {n} columns, but a row has {len(values)}: {values}")
    for i, values in enumerate(rows):
        tr = copy.deepcopy(proto)
        for j, tc in enumerate(tr.findall(W + "tc")):
            text = values[j]
            pr = tc.find(W + "tcPr")
            if pr is None:
                pr = el("tcPr")
                tc.insert(0, pr)
            for v in pr.findall(W + "vMerge"):
                pr.remove(v)
            if j == merge_column:
                same_above = i > 0 and rows[i - 1][j] == text
                same_below = i + 1 < len(rows) and rows[i + 1][j] == text
                if same_above or same_below:
                    before = ("cnfStyle", "tcW", "gridSpan", "hMerge")  # the order Word wants
                    pos = sum(1 for e in pr if local(e) in before)
                    pr.insert(pos, el("vMerge", val="continue" if same_above else "restart"))
                    text = "" if same_above else text
            set_cell(tc, text)
        tbl.append(tr)
    for tr in trs[header_rows:]:
        tbl.remove(tr)
    return tbl


def caption(proto, label, number, title, style="Caption"):
    """"Table 1 Title". The number is a Word field, so a list of tables can find it."""
    c = clone(proto, f"{label} ")
    ppr = c.find(W + "pPr")
    if ppr is None:
        ppr = el("pPr")
        c.insert(0, ppr)
    for tag in ("pStyle", "numPr", "outlineLvl"):
        for e in ppr.findall(W + tag):
            ppr.remove(e)
    ppr.append(el("pStyle", val=style))
    schema_order(ppr, PPR_ORDER)
    rpr = first_format(c)
    field = el("fldSimple", instr=f" SEQ {label} \\* ARABIC ")
    add_text(field, str(number), rpr)
    c.append(field)
    add_text(c, " " + title, rpr)
    return c


def replace_blocks(d, start, new):
    """Remove everything from block number start on and put the new blocks there."""
    body = d.element.body
    old = blocks(d)[start:]
    end = body.find(W + "sectPr")
    for b in old:
        body.remove(b)
    for b in new:
        if end is not None:
            end.addprevious(b)
        else:
            body.append(b)
