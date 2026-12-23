"""Make a messy sample document: python tests/sample.py id sample.docx"""
import io
import sys

import docx
from docx.oxml.ns import qn
from docx.shared import Pt
from PIL import Image, ImageDraw

from docx_polish.ooxml import W, el

TEXT = {
    "id": dict(
        cover="LAPORAN PROYEK", contents="DAFTAR ISI", h1="Pendahuluan", h2="Lingkup", h3="Rincian",
        body="Pengguna membuka dashboard untuk melihat data yang ada di dalam aplikasi. Kantor ada di Surabaya "
             "dan setiap invoice akan diperiksa oleh Business Process Owner.",
        items=["Satu", "Dua"], under="Penjelasan ini ada di bawah butir satu.", label="Tabel", figure="Gambar",
        head=["Modul", "Keterangan"], row=["Laporan", "Pengguna dapat melihat dashboard"]),
    "en": dict(
        cover="PROJECT REPORT", contents="TABLE OF CONTENTS", h1="Introduction", h2="Scope", h3="Details",
        body="The user opens the dashboard to see the data in the application. The office is in Surabaya and "
             "each invoice is checked by the Business Process Owner.",
        items=["One", "Two"], under="This text belongs to item one.", label="Table", figure="Figure",
        head=["Module", "Description"], row=["Reports", "The user can see the dashboard"]),
}


def picture(width, height, color):
    im = Image.new("RGB", (width, height), "white")
    ImageDraw.Draw(im).ellipse((20, 20, width - 20, height - 20), fill=color)
    buf = io.BytesIO()
    im.save(buf, "PNG", compress_level=0)
    buf.seek(0)
    return buf


def number_headings(d):
    """Give Heading 1 to 3 the numbers 1., 1.1. and 1.1.1., right-aligned as some bad templates do."""
    numbering = d.part.numbering_part.element
    abstract = el("abstractNum", abstractNumId=90)
    abstract.append(el("multiLevelType", val="multilevel"))
    for i in range(3):
        lvl = el("lvl", ilvl=i)
        lvl.extend([el("start", val=1), el("numFmt", val="decimal"), el("pStyle", val=f"Heading{i + 1}"),
                    el("lvlText", val="".join(f"%{k + 1}." for k in range(i + 1))), el("lvlJc", val="right")])
        abstract.append(lvl)
    numbering.insert(0, abstract)
    num = el("num", numId=90)
    num.append(el("abstractNumId", val=90))
    numbering.append(num)
    for i in range(3):
        ppr = d.styles[f"Heading {i + 1}"].element.get_or_add_pPr()
        n = el("numPr")
        n.extend([el("ilvl", val=i), el("numId", val=90)])
        ppr.insert(sum(1 for e in ppr if e.tag in (qn("w:keepNext"), qn("w:keepLines"))), n)


def build(lang, path, numbered=True):
    t = TEXT[lang]
    d = docx.Document()
    if numbered:
        number_headings(d)
    r = d.add_paragraph().add_run(t["cover"])  # the cover must keep this font
    r.font.name, r.font.size = "Georgia", Pt(30)
    d.add_picture(picture(200, 200, "navy"), width=Pt(80))  # the logo
    d.add_paragraph(t["contents"])
    p = d.add_paragraph()
    for part in (el("fldChar", fldCharType="begin"), el("instrText"), el("fldChar", fldCharType="separate"),
                 el("t"), el("fldChar", fldCharType="end")):
        if part.tag == W + "instrText":
            part.text = ' TOC \\o "1-3" \\h '
        if part.tag == W + "t":
            part.text = "..."
        p.add_run()._r.append(part)
    d.add_page_break()

    d.add_heading(t["h1"], 1)
    p = d.add_paragraph()
    # Word often cuts one word into two runs: "dash" + "board"
    cut = t["body"].index("dashboard") + 4
    for part, font in ((t["body"][:cut], "Times New Roman"), (t["body"][cut:], "Comic Sans MS")):
        r = p.add_run(part)
        r.font.name, r.font.size = font, Pt(14)
    d.add_heading(t["h2"], 2)
    d.add_paragraph(t["items"][0], style="List Number")
    d.add_paragraph(t["under"])
    d.add_paragraph(t["items"][1], style="List Number")
    d.add_paragraph(t["body"])
    d.add_heading(t["h3"], 3)
    d.add_heading(f"{t['label']} 1 Modul", 3)  # a table title written as a heading
    table = d.add_table(rows=2, cols=2, style="Table Grid")
    for row, values in zip(table.rows, (t["head"], t["row"])):
        for cell, value in zip(row.cells, values):
            cell.text = value
    d.add_paragraph()
    d.add_picture(picture(2400, 1200, "teal"), width=Pt(700))  # wider than the page
    d.add_paragraph(f"{t['figure']} 1 Diagram", style="Caption")
    d.save(path)
    return path


if __name__ == "__main__":
    build(sys.argv[1], sys.argv[2], numbered="--plain" not in sys.argv)
