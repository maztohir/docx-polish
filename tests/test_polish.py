import sys
from pathlib import Path

import docx
import pytest

sys.path.insert(0, str(Path(__file__).parent))
import sample  # noqa: E402

from docx_polish import check, cli, italic, refresh, style  # noqa: E402
from docx_polish import template as t  # noqa: E402
from docx_polish.images import A  # noqa: E402
from docx_polish.ooxml import NS, W, Package, is_on, style_id, text_of  # noqa: E402

KBBI = set("guna buka untuk lihat data yang ada di dalam aplikasi kantor dan setiap akan periksa oleh satu dua jelas ini "
           "bawah butir modul terang lapor dapat dahulu lingkup rinci tabel gambar diagram".split())
ENGLISH = set("dashboard invoice business process owner data diagram modul single source of truth container ingest".split())


@pytest.fixture(autouse=True)
def small_word_lists(monkeypatch, tmp_path):
    """No internet in the tests, except in test_real_word_lists."""
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(italic, "word_list", lambda name: KBBI if name == "kbbi.txt" else ENGLISH)


def polish(tmp_path, lang, *args, **kw):
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    sample.build(lang, src, **kw)
    assert cli.main(["all", str(src), "-o", str(out), *args]) == 0
    return Package(out)


def find(pkg, text):
    return next(p for p in pkg.body.iter(W + "p") if text in text_of(p))


def left(p):
    return int(p.find("w:pPr/w:ind", NS).get(W + "left"))


def italics(pkg):
    out = []
    for p in pkg.body.iter(W + "p"):
        parts = "".join(f"<{text_of(r)}>" if is_on(r.find(W + "rPr"), "i") else text_of(r) for r in p.iter(W + "r"))
        out += [x.split(">")[0] for x in parts.replace("><", "").split("<")[1:]]
    return out


def test_indonesian_gets_italics_by_itself(tmp_path):
    words = italics(polish(tmp_path, "id"))
    assert "dashboard" in words            # also when Word cut it into two runs
    assert "Business Process Owner" in words
    assert not any("Surabaya" in w or "data" in w for w in words)


def test_english_gets_no_italics(tmp_path):
    assert italics(polish(tmp_path, "en")) == []


def test_language_can_be_set(tmp_path):
    assert italics(polish(tmp_path, "id", "--lang", "en")) == []


def test_correction_in_settings(tmp_path):
    (tmp_path / "docx-polish.toml").write_text('[italic]\nwords = ["-dashboard", "+surabaya"]\n')
    words = italics(polish(tmp_path, "id"))
    assert "dashboard" not in words and "Surabaya" in words


@pytest.mark.parametrize("text, expected", [
    ("Single Source of Truth itu", ["Single Source of Truth"]),
    ("di-ingest", ["ingest"]),
    ("container.id /container INVOICE", []),
])
def test_spans(text, expected):
    judge = italic.Judge()
    judge.foreign("invoice")
    assert [text[s:e] for s, e in italic.spans(text, judge)] == expected


def test_layout_nests_under_headings(tmp_path):
    pkg = polish(tmp_path, "en")
    assert left(find(pkg, "The user opens")) == 360                  # 18 pt, under heading 1
    assert left(find(pkg, "One")) == left(find(pkg, "This text belongs")) == 920 + 360   # item and the text under it
    assert style_id(find(pkg, "Table 1")) == "Caption"
    assert pkg.body.find("w:tbl/w:tblPr/w:tblInd", NS).get(W + "w") == "1640"            # under heading 3


def test_plain_headings_start_at_the_margin(tmp_path):
    assert left(find(polish(tmp_path, "en", numbered=False), "The user opens")) == 0


def test_cover_and_fonts(tmp_path):
    pkg = polish(tmp_path, "en")
    fonts = {f.get(W + "ascii") for f in pkg.body.iter(W + "rFonts")}
    assert fonts == {"Georgia"}            # only the cover still has a font of its own
    assert find(pkg, "TABLE OF CONTENTS").find("w:pPr/w:pageBreakBefore", NS) is not None


def test_pictures(tmp_path):
    pkg = polish(tmp_path, "en", "--shrink")
    logo, wide = list(pkg.body.iter(A + "blip"))
    assert [len(list(b.getparent().getparent().iter(A + "ln"))) for b in (logo, wide)] == [0, 1]
    extents = [int(e.get("cx")) for e in pkg.body.iter(style.WP + "extent")]
    assert extents[1] <= (8.5 - 2.5) * 914400 - 1640 * 635
    before = Package(tmp_path / "in.docx").files
    assert sum(map(len, pkg.files.values())) < sum(map(len, before.values())) / 5


def test_second_run_changes_nothing(tmp_path):
    first = polish(tmp_path, "id")
    assert cli.main(["all", str(tmp_path / "out.docx"), "-o", str(tmp_path / "again.docx")]) == 0
    again = Package(tmp_path / "again.docx")
    for name in ("word/document.xml", "word/styles.xml", "word/numbering.xml"):
        assert first.files[name] == again.files[name]


def test_input_is_not_changed(tmp_path):
    src = sample.build("id", tmp_path / "a.docx")
    before = src.read_bytes()
    cli.main(["all", str(src), "-o", str(tmp_path / "b.docx")])
    assert src.read_bytes() == before


def test_refresh_without_word(tmp_path, monkeypatch):
    monkeypatch.setattr(refresh, "has_word", lambda: False)
    src, out = sample.build("en", tmp_path / "a.docx"), tmp_path / "b.docx"
    assert cli.main(["refresh", str(src), "-o", str(out)]) == 0
    assert Package(out).xml("word/settings.xml").find(W + "updateFields") is not None
    assert cli.main(["refresh", str(src), "-o", str(out), "--pdf", "x.pdf"]) == 2


def test_check_finds_wrong_order(tmp_path):
    pkg = Package(sample.build("en", tmp_path / "a.docx"))
    ppr = next(e for e in pkg.body.iter(W + "pPr") if len(e) == 0 or e.find(W + "pStyle") is not None)
    ppr.insert(0, ppr.makeelement(W + "jc", {W + "val": "left"}))
    pkg.save(tmp_path / "bad.docx")
    assert check.problems(tmp_path / "a.docx") == []
    assert "wrong order" in check.problems(tmp_path / "bad.docx")[0]


def test_bad_input_gives_a_clear_error(tmp_path, capsys):
    (tmp_path / "a.docx").write_text("no zip")
    assert cli.main(["all", "a.docx", "-o", "b.docx"]) == 2
    (tmp_path / "docx-polish.toml").write_text("[text]\nfnt = 'x'\n")
    sample.build("en", tmp_path / "a.docx")
    assert cli.main(["all", "a.docx", "-o", "b.docx"]) == 2
    assert "unknown setting: text.fnt" in capsys.readouterr().err


def test_template_helpers(tmp_path):
    d = docx.Document(str(sample.build("en", tmp_path / "a.docx")))
    b = t.blocks(d)
    start = next(i for i, x in enumerate(b) if text_of(x) == "Introduction")
    table = next(x for x in b if x.tag == W + "tbl")
    new = [t.clone(b[start], "New chapter"), t.clone(b[start + 1], "Starts on [[date]]."),
           t.caption(b[start + 1], "Table", 1, "Parts"),
           t.fill_table(t.clone(table), [["A", "1"], ["A", "2"], ["B", "3"]], merge_column=0)]
    t.replace_blocks(d, start, new)
    d.save(tmp_path / "raw.docx")
    assert cli.main(["all", "raw.docx", "-o", "out.docx"]) == 0
    out = docx.Document(str(tmp_path / "out.docx"))
    assert [c.text for c in out.tables[0].columns[1].cells] == ["Description", "1", "2", "3"]
    assert [r.text for p in out.paragraphs for r in p.runs if r.font.highlight_color] == ["date"]
    assert not any("The user opens" in p.text for p in out.paragraphs)


@pytest.mark.network
def test_real_word_lists(monkeypatch, tmp_path):
    monkeypatch.undo()
    monkeypatch.setenv("DOCX_POLISH_CACHE", str(tmp_path / "cache"))
    monkeypatch.chdir(tmp_path)
    words = italics(polish(tmp_path, "id"))
    assert "dashboard" in words and "Business Process Owner" in words
    assert not any("Surabaya" in w or "Pengguna" in w for w in words)
