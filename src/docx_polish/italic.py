"""Put English words in italics in an Indonesian document, as formal Indonesian writing requires.

A word becomes italic when it is not Indonesian (not in the KBBI word list, also after the Sastrawi stemmer
removes prefixes and suffixes) and it is a real English word. So names such as Surabaya stay upright: they
are in neither list. Acronyms, words with digits, code names and paths stay upright too.

The two word lists are downloaded once into a cache folder.
"""
import copy
import os
import re
import urllib.request
from pathlib import Path

from .ooxml import RPR_ORDER, W, XML_SPACE, el, first_chapter, is_code, is_on, local, schema_order, text_of

LISTS = {  # fixed versions, so everyone gets the same result
    "kbbi.txt": "https://raw.githubusercontent.com/damzaky/kumpulan-kata-bahasa-indonesia-KBBI/9d884f0879619d63347f109781661d6faa9e9d78/list_1.0.0.txt",
    "english.txt": "https://raw.githubusercontent.com/dwyl/english-words/20f5cc9b3f0ccc8ce45d814c532b7c2031bba31c/words_alpha.txt",
}
PREFIXES = {"di", "me", "men", "mem", "meng", "ber", "ter", "ke", "per", "se", "pe", "pem", "pen", "peng"}
CODE = re.compile(r"[_/\\@=<>{}#\ufffc]|\w\.\w|\d")
WORD = re.compile(r"[A-Za-z]+")
LINK = re.compile(r"[ \-]+((of|to|in|on|by|as|at|or|a|an)[ \-]+)?", re.I)
COMMON = {
    "id": set("yang dan di ke dari untuk dengan pada adalah ini itu atau dalam tidak akan oleh sebagai dapat telah juga".split()),
    "en": set("the and of to for with on is this that or in not will by as can are be from".split()),
}


def language(body, styles, code_styles):
    """"id" or "en", from the most used small words. Code does not count: it is always English."""
    words = WORD.findall(" ".join(text_of(p) for p in body.iter(W + "p") if not is_code(p, styles, code_styles)).lower())
    score = {k: sum(w in v for w in words) for k, v in COMMON.items()}
    return "id" if score["id"] > score["en"] else "en"


def cache_dir():
    base = os.environ.get("XDG_CACHE_HOME") or Path.home() / ".cache"
    return Path(os.environ.get("DOCX_POLISH_CACHE") or Path(base) / "docx-polish")


def word_list(name):
    path = cache_dir() / name
    if not path.exists():
        path.parent.mkdir(parents=True, exist_ok=True)
        print("downloading", LISTS[name])
        with urllib.request.urlopen(LISTS[name], timeout=60) as r:
            data = r.read()
        tmp = path.with_suffix(".part")
        tmp.write_bytes(data)
        tmp.replace(path)
    return {w.strip().lower() for w in path.read_text(encoding="utf-8", errors="ignore").splitlines() if w.strip()}


class Judge:
    def __init__(self, corrections=(), kbbi=None, english=None):
        from Sastrawi.Stemmer.StemmerFactory import StemmerFactory
        self.kbbi = word_list("kbbi.txt") if kbbi is None else kbbi
        self.english = word_list("english.txt") if english is None else english
        self.stem = StemmerFactory().create_stemmer().stem
        self.memo = {}
        for c in corrections:
            c = c.strip().lower()
            if not re.fullmatch(r"[+-][a-z]+", c):
                raise ValueError(f'italic word "{c}": write +word or -word, one word, letters only')
            self.memo[c[1:]] = c[0] == "+"  # a later correction wins
        self.fixed = set(self.memo)
        self.italic = set()

    def foreign(self, word):
        """True when this single word (letters only) must be italic."""
        low = word.lower()
        if low not in self.fixed and (len(word) <= 2 or word.isupper()):
            return False  # short words and acronyms
        if low not in self.memo:
            self.memo[low] = low not in self.kbbi and self.stem(low) not in self.kbbi and low in self.english
        if self.memo[low]:
            self.italic.add(low)
        return self.memo[low]


def spans(text, judge):
    """[(start, end)] of the text parts to put in italics."""
    out = []
    for m in re.finditer(r"\S+", text):
        chunk = m.group(0)
        if CODE.search(chunk):
            continue
        for w in WORD.finditer(chunk):
            # "di-ingest": the Indonesian prefix stays upright, the rest is judged
            if w.group(0).lower() in PREFIXES and chunk[w.end():w.end() + 1] == "-":
                continue
            if judge.foreign(w.group(0)):
                out.append((m.start() + w.start(), m.start() + w.end()))
    merged = []
    for s, e in out:  # neighbours are one phrase, also across a short word: "Single Source of Truth"
        if merged and LINK.fullmatch(text[merged[-1][1]:s]):
            merged[-1] = (merged[-1][0], e)
        else:
            merged.append((s, e))
    return merged


def is_mono(rpr):
    fonts = rpr.find(W + "rFonts") if rpr is not None else None
    name = (fonts.get(W + "ascii") or "") if fonts is not None else ""
    return any(m in name for m in ("Courier", "Consolas", "Mono", "Menlo"))


def make_run(proto, child, italic=False):
    r = el("r")
    rpr = copy.deepcopy(proto.find(W + "rPr"))
    if italic:
        rpr = el("rPr") if rpr is None else rpr
        for tag in ("i", "iCs"):
            for e in rpr.findall(W + tag):
                rpr.remove(e)
            rpr.append(el(tag))
        schema_order(rpr, RPR_ORDER)
    if rpr is not None:
        r.append(rpr)
    r.append(child)
    return r


def replace(run, new):
    for n in new:
        run.addprevious(n)
    run.getparent().remove(run)


def italicize_paragraph(p, judge):
    """Word can cut one word into several runs, so judge the text of the whole paragraph first."""
    for r in list(p.iter(W + "r")):  # one text per run
        kids = [k for k in r if local(k) != "rPr"]
        if len(kids) > 1 and all(local(k) in ("t", "tab", "br", "cr", "noBreakHyphen", "lastRenderedPageBreak") for k in kids):
            replace(r, [make_run(r, k) for k in kids])
    text, parts = "", []
    for r in p.iter(W + "r"):
        if next(a for a in r.iterancestors() if a.tag == W + "p") is not p:
            continue  # text in a text box: it has its own paragraph
        kids = [k for k in r if local(k) != "rPr"]
        if len(kids) == 1 and local(kids[0]) == "t" and kids[0].text:
            rpr = r.find(W + "rPr")
            if is_mono(rpr):
                text += "\ufffc" * len(kids[0].text)
            else:
                if not is_on(rpr, "i"):
                    parts.append((r, len(text), kids[0].text))
                text += kids[0].text
        elif kids and any(local(k) in ("tab", "br", "cr") for k in kids):
            text += "\n"
    found = spans(text, judge)
    for r, start, t in parts:
        new, pos = [], 0
        for s, e in found:
            s, e = max(s - start, 0), min(e - start, len(t))
            if s >= e:
                continue
            new += [(t[pos:s], False), (t[s:e], True)]
            pos = e
        if new:
            new.append((t[pos:], False))
            runs = []
            for part, italic in new:
                if part:
                    node = el("t")
                    node.text = part
                    node.set(XML_SPACE, "preserve")
                    runs.append(make_run(r, node, italic))
            replace(r, runs)
    return len(found)


def apply(pkg, cfg, judge=None):
    """Returns (number of phrases, the italic words)."""
    judge = judge or Judge(cfg["italic"]["words"])
    styles, body = pkg.styles_by_id(), pkg.body
    start, _ = first_chapter(body, styles)
    count = 0
    for block in list(body)[start:]:
        for p in list(block.iter(W + "p")):
            if not is_code(p, styles, cfg["code"]["styles"]):
                count += italicize_paragraph(p, judge)
    return count, sorted(judge.italic)
