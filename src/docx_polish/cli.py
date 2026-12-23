"""The docx-polish command."""
import argparse
import shutil
import sys
import zipfile
from pathlib import Path

from . import __version__, check, config, diagram, images, italic, refresh, style
from .ooxml import Package


def run_style(pkg, cfg, a):
    print("style:", ", ".join(f"{k} {v}" for k, v in style.apply(pkg, cfg).items() if v))


def run_italic(pkg, cfg, a):
    lang = a.lang or cfg["language"]
    how = "set"
    if lang == "auto":
        lang, how = italic.language(pkg.body, pkg.styles_by_id(), cfg["code"]["styles"]), "detected"
    if lang != "id":
        print(f"italic: skipped, the language is {lang} ({how}). For an Indonesian document add: --lang id")
        return
    count, words = italic.apply(pkg, cfg)
    print(f"italic: language id ({how}), {count} phrases. Check these words: {', '.join(words) or '-'}")


def run_border(pkg, cfg, a):
    added, skipped = images.border(pkg, cfg, a.template)
    print(f"border: {added} added, {skipped} skipped")


def run_shrink(pkg, cfg, a):
    done, kept = images.shrink(pkg, cfg, a.template)
    print(f"shrink: {done} pictures made smaller, {kept} kept")


def edit(*steps):
    def command(a):
        cfg = config.load(a.config)
        if a.lang:
            cfg["language"] = a.lang
        if cfg["language"] not in ("auto", "id", "en"):
            raise ValueError('language must be "auto", "id" or "en"')
        pkg = Package(a.input)
        for step in steps:
            step(pkg, cfg, a)
        if getattr(a, "shrink", False):
            run_shrink(pkg, cfg, a)
        pkg.save(a.output)
        print("written", a.output)
        return report(a.output)
    return command


def report(path):
    found = check.problems(path)
    for f in found:
        print("problem:", f)
    print("check:", f"{len(found)} problems" if found else "ok")
    return 1 if found else 0


def do_refresh(a):
    if refresh.has_word():
        n = refresh.with_word(a.input, a.output, a.pdf)
        print(f"refresh: Word updated {n} fields. Written {a.output}" + (f" and {a.pdf}" if a.pdf else ""))
    elif a.pdf:
        raise RuntimeError("--pdf needs macOS with Microsoft Word")
    else:
        refresh.on_open(a.input, a.output)
        print(f"refresh: no Microsoft Word for macOS here. Written {a.output}.\n"
              "The page numbers are NOT updated yet. Open the file in Word, press Yes to update the fields, and save it.")
    return 0


def do_diagram(a):
    out = a.output or str(Path(a.input).with_suffix(".png"))
    diagram.draw(a.input, out)
    print("written", out)
    return 0


def do_doctor(a):
    rows = [("style, italic, border, shrink, check", True, "ready"),
            ("refresh with new page numbers, and PDF", refresh.has_word(), "needs macOS with Microsoft Word"),
            ("diagram", bool(shutil.which("npx")), "needs Node.js"),
            ("word lists for italic", all((italic.cache_dir() / n).exists() for n in italic.LISTS),
             "downloaded at the first use, needs internet once")]
    print("docx-polish", __version__)
    for name, ok, note in rows:
        print(f"[{'ok' if ok else '--'}] {name}" + ("" if ok else f": {note}"))
    return 0


def parser():
    p = argparse.ArgumentParser(prog="docx-polish", description="Give Word documents one clean, consistent look.")
    p.add_argument("--version", action="version", version=__version__)
    sub = p.add_subparsers(dest="command", required=True)

    def add(name, func, text, *, look=True, output=True):
        s = sub.add_parser(name, help=text, description=text)
        s.add_argument("input")
        if output:
            s.add_argument("-o", "--output", required=output is True, help="the file to write")
        if look:
            s.add_argument("--config", help="settings file (default: docx-polish.toml in this folder, if any)")
            s.add_argument("--template", help="the template: its pictures, such as a logo, stay as they are")
            s.add_argument("--lang", choices=["auto", "id", "en"], help="document language; id turns on italics for English words")
        s.set_defaults(func=func)
        return s

    s = add("all", edit(run_border, run_style, run_italic), "border + style, and italic when the document is Indonesian")
    s.add_argument("--shrink", action="store_true", help="also make the pictures smaller")
    add("style", edit(run_style), "fonts, headings, indents, lists, captions, tables, new pages")
    add("italic", edit(run_italic), "English words in italics, for Indonesian documents")
    add("border", edit(run_border), "a thin border around each picture")
    add("shrink", edit(run_shrink), "make PNG pictures smaller")
    s = add("refresh", do_refresh, "update the table of contents and page numbers with Microsoft Word", look=False)
    s.add_argument("--pdf", help="also write a PDF")
    add("check", lambda a: report(a.input), "find errors that Word would complain about", look=False, output=False)
    add("diagram", do_diagram, "draw a Mermaid .mmd file as PNG", look=False, output="optional")
    s = sub.add_parser("doctor", help="show what works on this machine")
    s.set_defaults(func=do_doctor)
    return p


def main(argv=None):
    a = parser().parse_args(argv)
    try:
        return a.func(a)
    except (OSError, ValueError, RuntimeError, zipfile.BadZipFile) as e:
        print("error:", e, file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
