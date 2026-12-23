---
name: docx-polish
description: Give Word documents (.docx) a clean, consistent, professional look with the docx-polish command - fonts, numbered headings, nested indents, captions, tables, picture borders, table of contents and PDF. In Indonesian documents it also puts English words in italics. Use when someone wants to format, tidy, standardize or finalize a .docx, build a formal Word document from a template, or italicize English or foreign words (kata asing dicetak miring, rapikan dokumen Word).
---

# docx-polish

Keep content and look apart. Write plain content on top of a template, then let the tool apply the look.
Do not set fonts, sizes or indents by hand: the tool replaces them.

## Set up

Run `docx-polish doctor`. If the command is missing, install it (needs uv and git):

```bash
uv tool install git+https://github.com/maztohir/docx-polish
```

If you may not install tools, put `uvx --from git+https://github.com/maztohir/docx-polish` before each
command.

## Rule: italics in Indonesian documents

**When the document is in Indonesian, italics for English words must be ON, also when the user does not
ask for it.** Formal Indonesian writing requires it.

- Pass the language yourself: `--lang id` for an Indonesian document, `--lang en` for an English one. You
  can read the document, so do not leave it to the automatic detection.
- An Indonesian document with many English terms is still Indonesian.
- Never use `--lang id` on an English document: almost every word becomes italic.
- Turn it off in an Indonesian document only when the user says so (`--lang en`).
- Read the list of words that the command prints. For a wrong word, add a correction to
  `docx-polish.toml` and run again **from the original file**: `"-word"` is never italic (names, product
  names), `"+word"` is always italic.

## Polish a document

1. Look at the document first: its language, whether it uses real Heading styles, and what is on the cover.
2. Never write over the user's original. Write a new file:

   ```bash
   docx-polish all in.docx -o polished.docx --lang id        # or --lang en
   ```

   Add `--template template.docx` when the document comes from a template, so its logo gets no border.
   Add `--shrink` only when the user wants a smaller file: it lowers the picture quality.
3. Update the table of contents and page numbers:

   ```bash
   docx-polish refresh polished.docx -o final.docx --pdf final.pdf
   ```

   Without macOS and Word, leave out `--pdf`. The page numbers are then not updated. Tell the user to
   open the file in Word, press Yes to update the fields, and save it.
4. Look at the result. Turn the PDF pages into pictures and check them, above all pages with tables,
   pictures and lists. "check: ok" means that the file is valid, not that it looks good.

`--shrink`, `--template` and `--config` also work with the single commands `style`, `italic`, `border`
and `shrink`, where they make sense. Run `docx-polish <command> --help`.

## If the result looks wrong

- **Nothing changed, or "no Heading 1-3 styles":** the headings are only bold text. Give them the real
  Heading 1, 2 and 3 styles (with python-docx), then run again.
- **The first chapter did not change:** everything before the first *numbered* Heading 1 counts as cover.
  Number that heading too.
- **A different look is wanted:** write only the changed settings in `docx-polish.toml` in the working
  folder:

  ```toml
  [text]
  font = "Calibri"
  size = 11
  line_spacing = 1.15

  [headings]
  nested = false        # all text starts at the left margin

  [headings.1]
  size = 14

  [italic]
  words = ["+layer", "-docker"]
  ```

  Other sections: `lists.indent`, `captions.size`, `captions.labels`, `tables.restyle`,
  `pages.new_page_before`, `code.styles`, `pictures.border`, `pictures.max_width_px`,
  `cleanup.drop_full_paragraph_emphasis`. Sizes are in points.
- **Word says "unreadable content":** run `docx-polish check file.docx`.

## Build a document from a template

Use this when the user has a good earlier document and wants a new one with the same cover and styles.

1. Keep the content in its own text file (Python or Markdown), and the build in a script. A later change is
   then an edit and a rebuild.
2. In the script, open the template with python-docx and use `docx_polish.template`:

   ```python
   # run: uv run --with git+https://github.com/maztohir/docx-polish python build.py
   import docx
   from docx_polish import template as t

   d = docx.Document("template.docx")
   t.outline(d)                      # prints number, kind, style and text of each block: pick prototypes
   b = t.blocks(d)
   h1, body, table = b[12], b[13], b[20]
   new = [
       t.clone(h1, "Scope"),
       t.clone(body, "The project starts on [[start date]]."),   # [[...]] is highlighted in yellow
       t.caption(body, "Table", 1, "Modules"),                   # "Tabel" in Indonesian
       t.fill_table(t.clone(table), [["Orders", "Create and approve"], ["Reports", "Export"]]),
   ]
   t.replace_blocks(d, 12, new)      # removes block 12 and everything after it, then adds the new blocks
   d.save("raw.docx")
   ```

3. Search the result for text from the old document: cover, headers, footers, text boxes and file
   properties. None of the old project may stay.
4. Never invent a name, date or number. Write it as `[[what is missing]]` and tell the user.
5. Run `docx-polish all raw.docx -o polished.docx --template template.docx --lang ...`, then `refresh`.

## Diagrams

Write the diagram as Mermaid text and draw it (needs Node.js):

```bash
docx-polish diagram flow.mmd -o flow.png
```
