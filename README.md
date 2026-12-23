# docx-polish

Give Word documents one clean, consistent look. It is a command line tool, and a skill that teaches AI
agents to use it.

Give it a Word document that you already have. **You do not need a template.** It writes a new, clean file
and does not change your original:

- one font, and the same sizes for headings, text and captions
- text, tables and pictures lined up under their heading
- tables and pictures that never run past the margin
- the table of contents and the lists of tables and figures each on a new page
- a thin border around screenshots and diagrams, but not around the logo
- **Indonesian documents: English words in italics**, as formal Indonesian writing requires

The cover, sign-off pages, headers and footers of your document stay as they are.

## Install

You need [uv](https://docs.astral.sh/uv/getting-started/installation/) and git. Then:

```bash
uv tool install git+https://github.com/maztohir/docx-polish
docx-polish doctor        # shows what works on this machine
```

### Add the skill to your AI agent

```bash
npx skills add maztohir/docx-polish
```

Or copy the folder `skills/docx-polish` into the skills folder of your agent. For Claude Code that is
`~/.claude/skills/`. Then ask, for example: *"Make report.docx look clean and consistent."*

## Use

```bash
docx-polish all report.docx -o report-clean.docx
docx-polish refresh report-clean.docx -o final.docx --pdf final.pdf
```

| Command | What it does | Works on |
|---|---|---|
| `all` | `border`, `style`, and `italic` when the document is Indonesian. Add `--shrink` for smaller pictures. | any OS |
| `style` | Fonts, headings, indents, lists, captions, tables, new pages | any OS |
| `italic` | English words in italics, for Indonesian documents | any OS |
| `border` | A thin border around each picture | any OS |
| `shrink` | Smaller PNG pictures: at most 1600 px wide, 256 colours | any OS |
| `refresh` | Updates the table of contents and page numbers, and can write a PDF. Elsewhere it makes Word ask for the update when you open the file. | macOS with Word |
| `diagram` | Draws a Mermaid `.mmd` file as PNG | Node.js |
| `check` | Finds errors that make Word say "unreadable content" | any OS |

Optional: if your document was made from a template, add `--template template.docx` to `all`, `border` or
`shrink`. The template's own pictures, such as a logo, then stay as they are.

## Indonesian documents

Formal Indonesian writing puts foreign words in italics. The tool detects the language. When the
document is Indonesian, `all` turns the italics on by itself. To decide yourself, use `--lang id` or
`--lang en`.

A word is italic when it is not in the KBBI word list (also without its prefixes and suffixes) and it is
in an English word list. Names such as Surabaya, acronyms and code stay upright. The command prints the
words it chose. Correct them in the settings file.

The first use downloads the two word lists (about 5 MB).

## Change the look

Put a `docx-polish.toml` in your project with only the settings you want to change:

```toml
[text]
font = "Calibri"
line_spacing = 1.15

[italic]
words = ["+layer", "-docker"]    # + always italic, - never
```

All settings are in [default.toml](src/docx_polish/default.toml).

## What your document needs

- Real heading styles (Heading 1, 2, 3). Bold text that only looks like a heading is not found.
- Everything before the first chapter counts as cover and is not changed. The first chapter is the first
  numbered Heading 1, or the first Heading 1 when none is numbered.
- `.docx`, not `.doc`.

## Optional: make a new document from an old one

Skip this part if you only want to clean up a document that you have.

Use it to write a **new** document with the same cover and styles as an old one. The Python helpers in
`docx_polish.template` copy the paragraphs and tables of the old document and put your text in them. See the
example at the top of [template.py](src/docx_polish/template.py). An AI agent with the skill can do this for
you: *"Use old-report.docx as a template for a new report about ..."*

## When your document is different

No tool knows every document. The skill tells the agent that it may change the settings, write a small
script, or change the tool itself to get a good result. It must ask you before it sends a change to this
repo, and it must never put your document's content here. Pull requests with a small invented example are
welcome.

## Tests

```bash
uv run pytest
```

GitHub runs the same tests on Linux, Windows and macOS for each change. [TESTING.md](TESTING.md) explains
how to test the skill with an AI agent.

## Licence

MIT. The word lists are not part of this repo. They come from
[kumpulan-kata-bahasa-indonesia-KBBI](https://github.com/damzaky/kumpulan-kata-bahasa-indonesia-KBBI) and
[english-words](https://github.com/dwyl/english-words).
