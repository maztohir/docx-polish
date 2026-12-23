# docx-polish

Give Word documents one clean, consistent look. It is a command line tool, and a skill that teaches AI
agents to use it.

You write plain content on top of any Word template. `docx-polish` then fixes the look in one step:

- one font, and the same sizes for headings, text and captions
- text, tables and pictures lined up under their heading
- tables and pictures that never run past the margin
- the table of contents and the lists of tables and figures each on a new page
- a thin border around screenshots and diagrams, but not around the logo
- **Indonesian documents: English words in italics**, as formal Indonesian writing requires

The cover, sign-off pages, headers and footers of your template stay as they are.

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

Add `--template template.docx` to `all`, `border` or `shrink` to leave the template's own pictures alone.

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

## Fill a template from Python

`docx_polish.template` has helpers to copy a template's own paragraphs and tables and put your text in
them. See the example at the top of [template.py](src/docx_polish/template.py).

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
