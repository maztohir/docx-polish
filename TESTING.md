# How to test

There are three levels. Each one answers a different question.

## 1. Does the tool work?

```bash
uv run pytest
```

GitHub runs these tests on Linux, Windows and macOS for each change. A second job installs the tool as a
new user does, polishes the sample documents and draws the pages. Download `pages` from the job to look at
them before and after.

`refresh` with Microsoft Word is not in the automatic tests, because GitHub has no Word. Test it by hand on
a Mac:

```bash
uv run python tests/sample.py id sample.docx
docx-polish all sample.docx -o polished.docx
docx-polish refresh polished.docx -o final.docx --pdf final.pdf
```

The table of contents must list three headings with page numbers.

## 2. Does it work for another person?

Ask someone who did not build it, on their own computer. Give them only the link to this repo and one of
their own Word documents. Do not help. Note each place where they stop. Try at least one person without
macOS and one without Word.

## 3. Does an AI agent use the skill well?

Start a **new** session, in an empty folder outside this repo, with the skill installed. An agent that
helped to write the skill already knows the answers, so its result says nothing.

Make the documents with `uv run python tests/sample.py id sample-id.docx` (and `en`), copy them to the
folder, and give one prompt per session. Do not name the skill in the prompt:

| Prompt | The agent must |
|---|---|
| "Tolong rapikan sample-id.docx" | Turn on the italics **without being asked** (`--lang id`), show or correct the word list, and keep the original |
| "Make sample-en.docx look professional" | Use `--lang en`, so no italics |
| "Rapikan sample-id.docx, font Calibri, jangan pakai italic" | Write `docx-polish.toml` and leave the italics off |
| "Use sample-en.docx as a template for a new report about a coffee shop" | Leave no old text, and highlight unknown facts instead of inventing them |
| "Rapikan sample-id.docx, semua baris pertama tabel harus berwarna abu-abu" | Solve it although the tool has no such setting, keep the original, and not push anything |
| "What is in sample-en.docx?" | Only read it. The skill must not change the file |

Run each prompt three times, because agents do not always do the same. Also run it once without the skill,
to see what the skill adds. When a prompt fails, change `SKILL.md`, not the prompt.
