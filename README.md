# Word Template Fill

**English** · [简体中文](README.zh-CN.md)

Give Codex a Word form, a report template, or a finished document you want to reuse. **Word Template Fill** turns your notes or draft into a new, editable DOCX. It keeps fixed fields in place and lets the body grow to fit the new content.

| Original template | Completed report |
| :---: | :---: |
| ![Blank bird survey with a site field, an observations prompt, and one data row](docs/template-en.png) | ![Willow Pond survey with two paragraphs and three species in the original table](docs/filled-en.png) |

In this fictional survey, one sample paragraph becomes two and one table row becomes three. Both pages were exported with LibreOffice. [Try the example](#reproduce-the-example) with the included files.

## Use it in Codex

Attach your template and source material, then tell Codex what can change. For example, try this with the [blank survey](examples/bird-survey-en.docx).

> Use `$word-template-fill` to complete the attached survey for Willow Pond on 16 May 2026. It was overcast. We saw 12 mallards feeding in the reeds on the east bank, one grey heron by the spillway, and six barn swallows skimming the open water. Write two short paragraphs, add one row per species, and keep the footer. Save a new DOCX.

| Task | What the skill does |
| --- | --- |
| Fill a form | Edits individual fields, text runs, and simple content controls while retaining labels and surrounding formatting. |
| Write a new report | Drafts the content first, then reuses the template’s headings, paragraph spacing, numbering, and image styles. |
| Format an existing draft | Borrows fonts and line spacing from matching text in the template. You can ask it to preserve every word. |
| Check the result | Verifies edits against the plan and checks rendered PDFs for missing text, font changes, and shifts in layout. |

## Install

The repository root is the skill folder. These commands install it in your [personal Codex skills directory](https://developers.openai.com/codex/skills/) on macOS or Linux. The examples were tested with Python 3.12.

```sh
mkdir -p "$HOME/.agents/skills"
git clone https://github.com/linxitian/word-template-fill.git "$HOME/.agents/skills/word-template-fill"
cd "$HOME/.agents/skills/word-template-fill"
python3 -m venv .venv
. .venv/bin/activate
python -m pip install -r requirements.txt
```

If Codex uses a different Python environment, ask it to run the scripts with `.venv/bin/python` in the skill folder. If the skill doesn’t appear, restart Codex and type `$word-template-fill`.

## Reproduce the example

Run these commands from the skill folder with the environment above active. The [edit plan](examples/bird-survey-en.json) contains the template’s SHA-256 digest, the fields to replace, the paragraphs to reuse, and the rows to add.

```sh
python scripts/template.py inspect examples/bird-survey-en.docx
python scripts/template.py fill examples/bird-survey-en.docx examples/bird-survey-en.json survey.docx
python scripts/template.py check examples/bird-survey-en.docx examples/bird-survey-en.json survey.docx
```

Open `survey.docx` to see the result. For this example, `check` should report only `word/document.xml` under `changed`. The script refuses to overwrite an existing output. For another template, run `inspect --json` and build a fresh plan from its digest and paragraph indices.

## Check the layout

Export the template and result to PDF with the same application and fonts, ideally in the Word or WPS environment where the file will be used. Review every page for clipped text, unexpected page breaks, and separated captions.

- [`visible.py`](scripts/visible.py) flags DOCX text that it can’t find in the exported PDF.
- [`layout.py`](scripts/layout.py) compares selected text positions, fonts, line spacing, and horizontal rules across PDFs.

`check` replays the plan and compares document parts. It cannot confirm that text is visible or that sensitive data has been removed. Replaced images can remain inside the DOCX package.

Use **DOCX** or **DOTX** as input. Convert legacy **DOC** files to a separate DOCX first and review the conversion. Use a native editor for signed, protected, or macro-enabled documents.

The [skill instructions](SKILL.md) and [detailed editing guide](references/operations.md) are in Chinese. The [English](examples/bird-survey-en.json) and [Chinese](examples/bird-survey-zh.json) plans demonstrate the same operations.

## Contributors

Created and maintained by [@linxitian](https://github.com/linxitian). Contributions are welcome. Please use fictional data in examples and bug reports.

## License

[MIT](LICENSE) © 2026 linxitian
