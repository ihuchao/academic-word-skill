# Academic Word Skill

**Professional academic Word formatting for AI agents.**

Create and refine editable DOCX files with academic typography, content-preserving formatting, and automated validation. The default profile pairs Chinese and Latin fonts for research reports, grant proposals and technical documents.

[中文说明](README_CN.md)

## Before and after

Both pages come from Microsoft Word. The skill changed the formatting of one public example in place in its XML, saving a separate DOCX. It did not regenerate the prose or illustration.

![First page before and after normalization](assets/before-after-overview.png)

The same comparison table keeps its text. The short category column gives more space to the longer explanations.

![Same heading and table at equal scale](assets/before-after-details.png)

## Why this skill?

Word can inherit a blue heading or a Latin font from several places. An agent identifies titles, captions and references. A Python script applies the same rules to Word styles and individual runs. You can review the plan, rerun it and compare both files.

## Key features

- Use native Title and Heading 1–3 styles. Keep existing written numbering.
- Create from structured blocks or normalize an existing document into a new file.
- Inspect font declarations, colors, styles, sections and media hashes.
- Choose three-line tables for results or thin grids for text-heavy comparisons.
- Protect selected colors. A formal-template flag copies the original unchanged for separate review.

## Installation

Windows PowerShell, Python 3.12 and Git. Run from a directory where the clone name is free.

```powershell
git clone --branch v0.1.0 https://github.com/ihuchao/academic-word-skill.git
cd academic-word-skill
python -m pip install -r requirements.txt
.\scripts\install.ps1
```

Use a dedicated Python environment and select that interpreter in your agent. The installer refuses an existing destination. To update, back up your existing directory, review local changes, and install into a vacant path. The [release ZIP](https://github.com/ihuchao/academic-word-skill/releases/tag/v0.1.0) also works. Extract it and run the last two commands from the extracted directory. It omits preview images, examples and tests. Use the repository for those.

[Codex](https://developers.openai.com/codex/skills/) discovers user skills under `~/.agents/skills`. Start a fresh session if the skill is missing. The scripts also run directly without an agent.

## Quick start

```text
$academic-word-skill
Format this Word document using the Academic-CN profile. Preserve the original content and save the formatted result as a new DOCX file.
```

## Supported formatting profiles

[Academic-CN](profiles/academic-cn.json) uses A4, 2.54 cm margins, 12 pt justified text, a two-character first-line indent and 1.5 line spacing. Headings are black. SimSun handles Chinese and Times New Roman handles Latin text and digits. Fonts are not bundled. Use the requested institutional template first.

## Create, normalize and audit

From the repository root, use fresh output names.

```powershell
python scripts/academic.py create examples/blocks.json created.docx
python scripts/academic.py normalize examples/research-report-before.docx formatted.docx --plan examples/plan.json
python scripts/academic.py audit formatted.docx audit.json
python -m unittest discover -s tests -v
```

The [plan](examples/plan.json) assigns paragraph roles by zero-based index including table paragraphs. Run audit again after editing the source. Audit JSON contains document text. Keep it private. See the [workflow notes](references/workflow.md).

## Examples

Download the [original](examples/research-report-before.docx) and [formatted copy](examples/research-report-after.docx). The example describes a fictional tabletop task. Its references are illustrative.

## Validation and limitations

The Windows test covers text order, table structure, media hashes, heading levels and repeat normalization. The example was exported with desktop Word and reviewed page by page. For your own document, export both files to PDF locally and compare headers, page breaks, figures, citations and table boundaries. The CLI does not run Word. An audit warning can reflect inherited formatting.

Review custom numbering, fields, floating objects, nested tables, revisions and mixed orientations manually. This tool does not migrate complex templates or sanitize documents. Other operating systems and agents have not been tested.

## License

[MIT](LICENSE). Install python-docx and lxml separately. No third-party skill code or fonts are bundled.
