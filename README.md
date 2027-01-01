# Academic Word Skill

**Professional academic Word formatting for AI agents.**

Create and refine editable DOCX files with academic typography, content-preserving formatting, and automated validation. The default profile pairs Chinese and Latin fonts for research reports, grant proposals and technical documents.

[中文说明](README_CN.md)

## Before and after

Original public, de-identified example rendered in Microsoft Word.

![Before and after](assets/before-after-overview.png)

![Details](assets/before-after-details.png)

## v0.2.0 · Academic-first typography

Academic-CN uses A4, SimSun and Times New Roman, black native headings, and three-line or grid tables. Normalize an existing DOCX in place within its XML and save a new file. Preserve figures, fields and citations.

### URLs and privacy

[Download the hyperlink example](examples/features/urls.docx). Set labels independently of targets. Read-only auditing distinguishes citations, tracking parameters and conversation URLs. Keep audit JSON private because it contains source text.

![Word links](assets/urls.png)

### Native mathematics

[Download the math example](examples/features/math.docx). Word scripts, OMML fractions, roots, matrices, integrals and numbered references remain editable.

![Word equations](assets/math.png)

### Configurable student theses

These editable generic templates use synthetic teaching data. Check your institution’s requirements before use. See the [configuration guide in Chinese](references/v02.md).

|Type|Generic template|Worked example|
|---|---|---|
|Undergraduate|[DOCX](templates/CN_Undergraduate_Generic-template.docx)|[DOCX](examples/theses/CN_Undergraduate_Generic.docx)|
|Master’s|[DOCX](templates/CN_Masters_Generic-template.docx)|[DOCX](examples/theses/CN_Masters_Generic.docx)|
|Doctoral|[DOCX](templates/CN_Doctoral_Generic-template.docx)|[DOCX](examples/theses/CN_Doctoral_Generic.docx)|
|Course paper|[DOCX](templates/CN_Course_Paper-template.docx)|[DOCX](examples/theses/CN_Course_Paper.docx)|

![Word thesis pages](assets/theses.png)

## Install and run

Use a Python 3.12 environment. Back up an older skill outside the skills folder first. Installation refuses overwrite. A [release ZIP](https://github.com/ihuchao/academic-word-skill/releases/tag/v0.2.0) is also available.

```powershell
git clone --branch v0.2.0 https://github.com/ihuchao/academic-word-skill.git
cd academic-word-skill
python -m pip install -r requirements.txt
.\scripts\install.ps1
python scripts/academic.py create examples/blocks.json report.docx
python scripts/academic.py audit report.docx audit.json
python scripts/academic.py normalize examples/research-report-before.docx formatted.docx --plan examples/plan.json
python scripts/academic.py thesis examples/thesis.json course.docx --profile CN_Course_Paper
python -m unittest discover -s tests -v
```

In a fresh Codex session:

```text
$academic-word-skill
Normalize my thesis with CN_Undergraduate_Generic. Preserve citations, equations and scripts. Check each rendered page.
```

The four templates, four thesis examples and two feature samples were rendered using Word. The CLI does not launch Office. Update fields in trusted files and inspect the rendered pages. Review revisions, floating objects and complex layouts manually. University_Custom requires explicit school settings. Only use clean with consent. It covers selected core author fields or tracking parameters on hyperlink relationships. See [workflow](references/workflow.md).

[MIT](LICENSE) · python-docx + lxml · No fonts bundled.
