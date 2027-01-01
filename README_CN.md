# Academic Word Skill

**面向 AI 智能体的学术 Word 排版工具**

适用于科研报告、项目申请书和正式技术文档。使用结构化输入新建文档，或在已有 DOCX 的 XML 上调整排版并另存副本。[English](README.md)

## 原稿与排版结果

以下为原有脱敏公开示例的 Word 实际渲染。

![Before and after](assets/before-after-overview.png)

![Details](assets/before-after-details.png)

## v0.2.0 · 学术排版与内容保护

默认使用 A4、宋体与 Times New Roman、黑色原生标题和三线表或细网格表。按段落角色规范化已有 DOCX，保留图表、字段与引用。优先遵循正式模板。

### 链接与隐私

[下载链接样张](examples/features/urls.docx)。链接标签与目标可分别指定。隐私审计区分正常引用、跟踪参数和会话地址。默认只读，报告含原文，请留在本地。

![Word links](assets/urls.png)

### 原生数学排版

[下载数学样张](examples/features/math.docx)。上下标、分式、根式、矩阵、积分及交叉引用可在 Word 中编辑。

![Word 公式](assets/math.png)

### 学生论文

下列通用模板均可编辑，不代表任何学校的正式要求。样例使用虚构教学数据。自定义规则见 [配置指南](references/v02.md)。

|类型|通用模板|完整样例|
|---|---|---|
|本科|[DOCX](templates/CN_Undergraduate_Generic-template.docx)|[DOCX](examples/theses/CN_Undergraduate_Generic.docx)|
|硕士|[DOCX](templates/CN_Masters_Generic-template.docx)|[DOCX](examples/theses/CN_Masters_Generic.docx)|
|博士|[DOCX](templates/CN_Doctoral_Generic-template.docx)|[DOCX](examples/theses/CN_Doctoral_Generic.docx)|
|课程论文|[DOCX](templates/CN_Course_Paper-template.docx)|[DOCX](examples/theses/CN_Course_Paper.docx)|

![Word thesis pages](assets/theses.png)

## 安装和调用

在独立 Python 3.12 环境中执行。安装程序拒绝覆盖现有目录，升级前先将旧版备份到技能目录之外。也可下载 [安装包](https://github.com/ihuchao/academic-word-skill/releases/tag/v0.2.0)。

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

在新 Codex 会话中输入：

```text
$academic-word-skill
请按照本科毕业论文模板规范化这份 Word，保留全部正文、参考文献、公式及上下标，并完成实际渲染检查。
```

Word 实际渲染覆盖四份模板、四份论文样例及链接和数学样张。CLI 本身不启动 Word。对可信文件更新目录和域后检查分页。复杂校版、修订、浮动对象仍需人工复核。未经授权不要清理隐私信息。详见[流程](references/workflow.md)。

[MIT](LICENSE) · python-docx + lxml · No fonts bundled.
