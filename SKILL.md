---
name: academic-word-skill
description: "Version 0.2.0. Format student theses, native equations and hyperlinks. Audit DOCX privacy. Create, normalize and audit Chinese academic Word DOCX reports, research proposals and formal technical documents. 用于科研报告、项目申请书、正式技术文档的黑白学术排版、宋体与 Times New Roman 混排、规范标题、表格与 Word 版式审计。"
---

# Academic Word v0.2.0

优先使用用户指定的正式模板。不要改写正文、事实、标点、引用或编号。分析内容后把角色映射交给脚本，不要从纯文本重建已有 DOCX。默认不上传文件。

1. 查阅 references/workflow.md。确认输入、输出及需保护的标记。用户只要求审计时仅运行 audit。
2. 选择安装了 python-docx 和 lxml 的 Python 3.10+。以下命令从技能目录执行，参数路径用绝对路径。禁止覆盖已有文件。
3. 运行 `python scripts/academic.py audit input.docx baseline.json`。依据 paragraphs 中的索引和原生样式判断语义。将不明确的段落保留，表格按信息密度选型。保留已有手写编号和 numPr。不要给有手写编号的标题再编号。
4. 对已有文档运行 `python scripts/academic.py normalize input.docx output.docx --plan plan.json`。对新稿运行 `python scripts/academic.py create blocks.json output.docx`。默认配置在 profiles/academic-cn.json。
5. 审计输出，比较文本顺序、表格网格与合并、公式、域、引用、图像和关系。用本地 Word 只读导出 PDF 并检查每一页。只将确认完好的新文件交付。标明未完成的核验或不支持的结构。

6. 处理论文、公式、网址或隐私时先读 references/v02.md。现有论文用 normalize --profile CN_Undergraduate_Generic 等。新论文用 thesis examples/thesis.json 新文件.docx --profile CN_Course_Paper，按实际内容替换输入，禁止将演示结论带入真实论文。
7. 默认只读检查隐私。只有用户明确授权指定范围才用 clean。禁止自动打开外链，不更新不可信域。只在本地保存审计与渲染材料。区分结构验证和真实 Word 导出。
