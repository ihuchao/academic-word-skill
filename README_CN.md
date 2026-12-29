# Academic Word Skill

**面向 AI 智能体的学术 Word 排版工具**

适用于科研报告、项目申请书和正式技术文档。使用结构化输入新建文档，或在已有 DOCX 的 XML 上调整排版并另存副本。[English](README.md)

## 前后对比

同一份公开示例由 Microsoft Word 实际渲染。左侧是原稿，右侧是 normalize 输出。

![首页](assets/before-after-overview.png)

![相同比例的章节和表格](assets/before-after-details.png)

## 为什么使用这个技能

标题颜色、字号和字体可能同时来自样式与直接格式。智能体先判断标题、图注和来源，脚本按同一套规则处理。保留角色映射后，可重复执行并检查文字与结构。

## 主要功能

- 支持原生标题和手写编号，保留图像和正文顺序。
- 结果表可用三线表，长文本比较表可用细网格。
- 审计段落、样式、颜色和媒体哈希。支持保留指定颜色。
- 正式模板优先。formal_template 开关按原样复制，不自动迁移复杂模板。

## 安装

Windows PowerShell、Python 3.12 和 Git。建议使用独立 Python 环境。

```powershell
git clone --branch v0.1.0 https://github.com/ihuchao/academic-word-skill.git
cd academic-word-skill
python -m pip install -r requirements.txt
.\scripts\install.ps1
```

安装脚本遇到已有目录会退出。更新前请先备份并核对本地更改，在目标位置空出后再安装。[发布包](https://github.com/ihuchao/academic-word-skill/releases/tag/v0.1.0) 解压后执行最后两行即可。精简包不含示例、预览及测试，完整演示请用仓库。Codex 用户技能路径为 `~/.agents/skills`。如果当前会话还没识别，请新开会话并指定已安装依赖的 Python。

## 快速开始

```text
$academic-word-skill
使用 academic-word-skill 将这份 Word 按照默认学术排版规范进行优化，保留全部原始内容，并另存为新版本。
```

## 默认规范

[Academic-CN](profiles/academic-cn.json) 使用 A4、四边 2.54 cm 页边距、宋体与 Times New Roman、黑色标题、正文 12 pt、两端对齐、首行两字符和 1.5 倍行距。字体需自行安装。

## 新建、规范化与审计

从完整仓库根目录运行，输出文件名不能已存在。

```powershell
python scripts/academic.py create examples/blocks.json created.docx
python scripts/academic.py normalize examples/research-report-before.docx formatted.docx --plan examples/plan.json
python scripts/academic.py audit formatted.docx audit.json
python -m unittest discover -s tests -v
```

[段落角色](examples/plan.json) 从 0 编号，包含表格段落。源文件内容变动后请重新审计。审计 JSON 含正文，勿公开。详见[工作流](references/workflow.md)。

## 示例

下载[原稿](examples/research-report-before.docx)和[排版稿](examples/research-report-after.docx)。桌面操作情境和引用条目仅供演示。

## 验证与限制

Windows 测试核对文字、表格、插图、标题及重复排版。示例已用 Word 导出 PDF 逐页检查。CLI 不会自动启动 Word。用户需另行导出并核对分页、字体、题注、页眉页脚和表格。审计提示需结合继承样式判断。修订、浮动对象、复杂域、嵌套表格及横竖混排需人工核验。工具不负责匿名化。其他系统及智能体尚未实测。

## 许可

[MIT](LICENSE)。依赖单独安装，未捆绑其他技能代码或字体。
