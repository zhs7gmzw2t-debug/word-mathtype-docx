# Word MathType DOCX 中文说明

这是一个用于 Word 论文公式处理的 Codex Skill 和配套脚本集合。它的目标不是把公式做成“看起来像公式”的图片，而是尽量把 `.docx` 中的 Word 原生公式转换为可编辑、可检查、可交付的 MathType `Equation.DSMT4` OLE 对象。

## 适用场景

- 论文、报告或交付文档中需要把 Word 原生公式转换为 MathType 公式。
- 需要在导出 PDF 前检查公式是否错位、乱码或渲染异常。
- 正文段落里有参数、不等式、变量符号等 inline 数学片段，需要按白名单转换。
- 需要批量抽取 MathType 预览图，快速做公式级视觉 QA。

## 主要能力

- 从 `.docx` 中提取 Word OMML 公式。
- 通过本地 `word-mathtype-mcp` 将 OMML 转换为 MathML。
- 在注入 MathType 前修复常见 MathML 结构问题，例如隐式乘法和投影算子下标。
- 通过 Word COM 插入 MathType OLE 对象。
- 可选地按人工审核过的白名单转换正文 inline 数学片段。
- 抽取嵌入的 MathType 预览图，便于逐个检查公式效果。
- 使用 LibreOffice 和 Poppler 将整篇 DOCX 渲染为 PDF/PNG，用于页面级 QA。

## 不适合做什么

- 这不是官方 MathType SDK 宏模板流程。
- 这不是纯 OpenXML 的 MathType 转换器。
- 这不会自动、无风险地识别所有正文数学片段。
- 这不应当用于处理不可信的 Office 文档、宏文档或未经审核的 TSV/MathML 输入。

## 安全说明

仓库默认不提供预编译的 `MathTypeOleInjector.exe`。请先阅读 `scripts/MathTypeOleInjector.cs`，再在本机编译：

```powershell
.\scripts\build_injector.ps1
```

建议只处理可信来源的 `.docx` 文件，不要处理 `.docm`、`.dotm` 或来源不明的输入文件。更多细节见 [SECURITY.md](SECURITY.md)。

## 环境要求

- Windows
- Microsoft Word 桌面版，并可使用 COM 自动化
- 已安装 MathType，且 `Equation.DSMT4` 已注册
- Python 3.11+
- 本地 `word-mathtype-mcp` checkout
- LibreOffice，用于渲染检查
- Poppler `pdftoppm`，用于 PDF 转 PNG

设置 `word-mathtype-mcp` 路径：

```powershell
$env:WORD_MATHTYPE_MCP_ROOT = "C:\path\to\word-mathtype-mcp"
```

也可以在运行 `prepare_mathtype_ole_formulas.py` 时传入 `--mathtype-mcp-root`。

## 最小使用流程

```powershell
$skill = Resolve-Path .
$source = "input.docx"
$output = "output_mathtype.docx"

python "$skill\scripts\prepare_mathtype_ole_formulas.py" `
  --source $source `
  --count 999 `
  --formulas-file ".gate\mathtype_formulas.tsv" `
  --manifest-file ".gate\mathtype_manifest.json" `
  --mathtype-mcp-root $env:WORD_MATHTYPE_MCP_ROOT

& "$skill\scripts\MathTypeOleInjector.exe" `
  --replace-docx $source `
  --output-docx $output `
  --formulas-file ".gate\mathtype_formulas.tsv"
```

正文 inline 数学转换是可选功能。使用前必须先检查并改写 `scripts/prepare_inline_mathtype_ole_formulas.py` 中的目标白名单，避免误替换普通文字。

## 推荐 QA 流程

1. 先检查生成清单，确认公式数量和转换目标符合预期。
2. 抽取 MathType 预览图，人工检查公式结构、上下标、分式和长公式。
3. 渲染整篇 DOCX 为 PDF/PNG，检查页面级效果。
4. 确认 Word 原生公式是否已经按预期替换为 MathType OLE 对象。

## 通用性与边界

核心公式转换流程对 Word 原生 OMML 公式相对通用；但正文 inline 数学没有天然结构边界，必须结合具体稿件做白名单。对于新论文或新符号体系，建议先小范围试跑，再补充 MathML normalization 规则。

## 许可证

本项目使用 MIT License，见 [LICENSE](LICENSE)。
