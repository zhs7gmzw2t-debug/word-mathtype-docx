# Word MathType DOCX

[中文说明](README.zh-CN.md)

Codex skill and helper scripts for converting Word native equations in `.docx`
files into editable MathType `Equation.DSMT4` OLE objects, with structural and
rendered-output QA.

## What This Does

- Extracts Word OMML equations from `.docx`.
- Converts OMML to MathML through a local `word-mathtype-mcp` checkout.
- Applies known MathML repairs, including implicit multiplication and projection
  subscript fixes.
- Uses Word COM to insert MathType OLE objects.
- Optionally replaces curated inline prose math through a reviewed whitelist.
- Extracts embedded MathType previews for quick visual inspection.
- Uses LibreOffice plus Poppler to render full-page PNG/PDF QA.

## What This Does Not Do

- It is not an official MathType SDK macro/template workflow.
- It does not execute Word macros.
- It does not provide a pure OpenXML-only MathType converter.
- It does not safely infer all inline prose math automatically.

## Safety Model

The repository intentionally does not ship `MathTypeOleInjector.exe`. Build it
locally from `scripts/MathTypeOleInjector.cs` after reading the source:

```powershell
.\scripts\build_injector.ps1
```

Only process trusted `.docx` files. Do not run this pipeline on untrusted Office
documents, `.docm`, `.dotm`, or unreviewed TSV/MathML input.

See [SECURITY.md](SECURITY.md) for details.

## Requirements

- Windows
- Microsoft Word desktop with COM automation
- MathType installed and `Equation.DSMT4` registered
- Python 3.11+
- Local `word-mathtype-mcp` checkout
- LibreOffice for render QA
- Poppler `pdftoppm` for PDF rasterization

Set the MCP path with either:

```powershell
$env:WORD_MATHTYPE_MCP_ROOT = "C:\path\to\word-mathtype-mcp"
```

or pass `--mathtype-mcp-root` to `prepare_mathtype_ole_formulas.py`.

## Minimal Workflow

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

Inline prose math conversion is opt-in. Review and adapt
`scripts/prepare_inline_mathtype_ole_formulas.py` before use.

## Validated Local Baseline

On the originating Windows machine:

- 23 Word equations converted in about 15 seconds.
- 102 total MathType OLE objects converted in about 33-39 seconds.
- 102 preview images extracted in about 1-2 seconds.
- A 7-page DOCX rendered to PDF plus PNG pages in about 9 seconds.

These timings are machine and document dependent.

## License

MIT. See [LICENSE](LICENSE).

