# Installation

## 1. Clone

```powershell
git clone <repo-url>
cd word-mathtype-docx
```

## 2. Install Local Dependencies

Install:

- Microsoft Word desktop
- MathType
- Python 3.11+
- LibreOffice
- Poppler or another provider of `pdftoppm`
- A local `word-mathtype-mcp` checkout

Confirm:

```powershell
& 'C:\Program Files\LibreOffice\program\soffice.com' --headless --version
Get-Command pdftoppm
```

Confirm MathType OLE registration:

```powershell
Get-Item 'Registry::HKEY_CLASSES_ROOT\Equation.DSMT4'
```

## 3. Configure MCP Path

```powershell
$env:WORD_MATHTYPE_MCP_ROOT = "C:\path\to\word-mathtype-mcp"
```

Persist it if desired:

```powershell
[Environment]::SetEnvironmentVariable(
  'WORD_MATHTYPE_MCP_ROOT',
  'C:\path\to\word-mathtype-mcp',
  'User'
)
```

## 4. Build the Injector

Read `scripts/MathTypeOleInjector.cs`, then build:

```powershell
.\scripts\build_injector.ps1
```

The script prints a SHA256 hash. Keep it for your local records.

## 5. Validate the Skill

```powershell
python C:\Users\<you>\.codex\skills\.system\skill-creator\scripts\quick_validate.py .
python -m py_compile .\scripts\prepare_mathtype_ole_formulas.py .\scripts\prepare_inline_mathtype_ole_formulas.py .\scripts\extract_mathtype_previews.py
```

## Notes

The inline conversion script is a template. Review `_targets()` before using it
on a new manuscript.

