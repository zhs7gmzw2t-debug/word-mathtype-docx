---
name: word-mathtype-docx
description: Convert Word DOCX equations to real MathType OLE objects, fix common OMML-to-MathML defects, convert curated inline math text, extract MathType previews, and render-check DOCX/PDF output. Use when working on Word formula conversion, MathType, Equation.DSMT4, OMML/oMath, inline parameters or inequalities in prose, DOCX formula QA, or LibreOffice render verification.
---

# Word MathType DOCX

## Purpose

Use this skill for Windows Word documents where formulas must become editable MathType objects instead of Word native OMML, images, or plain text.

The proven local pipeline is:

1. Start from a DOCX that contains correct Word native equations.
2. Extract OMML equations and convert them to MathML.
3. Normalize MathML defects before handing formulas to MathType.
4. Inject `Equation.DSMT4` OLE objects through Word COM.
5. Optionally replace curated inline prose math such as `M1`, `c2<=c1`, `V_D>=V_G`.
6. Verify by DOCX structure counts, MathType preview extraction, and full-page render QA.

## Local Preconditions

Before conversion, check:

- MathType is installed and `HKEY_CLASSES_ROOT\Equation.DSMT4` exists.
- Word desktop COM automation is available.
- LibreOffice is installed and `soffice.com --headless --version` works.
- `render_docx.py` uses a valid Windows `UserInstallation` URI, `file:///C:/...`, not `file://C:\...`.
- `pdftoppm` is available for PDF-to-PNG rasterization.

If LibreOffice shows `bootstrap.ini damaged`, first test:

```powershell
& 'C:\Program Files\LibreOffice\program\soffice.com' --headless --version
```

If that works, the usual cause is an invalid `-env:UserInstallation=file://C:\...` argument. Patch the renderer to use `Path(path).resolve().as_uri()` or remove the argument for diagnosis.

## Scripts

Scripts are under this skill's `scripts/` directory:

- `prepare_mathtype_ole_formulas.py`: extract DOCX Word equations and produce `index<TAB>MathML<TAB>base64` rows for OLE injection.
- `MathTypeOleInjector.cs`: source for the injector that inserts formulas as `Equation.DSMT4` objects.
- `build_injector.ps1`: compile `MathTypeOleInjector.cs` locally and print a SHA256 hash.
- `prepare_inline_mathtype_ole_formulas.py`: example curated inline-math TSV generator for the validated supply-chain/game-theory paper style.
- `extract_mathtype_previews.py`: extract MathType WMF previews from DOCX and build a montage.

The inline script is intentionally conservative and paper-pattern-specific. Treat it as a template: inspect and adapt `_targets()` before using it on unrelated documents.

Do not treat a prebuilt `MathTypeOleInjector.exe` as trusted. For open-source use, read the C# source and build locally:

```powershell
.\scripts\build_injector.ps1
```

## Generality and Current Limits

The core pipeline is document-generic for DOCX files that contain Word native equations:

- OMML extraction and MathML conversion are generic.
- MathType OLE injection is generic for `Equation.DSMT4`.
- Structure QA, preview extraction, and render QA are generic.
- MathML repairs for implicit multiplication and projection subscripts are algebra-paper oriented but not tied to a named paper.

The non-generic part is inline prose math conversion. Plain text such as `M1`, `D`, `G`, `x`, `h`, or `A(c1,c2)<0` has no structural boundary in Word, so automatic replacement must be based on a curated whitelist. For a new manuscript, build or review the inline target list before injection; do not globally replace single-letter variables unless the local context is safe.

Known limitations:

- Requires Windows desktop Word COM and installed MathType; it is not a pure OpenXML conversion.
- Uses the MathType OLE object path, not official MathType SDK templates/macros.
- Does not ship or require a trusted prebuilt binary; build the injector locally from source.
- MathML conversion defects are fixed by known normalization rules; new notation can expose new defects.
- OLE-heavy documents can be slow to open/export in Word. Prefer LibreOffice page render plus WMF preview extraction for QA.
- LibreOffice render validates visual output, not editability. Editability is validated by OLE/object/embedding counts.

## Performance Baseline

Observed on the local Windows machine for the validated 7-page Chinese paper:

- 23 Word native equations converted to MathType OLE in about 15 seconds.
- 23 equations plus 79 inline replacements, 102 MathType OLE objects total, converted in about 33-39 seconds.
- MathType WMF preview extraction for 102 objects took about 1-2 seconds.
- LibreOffice full-page render after fixing the Windows URI bug produced 7 PNG pages and 1 PDF in about 9 seconds.

Use these as rough local baselines. Runtime scales mainly with OLE object count, Word COM startup latency, and MathType activation cost, not with document page count alone.

## Core Conversion Workflow

Use a clean source DOCX with Word native formulas:

```powershell
$skill = Resolve-Path .
$source = 'outputs\source_word_equations.docx'
$out = 'outputs\converted_mathtype.docx'

python "$skill\scripts\prepare_mathtype_ole_formulas.py" `
  --source $source `
  --count 999 `
  --formulas-file ".gate\mathtype_formulas.tsv" `
  --manifest-file ".gate\mathtype_manifest.json" `
  --mathtype-mcp-root $env:WORD_MATHTYPE_MCP_ROOT

& "$skill\scripts\MathTypeOleInjector.exe" `
  --replace-docx $source `
  --output-docx $out `
  --formulas-file ".gate\mathtype_formulas.tsv"
```

With inline prose math:

```powershell
python "$skill\scripts\prepare_mathtype_ole_formulas.py" `
  --source $source `
  --count 999 `
  --formulas-file ".gate\mathtype_formulas.tsv" `
  --manifest-file ".gate\mathtype_manifest.json" `
  --mathtype-mcp-root $env:WORD_MATHTYPE_MCP_ROOT

python "$skill\scripts\prepare_inline_mathtype_ole_formulas.py" `
  --source $source `
  --inline-file ".gate\inline_math.tsv" `
  --manifest-file ".gate\inline_math_manifest.json"

& "$skill\scripts\MathTypeOleInjector.exe" `
  --replace-docx $source `
  --output-docx $out `
  --formulas-file ".gate\mathtype_formulas.tsv" `
  --inline-file ".gate\inline_math.tsv"
```

## Mandatory MathML Normalization

Keep these fixes in `prepare_mathtype_ole_formulas.py`:

- Remove explicit multiplication operators by default: `<mo>×</mo>` should usually become implicit multiplication in algebraic paper formulas.
- Preserve explicit `×` only when the task needs cross products or Cartesian-product notation; run with `--keep-explicit-times`.
- Fix projection operator parsing where `P_D(arg)` becomes `P_{D(arg)}`. The correct MathML keeps only `D` or `G` in the subscript and moves the argument after the subscript.
- Keep known symbol repair for accidental `|` where a minus sign should appear.

## Verification Gates

After every conversion, run structural checks:

```powershell
python -c "import zipfile,pathlib,json; p=pathlib.Path(r'outputs\converted_mathtype.docx'); z=zipfile.ZipFile(p); names=z.namelist(); doc=z.read('word/document.xml').decode('utf-8'); print(json.dumps({'omath':doc.count('<m:oMath'),'oleObject':doc.count('<o:OLEObject'),'objects':doc.count('<w:object'),'embeddings':len([n for n in names if n.startswith('word/embeddings/')]),'media':len([n for n in names if n.startswith('word/media/')]),'hasMultiplicationSign':'×' in doc}, indent=2))"
```

Expected for full conversion:

- `omath = 0`
- `oleObject = embeddings = media`
- no unexpected `×` in `document.xml`
- inline target residue is zero when an inline TSV was used

Extract previews:

```powershell
python "$skill\scripts\extract_mathtype_previews.py" `
  --docx $out `
  --out-dir ".gate\mathtype_previews" `
  --scale 3 `
  --columns 3
```

Open `montage.png` and inspect projection formulas, long fractions, inequalities, and inline snippets.

Render full pages after preview checks:

```powershell
python "<path-to-render_docx.py>" `
  $out `
  --output_dir "outputs\rendered_mathtype_preview" `
  --emit_pdf
```

Inspect every page PNG before claiming visual QA passed.

## Known Failure Modes

- `bootstrap.ini damaged`: usually invalid Windows `file://` URI, not a corrupt LibreOffice install, if `soffice.com --headless --version` works.
- `libpng error: Write Error`: often follows the same invalid LibreOffice profile URI in headless mode.
- `P` with `D` underneath and argument under `P`: projection subscript swallowed the argument; fix MathML before injection.
- Formula image looks correct but not MathType: check `word/embeddings/` and `Equation.DSMT4` OLE objects, not only visual output.
- Word export hangs on OLE-heavy files: use LibreOffice render QA after the renderer is patched; use WMF preview extraction for object-level QA.
