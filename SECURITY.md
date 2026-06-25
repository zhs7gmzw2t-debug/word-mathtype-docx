# Security

This project automates desktop Word, MathType OLE, and LibreOffice. Treat it as
a local trusted-document workflow, not a sandbox.

## Trust Boundary

Use only with documents you trust. Office documents and MathML/TSV inputs are
parsing surfaces for Word, MathType, and LibreOffice.

Recommended defaults:

- Accept `.docx` only.
- Reject or manually inspect `.docm`, `.dotm`, and other macro-enabled formats.
- Do not process files from untrusted network shares.
- Do not inject TSV/MathML received from third parties without review.
- Always write to a new output file; never overwrite the source.

## Binary Policy

The repository should not ship `MathTypeOleInjector.exe` as a trust anchor.
Installers should build it locally from `scripts/MathTypeOleInjector.cs`:

```powershell
.\scripts\build_injector.ps1
```

The build script prints a SHA256 hash for local audit. If a release ever ships
a binary, publish the exact source commit, build command, and SHA256 hash.

## OLE Documents

Generated documents contain `Equation.DSMT4` OLE objects. They are not macros,
but enterprise security tools may flag documents that contain embedded OLE
objects. This is expected for MathType editability.

## Macro Handling

This workflow does not require macros and should not execute document macros.
Prefer `.docx` inputs. If Word automation is extended later, explicitly disable
macro execution before opening documents.

## Privacy

Do not commit generated documents, formulas TSV files, manifest JSON files,
rendered previews, PDFs, or local `.gate` outputs. These can contain paper text,
formula content, local file paths, and user names.

