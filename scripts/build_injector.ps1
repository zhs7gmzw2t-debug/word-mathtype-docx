param(
    [string]$Output = "$PSScriptRoot\MathTypeOleInjector.exe"
)

$ErrorActionPreference = "Stop"

$csc = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path -LiteralPath $csc)) {
    throw "C# compiler not found: $csc"
}

$wordInterop = Get-ChildItem -Path "$env:WINDIR\assembly\GAC_MSIL\Microsoft.Office.Interop.Word" `
    -Recurse -Filter "Microsoft.Office.Interop.Word.dll" |
    Select-Object -First 1 -ExpandProperty FullName

if (-not $wordInterop) {
    throw "Microsoft.Office.Interop.Word.dll not found. Install Microsoft Word/Office desktop first."
}

& $csc /nologo /target:exe /platform:x64 `
    /out:$Output `
    /r:System.Windows.Forms.dll `
    /r:$wordInterop `
    "$PSScriptRoot\MathTypeOleInjector.cs"

if ($LASTEXITCODE -ne 0) {
    throw "Build failed with exit code $LASTEXITCODE"
}

Get-FileHash -LiteralPath $Output -Algorithm SHA256

