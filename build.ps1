$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$outDir = Join-Path $root "build"
$vcvars = "C:\Program Files\Microsoft Visual Studio\18\Enterprise\VC\Auxiliary\Build\vcvars64.bat"
$source = Join-Path $root "src\main.cpp"
$exe = Join-Path $outDir "vs_build_monitor.exe"

if (-not (Test-Path $vcvars)) {
    throw "vcvars64.bat was not found: $vcvars"
}

New-Item -ItemType Directory -Force -Path $outDir | Out-Null

$cmd = @(
    "call `"$vcvars`"",
    "cl /nologo /std:c++20 /EHsc /W4 /permissive- /utf-8 /DUNICODE /D_UNICODE /DNOMINMAX `"$source`" /Fe:`"$exe`" ole32.lib oleaut32.lib user32.lib advapi32.lib"
) -join " && "

cmd /c $cmd
if ($LASTEXITCODE -ne 0) {
    throw "cl failed with exit code $LASTEXITCODE"
}
