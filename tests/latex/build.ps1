$ErrorActionPreference = 'Stop'
$out = Join-Path $PSScriptRoot '../../build/stage7/latex'
New-Item -ItemType Directory -Force $out | Out-Null
Push-Location $out
try {
    python "$PSScriptRoot/symbol.py"
    if ($LASTEXITCODE) { throw 'Failed to read the Symbol cmap.' }
    python "$PSScriptRoot/palette.py"
    if ($LASTEXITCODE) { throw 'Failed to prepare the palette cells.' }
    & 'C:\tools\cygwin\bin\bash.exe' --noprofile --norc -c '
        set -eu
        export PATH=/bin:/usr/bin
        for size in 10 12 14; do
            xelatex -no-shell-escape -halt-on-error -interaction=nonstopmode \
                -jobname="$size" ../../../tests/latex/reference.tex
            xelatex -no-shell-escape -halt-on-error -interaction=nonstopmode \
                -jobname="palette-$size" "\def\paletteproof{$size}\input{../../../tests/latex/reference.tex}"
        done'
    if ($LASTEXITCODE) { throw 'XeLaTeX failed.' }
} finally {
    Pop-Location
}
