# Package the existing Release binaries without opening Word or running the editor.
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path "$PSScriptRoot\..\..").Path
$bin = Join-Path $root 'bin'
$editor = Join-Path $bin 'index.exe'
$library = Join-Path $bin 'Index.Word.dll'
$setup = Join-Path $bin 'Index.WordSetup.exe'
$zip = Join-Path $bin 'index-word-x64.zip'
if (!(Test-Path -LiteralPath $editor -PathType Leaf) -or !(Test-Path -LiteralPath $library -PathType Leaf)) {
    throw 'Build the Release configuration with the Word add-in first.'
}
$csc = "$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
& $csc /nologo /target:winexe /platform:x64 /optimize+ /codepage:65001 /warnaserror `
    /reference:System.Windows.Forms.dll /reference:System.Drawing.dll "/win32icon:$root\src\res\index.ico" `
    "/out:$setup" "$PSScriptRoot\setup\WordSetup.cs"
if ($LASTEXITCODE) { throw 'Failed to build Index.WordSetup.exe.' }
$manual = Join-Path $bin 'Index.WordSetup.md'
Copy-Item -LiteralPath "$root\documentation\Index.WordSetup.md" -Destination $manual -Force
Compress-Archive -LiteralPath $editor,$library,$setup,$manual,"$root\documentation\INSTALL.txt" -DestinationPath $zip -Force
Write-Host "Word x64 package -> $zip"
Write-Host "SHA256 $((Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash)"
