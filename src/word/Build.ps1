param([ValidateSet("Release", "Debug")] [string] $Configuration = "Release")
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path "$PSScriptRoot\..\..").Path
$csc = "$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$gac = "$env:windir\assembly"
$references = @(
    "$gac\GAC_MSIL\Office\15.0.0.0__71e9bce111e9429c\Office.dll",
    "$gac\GAC_MSIL\Microsoft.Office.Interop.Word\15.0.0.0__71e9bce111e9429c\Microsoft.Office.Interop.Word.dll",
    "$gac\GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\Extensibility.dll"
)
foreach ($file in $references + $csc) {
    if (!(Test-Path -LiteralPath $file)) { throw "Required to build the Word add-in: $file" }
}

# Embed the interop types. The add-in runs under the system .NET Framework CLR.
$options = @('/nologo','/target:library','/platform:x64','/codepage:65001','/warnaserror',
             '/reference:System.Windows.Forms.dll','/reference:System.Drawing.dll',
             "/reference:$env:windir\Microsoft.NET\Framework64\v4.0.30319\WPF\WindowsBase.dll")
$options += $references | ForEach-Object { "/link:$_" }
$options += if ($Configuration -eq 'Debug') { '/debug:full' } else { '/optimize+' }
$src = (Get-ChildItem -LiteralPath $PSScriptRoot -Filter '*.cs').FullName
$outDir = if ($Configuration -eq 'Release') { "$root\bin" } else { "$root\build\Debug" }
$library = "$outDir\Index.Word.dll"
& $csc @options "/resource:$PSScriptRoot\Ribbon.xml,IndexWord.Ribbon.xml" "/out:$library" @src
if ($LASTEXITCODE) { throw 'Failed to build Index.Word.dll. Close Word before replacing the DLL.' }
Write-Host "Word add-in -> $library"
if ($Configuration -eq 'Release') {
    & $csc @options "/out:$root\build\WordSmoke.dll" @src "$root\tests\WordAddinSmoke.cs"
    if ($LASTEXITCODE) { throw 'Failed to build the Word test driver.' }
}
