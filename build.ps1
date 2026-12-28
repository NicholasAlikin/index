param([ValidateSet("Release", "Debug")] [string] $Configuration = "Release", [switch] $EditorOnly,
      [switch] $PackageOnly)
$ErrorActionPreference = 'Stop'
if ($PackageOnly) {
    if ($EditorOnly -or $Configuration -ne 'Release') { throw '-PackageOnly needs Release with the Word add-in.' }
    & "$PSScriptRoot\src\word\Package.ps1"
    return
}
$vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
$vs = & $vswhere -latest -products '*' -version '[17.0,18.0)' -requires Microsoft.VisualStudio.Component.VC.ATLMFC -property installationPath
if (!$vs) { throw 'Visual Studio 2022 (or Build Tools) with C++ MFC v143 is required.' }
$cmake = Join-Path $vs 'Common7\IDE\CommonExtensions\Microsoft\CMake\CMake\bin\cmake.exe'
if (!(Test-Path -LiteralPath $cmake)) { throw 'Install C++ CMake tools for Windows in Visual Studio Installer.' }
$outDir = Join-Path $PSScriptRoot 'build'
$configure = @()
$cache = Join-Path $outDir 'CMakeCache.txt'
if (Test-Path -LiteralPath $cache) {
    $cachedRoot = Select-String -LiteralPath $cache -Pattern '^CMAKE_HOME_DIRECTORY:INTERNAL=(.*)$'
    if ($cachedRoot -and $cachedRoot.Matches[0].Groups[1].Value -ne $PSScriptRoot.Replace('\','/')) {
        # Regenerate a relocated build tree without deleting captures or test documents.
        $configure += '--fresh'
    }
}
& $cmake @configure -S $PSScriptRoot -B $outDir -G 'Visual Studio 17 2022' -A x64 "-DCMAKE_GENERATOR_INSTANCE=$vs"
if ($LASTEXITCODE) { exit $LASTEXITCODE }
& $cmake --build $outDir --config $Configuration --parallel
if ($LASTEXITCODE) { exit $LASTEXITCODE }
if (!$EditorOnly) {
    & "$PSScriptRoot\src\word\Build.ps1" -Configuration $Configuration
    if ($Configuration -eq 'Release') { & "$PSScriptRoot\src\word\Package.ps1" }
}
