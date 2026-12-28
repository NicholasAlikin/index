# Command-line entry point for the same per-user setup shipped in the ZIP.
param([switch] $Remove)
$ErrorActionPreference = 'Stop'
$setup = Join-Path $PSScriptRoot 'bin\Index.WordSetup.exe'
if (!(Test-Path -LiteralPath $setup -PathType Leaf)) {
    throw 'Build the Release package first with build.ps1.'
}
$action = if ($Remove) { '-Remove' } else { '-Install' }
$start = [Diagnostics.ProcessStartInfo]::new($setup, $action)
$start.UseShellExecute = $false
$start.RedirectStandardError = $true
$start.StandardErrorEncoding = [Text.Encoding]::UTF8
$process = [Diagnostics.Process]::Start($start)
try {
    $message = $process.StandardError.ReadToEnd().Trim()
    $process.WaitForExit()
    if ($process.ExitCode) { throw "Word add-in setup failed ($($process.ExitCode)). $message" }
} finally { $process.Dispose() }
if ($Remove) { Write-Host 'Removed the index tab. Equation OLE registration was left intact.' }
else { Write-Host 'Registered the index tab. Open Word to use it.' }
