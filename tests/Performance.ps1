# Create an isolated Release host. Never run or register a second copy of the OLE server.
param([switch]$Gdi, [switch]$BuildOnly, [string]$Proof)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path "$PSScriptRoot\..").Path
$label = if ($Gdi) { 'gdi' } else { 'current' }
$run = Join-Path $root "build\stage7\perf\$label-$(Get-Date -Format yyyyMMdd-HHmmssfff)"
$null = New-Item -ItemType Directory -Path $run
if ($Proof) {
    foreach ($n in 3..6) {
        Copy-Item -LiteralPath (Join-Path $Proof "14-$n.indx") -Destination $run
    }
}
if ($Gdi) {
    $archive = Join-Path $root 'build\comparison\index-gdi\rollback.zip'
    Expand-Archive -LiteralPath $archive -DestinationPath $run
} else {
    Copy-Item -LiteralPath "$root\src", "$root\CMakeLists.txt", "$root\build.ps1" -Destination $run -Recurse
}
Copy-Item -LiteralPath "$PSScriptRoot\Performance.cpp" -Destination "$run\src\App.cpp"
$project = Get-Content -LiteralPath "$run\CMakeLists.txt" -Raw
$index = $project.IndexOf('enable_testing()')
if ($index -lt 0) { throw 'Unexpected CMakeLists.txt structure' }
$project.Substring(0,$index) + 'set_target_properties(index PROPERTIES OUTPUT_NAME IndexPerf)' |
    Set-Content -LiteralPath "$run\CMakeLists.txt"
pwsh -NoProfile -File "$run\build.ps1"
if ($LASTEXITCODE) { throw 'Build failed' }
if ($BuildOnly) { return }
'ms,dpi,width,height' | Set-Content -LiteralPath "$run\launch.csv"
for ($i = 0; $i -lt 100; ++$i) {
    $mode = if ($i) { '-launch' } else { '-full' }
    $proc = Start-Process -FilePath "$run\bin\IndexPerf.exe" -ArgumentList $mode -WindowStyle Hidden -WorkingDirectory $run -PassThru
    try {
        if (!$proc.WaitForExit(300000)) { throw "Timeout for IndexPerf PID $($proc.Id), $run" }
        if ($proc.ExitCode) { throw "Benchmark failed, exit code $($proc.ExitCode), see $run" }
    } finally { $proc.Dispose() }
}
$launches = Import-Csv -LiteralPath "$run\launch.csv"
if ($launches.Count -ne 100) { throw 'Missing launch measurements.' }
$times = @($launches | ForEach-Object { [double]$_.ms } | Sort-Object)
"launch n=100 first=$($launches[0].ms) median=$(($times[49]+$times[50])/2) p95=$($times[94])" |
    Add-Content -LiteralPath "$run\summary.txt"
Write-Host "Results in $run"
Get-Content -LiteralPath "$run\summary.txt", "$run\resources.csv"
