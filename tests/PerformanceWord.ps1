# Dot-source after EditorDriver.ps1. Run only on a fresh document belonging to
# the caller's separate, hidden Word instance. A completed sample is required.
function Measure-WordEdits {
    param(
        [Parameter(Mandatory)] $Document,
        [Parameter(Mandatory)] [ValidateLength(1,900)] [string] $Expected,
        [ValidateRange(1,10000)] [int] $Number = 1
    )
    $ErrorActionPreference = 'Stop'
    Assert-IndexRegistration
    $app = $Document.Application
    if ($app.Visible -or $app.Documents.Count -ne 1 -or $Document.ReadOnly) {
        throw 'Expected a separate hidden Word instance with only the test document.'
    }
    $shape = $Document.InlineShapes.Item($Number)
    if ($shape.OLEFormat.ProgID -ne $className -or (Get-TestEditor) -ne [IntPtr]::Zero) {
        throw 'Expected a closed index formula.'
    }
    $folder = [IO.Directory]::CreateDirectory((Join-Path $PSScriptRoot '..\build\stage7\perf'))
    $log = Join-Path $folder.FullName "word-$(Get-Date -Format yyyyMMdd-HHmmssfff).csv"
    $measurements = [Collections.Generic.List[object]]::new()
    $watch = [Diagnostics.Stopwatch]::new()
    $prior = $Expected
    $previousWidth = $shape.Width
    for ($i = 1; $i -le 101; ++$i) {
        if ($app.Visible -or $app.Documents.Count -ne 1 -or (Get-TestEditor) -ne [IntPtr]::Zero) {
            throw 'Unexpected Word document or editor window.'
        }
        $watch.Restart()
        $shape.OLEFormat.DoVerb(0)
        do {
            $edit = if ($script:server) { [IndexSmoke]::Find($script:server.Id) } else { Get-TestEditor }
            if ($watch.Elapsed.TotalSeconds -gt 10) { throw 'Editor did not open.' }
            if ($edit -eq [IntPtr]::Zero) { [Threading.Thread]::Sleep(1) }
        } while ($edit -eq [IntPtr]::Zero)
        $text = [IndexSmoke]::Read($edit)
        $opened = $watch.Elapsed.TotalMilliseconds
        if ($text -cne $prior) { throw "Expected '$prior', got '$text'. Stopping without closing the editor." }
        $apply = $i -le 100
        if ($apply) {
            if ($i % 2) {
                [IndexSmoke]::Type($edit, 'x')
                $prior = $Expected + 'x'
            } else {
                [IndexSmoke]::Key($edit, 8)
                $prior = $Expected
            }
            if ([IndexSmoke]::Read($edit) -cne $prior) { throw "Unexpected edit at iteration $i." }
        }
        $watch.Restart()
        [IndexSmoke]::Finish($edit, $apply)
        while ([IndexSmoke]::IsWindowVisible($edit)) {
            if ($watch.Elapsed.TotalSeconds -gt 10) { throw 'Editor did not close.' }
            [Threading.Thread]::Sleep(1)
        }
        # Include the first successful query back to the Word document.
        $firstWidth = $width = $shape.Width
        $returned = $watch.Elapsed.TotalMilliseconds
        if ($script:server.HasExited -or $width -le 0) { throw 'Missing server or invalid width.' }
        if ($apply) {
            # Each edit toggles a final x on the same single-line expression.
            # A responsive Word can still return the previous frame initially.
            while ($width -eq $previousWidth) {
                if ($watch.Elapsed.TotalSeconds -gt 10) { throw "Width did not change at iteration $i." }
                [Threading.Thread]::Sleep(1)
                $width = $shape.Width
            }
            $updated = $watch.Elapsed.TotalMilliseconds
            if (($width -gt $previousWidth) -ne [bool]($i % 2)) { throw "Unexpected width at iteration $i." }
            $previousWidth = $width
            $measurements.Add([pscustomobject]@{
                Iteration = $i
                OpenMs = $opened
                ReturnMs = $returned
                UpdatedMs = $updated
                FirstWidthPt = $firstWidth
                WidthPt = $width
            })
        }
    }
    $measurements | Export-Csv -LiteralPath $log -NoTypeInformation
    Write-Host "Word $($app.Version) build $($app.Build), index PID $($script:server.Id), $log"
    foreach ($metric in 'OpenMs','ReturnMs','UpdatedMs') {
        $sorted = @($measurements.$metric | Sort-Object)
        Write-Host "$metric n=100 median=$(($sorted[49] + $sorted[50])/2) p95=$($sorted[94])"
    }
}
