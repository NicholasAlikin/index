# Interactive Windows session. Address only the controls of a new formula.
param([switch] $Capture)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'EditorDriver.ps1')
if ((Get-TestEditor) -ne [IntPtr]::Zero) { throw 'Close index windows before this test.' }

function Assert-MatrixText([string]$matrix, [string]$after = '') {
    $expected = "A=[$matrix]$after"
    # EndDialog may re-enable its owner just before the editor applies the change.
    $timer = [Diagnostics.Stopwatch]::StartNew()
    while (($actual = [IndexSmoke]::Read($edit)) -cne $expected) {
        if ($timer.ElapsedMilliseconds -gt 1000) { throw "Expected '$expected', got '$actual'." }
        Start-Sleep -Milliseconds 10
    }
}

function Close-MatrixWindow([IntPtr]$window, [int]$button, [IntPtr]$owner) {
    [IndexSmoke]::Button($window, $button)
    $timer = [Diagnostics.Stopwatch]::StartNew()
    while ([IndexSmoke]::IsWindowVisible($window) -or ![IndexSmoke]::IsWindowEnabled($owner)) {
        if ($timer.ElapsedMilliseconds -gt 5000) { throw 'Matrix dialog did not close.' }
        Start-Sleep -Milliseconds 10
    }
}

function Open-MatrixSettings {
    [IndexSmoke]::PostCommand($edit, 32817) # ID_MATRIX_CHANGE
    Wait-IndexDialog $edit 'Матрица'
}

function Assert-MatrixSettings([int]$size, [int]$horizontal, [int]$vertical) {
    foreach ($id in 2800, 2801) {
        if ([IndexSmoke]::Read([IndexSmoke]::GetDlgItem($dialog, $id)) -cne [string]$size) {
            throw "Wrong matrix dimension in field $id."
        }
    }
    foreach ($id in 2802, 2803, $horizontal, $vertical) {
        if (![IndexSmoke]::Checked($dialog, $id)) { throw "Missing matrix setting $id." }
    }
}

$start = [Diagnostics.ProcessStartInfo]::new($editorExe)
$start.UseShellExecute = $false
$start.WindowStyle = 'Hidden'
$launch = [Diagnostics.Process]::Start($start)
if ($script:server -and !$launch.WaitForExit(3000)) { throw 'Second process did not exit.' }
$timer = [Diagnostics.Stopwatch]::StartNew()
while (($edit = Get-TestEditor) -eq [IntPtr]::Zero) {
    if ($timer.ElapsedMilliseconds -gt 5000) { throw 'No standalone window.' }
    Start-Sleep -Milliseconds 10
}
if ([IndexSmoke]::Read($edit) -cne '') { throw 'Expected a new blank formula.' }
$frame = [IndexSmoke]::Root($edit)
$dialog = $help = $popup = [IntPtr]::Zero
try {
    Set-TestSize $edit '14'
    [IndexSmoke]::Type($edit, 'A=')
    [IndexSmoke]::Choose($edit, 10, 1, 0) # Square brackets
    foreach ($column in 0, 1) {
        [IndexSmoke]::Choose($edit, 18, $column, 3)
        $dialog = Wait-IndexDialog $edit 'Матрица'
        if ([IndexSmoke]::Read([IndexSmoke]::GetDlgItem($dialog, 2800 + $column)) -cne '1') {
            throw 'Wrong variable row or column preset.'
        }
        Close-MatrixWindow $dialog 2 $frame
        Assert-MatrixText ''
    }

    $popup = [IndexSmoke]::OpenPalette($edit, 18)
    [IndexSmoke]::Hover($popup, 18, 2, 3)
    if ([IndexSmoke]::Read([IndexSmoke]::Pane($edit, 1006)) -notmatch 'Ctrl\+M,\s*N') {
        throw 'Missing matrix shortcut hint.'
    }
    if ($Capture) { Save-WindowCapture $frame 'matrix-palette.png' $popup }
    $cell = [IndexSmoke]::CellSize($popup, 18)
    [IndexSmoke]::Click($popup, 2 + 2.5 * $cell, 2 + 3.5 * $cell)
    $dialog = Wait-IndexDialog $edit 'Матрица'
    $rows = [IndexSmoke]::GetDlgItem($dialog, 2800)
    $cols = [IndexSmoke]::GetDlgItem($dialog, 2801)
    $ok = [IndexSmoke]::GetDlgItem($dialog, 1)
    [IndexSmoke]::SetText($rows, '0')
    if ([IndexSmoke]::IsWindowEnabled($ok)) { throw 'Accepted zero rows.' }
    [IndexSmoke]::SetText($rows, '33')
    [IndexSmoke]::SetText($cols, '33')
    if ([IndexSmoke]::IsWindowEnabled($ok)) { throw 'Accepted more than 1024 cells.' }
    [IndexSmoke]::SetText($rows, '2')
    [IndexSmoke]::SetText($cols, '2')
    if (![IndexSmoke]::IsWindowEnabled($ok)) { throw 'Rejected a 2×2 matrix.' }
    foreach ($id in 2802, 2803, 2808, 2810) { [IndexSmoke]::Button($dialog, $id) }
    Assert-MatrixSettings 2 2808 2810

    $grid = [IndexSmoke]::GetDlgItem($dialog, 2812)
    $bounds = [int[]]::new(4)
    $oldDpi = [IndexSmoke]::SetThreadDpiAwarenessContext([IntPtr](-4))
    try {
        if (![IndexSmoke]::GetWindowRect($grid, $bounds)) { throw 'Missing grid.' }
    } finally { [void][IndexSmoke]::SetThreadDpiAwarenessContext($oldDpi) }
    $w = $bounds[2] - $bounds[0]
    $h = $bounds[3] - $bounds[1]
    [IndexSmoke]::Click($grid, $w / 2, $h / 4) # Solid vertical rule
    [IndexSmoke]::Click($grid, $w / 4, $h / 2)
    [IndexSmoke]::Key($grid, 32) # Change horizontal rule to dashed
    if ($Capture) {
        Start-Sleep -Milliseconds 250
        Save-WindowCapture $dialog 'matrix-dialog.png'
    }
    [IndexSmoke]::PostButton($dialog, 2814)
    $help = Wait-IndexDialog $edit 'Матрицы — сочетания клавиш'
    if ($Capture) { Save-WindowCapture $help 'matrix-help.png' }
    Close-MatrixWindow $help 1 $dialog
    Assert-MatrixText ''
    Close-MatrixWindow $dialog 1 $frame
    $empty = 'matrix{{}{}}{{}{}}'
    Assert-MatrixText $empty

    # Clearing the saved rules alone must create a distinct undo step.
    $dialog = Open-MatrixSettings
    Assert-MatrixSettings 2 2808 2810
    [IndexSmoke]::Button($dialog, 2813)
    Close-MatrixWindow $dialog 1 $frame
    [IndexSmoke]::Ctrl($edit, 'Z')
    Assert-MatrixText $empty
    Write-Host 'PASS: variable presets, Cancel, valid dimensions, help, alignment, equal sizes and rules.'

    foreach ($value in '12,3', '4', '1,25') {
        [IndexSmoke]::Type($edit, $value)
        [IndexSmoke]::Key($edit, 9)
    }
    [IndexSmoke]::Type($edit, '8')
    $sample = 'matrix{{12,3}{4}}{{1,25}{8}}'
    Assert-MatrixText $sample
    if ($Capture) { Save-EditorCapture $edit 'matrix.png' }
    [IndexSmoke]::Key($edit, 0x26) # Up
    [IndexSmoke]::Key($edit, 0x23) # End
    [IndexSmoke]::Type($edit, 'x')
    Assert-MatrixText 'matrix{{12,3}{4x}}{{1,25}{8}}'
    [IndexSmoke]::Ctrl($edit, 'Z')
    [IndexSmoke]::Key($edit, 0x28) # Down
    [IndexSmoke]::Key($edit, 0x23)
    [IndexSmoke]::Type($edit, 'x')
    Assert-MatrixText 'matrix{{12,3}{4}}{{1,25}{8x}}'
    [IndexSmoke]::Ctrl($edit, 'Z')

    $dialog = Open-MatrixSettings
    foreach ($id in 2800, 2801) { [IndexSmoke]::SetText([IndexSmoke]::GetDlgItem($dialog, $id), '3') }
    [IndexSmoke]::Button($dialog, 2807)
    [IndexSmoke]::Button($dialog, 2809)
    Close-MatrixWindow $dialog 1 $frame
    Assert-MatrixText 'matrix{{12,3}{4}{}}{{1,25}{8}{}}{{}{}{}}'
    $dialog = Open-MatrixSettings
    Assert-MatrixSettings 3 2807 2809
    [IndexSmoke]::Button($dialog, 2813)
    Close-MatrixWindow $dialog 2 $frame
    [IndexSmoke]::Ctrl($edit, 'Z')
    Assert-MatrixText $sample

    $cases = [ordered]@{
        Above     = 'matrix{{12,3}{4}}{{}{x}}{{1,25}{8}}'
        Below     = 'matrix{{12,3}{4}}{{1,25}{8x}}{{}{}}'
        Left      = 'matrix{{12,3}{}{4}}{{1,25}{x}{8}}'
        Right     = 'matrix{{12,3}{4}{}}{{1,25}{8x}{}}'
        DeleteRow = 'matrix{{12,3}{4}}'
        DeleteCol = 'matrix{{12,3}}{{1,25}}'
    }
    $id = 32818
    foreach ($case in $cases.GetEnumerator()) {
        [IndexSmoke]::Command($edit, $id)
        if ($id -lt 32822) { [IndexSmoke]::Type($edit, 'x') }
        Assert-MatrixText $case.Value
        if ($id -lt 32822) { [IndexSmoke]::Ctrl($edit, 'Z') }
        [IndexSmoke]::Ctrl($edit, 'Z')
        Assert-MatrixText $sample
        ++$id
    }
    [IndexSmoke]::Key($edit, 9) # Leave matrix, then brackets
    [IndexSmoke]::Key($edit, 9)
    [IndexSmoke]::Type($edit, '+I')
    Assert-MatrixText $sample '+I'
    Write-Host 'PASS: matrix in brackets, Tab, Up/Down, resize, row and column commands, undo.'
} finally {
    if ([IndexSmoke]::IsWindowVisible($help)) { Close-MatrixWindow $help 1 $dialog }
    if ([IndexSmoke]::IsWindowVisible($dialog)) { Close-MatrixWindow $dialog 2 $frame }
    if ([IndexSmoke]::IsWindowVisible($popup)) { [IndexSmoke]::PostKey($edit, 27) }
    if ([IndexSmoke]::IsWindowEnabled($frame)) { Close-TestStandalone $edit }
}
$timer.Restart()
while ([IndexSmoke]::IsWindowVisible($edit)) {
    if ($timer.ElapsedMilliseconds -gt 5000) { throw 'Editor did not close.' }
    Start-Sleep -Milliseconds 10
}
