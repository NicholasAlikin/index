# Direct launch, repeat launch, optionally capture this editor window only.
param([switch] $Capture, [switch] $AllCells, [switch] $Displays)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'EditorDriver.ps1')
if ((Get-TestEditor) -ne [IntPtr]::Zero) { throw 'Close index windows before this test.' }

function Test-Displays([IntPtr]$edit) {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public class TestWindow {
    [DllImport("user32")] public static extern bool SetWindowPos(IntPtr w,IntPtr after,int x,int y,int cx,int cy,int options);
    [DllImport("user32")] public static extern bool ShowWindow(IntPtr w,int command);
}
'@
    $frame = [IndexSmoke]::Root($edit)
    $text = [IndexSmoke]::Read($edit)
    $rect = [int[]]::new(4)
    $dpiContext = [IndexSmoke]::SetThreadDpiAwarenessContext([IntPtr](-4))
    try {
        if (![IndexSmoke]::GetWindowRect($frame,$rect)) { throw 'No frame bounds.' }
        $width = $rect[2]-$rect[0]
        $height = $rect[3]-$rect[1]
        try {
            [void][TestWindow]::ShowWindow($frame,6) # minimize only this test frame
            Start-Sleep -Milliseconds 180
            [void][TestWindow]::ShowWindow($frame,9)
            foreach ($screen in [Windows.Forms.Screen]::AllScreens) {
                $area = $screen.WorkingArea
                if (![TestWindow]::SetWindowPos($frame,0,$area.Left,$area.Top,
                    [Math]::Min($width-40,$area.Width),[Math]::Min($height-40,$area.Height),20)) { throw 'Move failed.' }
                Start-Sleep -Milliseconds 200
                $dpi = [IndexSmoke]::GetDpiForWindow($edit)
                $caret = [IndexSmoke]::Caret($edit)
                $pixels = $caret[3]-$caret[1]
                if ([Math]::Abs($pixels - 14*2*$dpi/72*.99) -gt 1) { throw "Caret $pixels px at $dpi DPI." }
                [IndexSmoke]::Click($edit,$caret[0],($caret[1]+$caret[3])/2)
                [IndexSmoke]::Type($edit,'!')
                if ([IndexSmoke]::Read($edit) -cne ($text+'!')) { throw 'Edit after monitor change failed.' }
                [IndexSmoke]::Ctrl($edit,'Z')
                if ($Capture) { Save-EditorCapture $edit "display-$dpi.png" }
                Write-Host "PASS: $($screen.DeviceName), $dpi DPI, caret $pixels px."
            }
        } finally {
            [void][TestWindow]::SetWindowPos($frame,0,$rect[0],$rect[1],$width,$height,20)
            Start-Sleep -Milliseconds 180
        }
    } finally { [void][IndexSmoke]::SetThreadDpiAwarenessContext($dpiContext) }
}

function Test-Drag([IntPtr]$edit) {
    [IndexSmoke]::Replace($edit, 'd')
    $start = [IndexSmoke]::Caret($edit)
    [IndexSmoke]::Type($edit,'333')
    $end = [IndexSmoke]::Caret($edit)
    [IndexSmoke]::Type($edit,'s')
    [IndexSmoke]::Ctrl($edit,'J')
    $lower = [IndexSmoke]::Caret($edit)
    [IndexSmoke]::Key($edit,9)
    [IndexSmoke]::Type($edit,'fd')
    $fromX = ($start[0]+$end[0])/2
    $fromY = ($start[1]+$start[3])/2
    $toY = ($lower[1]+$lower[3])/2
    [IndexSmoke]::Click($edit,$start[0],$fromY)
    [IndexSmoke]::Extend($edit,$end)
    $original = [IndexSmoke]::Read($edit)
    [IndexSmoke]::Mouse($edit,513,$fromX,$fromY)
    try {
        [IndexSmoke]::Mouse($edit,512,$lower[0],$toY)
        if ($Capture) { Save-EditorCapture $edit 'drag-index.png' }
        if ([IndexSmoke]::Read($edit) -cne $original) { throw 'Moved before release.' }
    } finally { [IndexSmoke]::Mouse($edit,514,$lower[0],$toY) }
    if ([IndexSmoke]::Read($edit) -cne 'ds_{333}^{fd}') { throw "Drop failed: $([IndexSmoke]::Read($edit))" }
    if ($Capture) { Save-EditorCapture $edit 'drag-result.png' }
    $scriptX = $lower[0] - ($end[0]-$start[0])*0.75
    [IndexSmoke]::Mouse($edit,513,$scriptX,$toY)
    try {
        [IndexSmoke]::Mouse($edit,512,$start[0],$fromY)
        if ($Capture) { Save-EditorCapture $edit 'drag-line.png' }
    } finally { [IndexSmoke]::Mouse($edit,514,$start[0],$fromY) }
    if ([IndexSmoke]::Read($edit) -cne $original) { throw 'Return to baseline failed.' }
    [IndexSmoke]::Ctrl($edit,'Z')
    [IndexSmoke]::Ctrl($edit,'Z')
    if ([IndexSmoke]::Read($edit) -cne $original) { throw 'Drop undo failed.' }
    [IndexSmoke]::Mouse($edit,513,$fromX,$fromY)
    [IndexSmoke]::Mouse($edit,512,$lower[0],$toY)
    [IndexSmoke]::Mouse($edit,514,-20,-20)
    [IndexSmoke]::Type($edit,'7')
    if ([IndexSmoke]::Read($edit) -cne 'd7s_{}^{fd}') { throw 'Drop outside changed the selection.' }
    Write-Host 'PASS: drag to a subscript, undo and cancel outside.'
    if ($Capture) {
        [IndexSmoke]::Replace($edit,"aαa`raβa`raλa`rx+")
        Save-EditorCapture $edit 'greek-spacing.png'
    }
}

function Test-EditorActions([IntPtr]$edit) {
    if ([IndexSmoke]::Pane($edit,1002) -ne [IntPtr]::Zero -or [IndexSmoke]::Pane($edit,1003) -ne [IntPtr]::Zero) {
        throw 'Unexpected action buttons.'
    }
    Close-TestStandalone $edit -Decline -SystemClose
    [IndexSmoke]::Type($edit,'a=b')
    [IndexSmoke]::PostKey($edit,27)
    Start-Sleep -Milliseconds 120
    if (![IndexSmoke]::IsWindowVisible($edit) -or ![IndexSmoke]::IsWindowEnabled([IndexSmoke]::Root($edit))) {
        throw 'Esc closed or disabled the editor.'
    }
    Close-TestStandalone $edit -Decline
    $dialog = Open-Definition $edit 1007 'Масштаб'
    try {
        if (![IndexSmoke]::Checked($dialog,2712) -or [IndexSmoke]::IsWindowEnabled([IndexSmoke]::GetDlgItem($dialog,2715))) {
            throw 'Unexpected initial zoom controls.'
        }
        if ($Capture) { Save-WindowCapture $dialog 'zoom.png' }
        [IndexSmoke]::Button($dialog,2710)
    } finally { [IndexSmoke]::Button($dialog,2) }
    $size = [IndexSmoke]::Read([IndexSmoke]::Pane($edit,1005))
    $base = [IndexSmoke]::Caret($edit)
    if ([IndexSmoke]::Read([IndexSmoke]::Pane($edit,1007)).Trim() -ne 'Масштаб: 200%') { throw 'Cancel changed zoom.' }
    foreach ($percent in 25,100,140,400,800,200) {
        Set-TestZoom $edit $percent
        $at = [IndexSmoke]::Caret($edit)
        if ($Capture -and $percent -eq 25) { Save-EditorCapture $edit 'zoom-minimum.png' }
        if ([Math]::Abs(($at[3]-$at[1])-($base[3]-$base[1])*$percent/200) -gt 3 -or
            [IndexSmoke]::Read($edit) -cne 'a=b' -or [IndexSmoke]::Read([IndexSmoke]::Pane($edit,1005)) -cne $size) {
            throw "Unexpected caret, text or size at $percent%."
        }
    }
    [IndexSmoke]::Replace($edit,'')
    [IndexSmoke]::Choose($edit,10,0,1)
    [IndexSmoke]::Type($edit,'123')
    [IndexSmoke]::Key($edit,9)
    [IndexSmoke]::Type($edit,"`r12")
    [IndexSmoke]::Choose($edit,10,0,0)
    [IndexSmoke]::Type($edit,'34')
    [IndexSmoke]::Key($edit,9)
    [IndexSmoke]::Type($edit,'5')
    [IndexSmoke]::Ctrl($edit,'H')
    [IndexSmoke]::Type($edit,'67')
    [IndexSmoke]::Key($edit,9)
    [IndexSmoke]::Choose($edit,13,2,0)
    foreach ($part in '89','10','11') {
        [IndexSmoke]::Type($edit,$part)
        [IndexSmoke]::Key($edit,9)
    }
    $sample = [IndexSmoke]::Read($edit)
    if ($Capture) { Save-EditorCapture $edit 'editor-zoom.png' }
    $second = '12(34)5^{67}∑{89}{10}{11}'
    if (!$sample.EndsWith($second)) { throw "Unexpected double-click sample $sample." }
    $first = $sample.Substring(0,$sample.Length-$second.Length)
    [IndexSmoke]::Key($edit,0x24)
    $cases = @{ 1=$second; 4='34'; 9='67'; 13='89'; 16='10'; 19='11' }
    for ($i=1; $i -le 19; ++$i) {
        [IndexSmoke]::Key($edit,0x27)
        if (!$cases.ContainsKey($i)) { continue }
        $at = [IndexSmoke]::Caret($edit)
        [IndexSmoke]::DoubleClickText($edit,$at[0]-2,($at[1]+$at[3])/2)
        if ($Capture -and ($i -eq 1 -or $i -eq 4)) { Save-EditorCapture $edit "selection-$i.png" }
        [IndexSmoke]::Type($edit,'x')
        $expected = $first + $second.Replace($cases[$i],'x')
        if ([IndexSmoke]::Read($edit) -cne $expected) { throw "Double click $i did not select '$($cases[$i])'." }
        [IndexSmoke]::Ctrl($edit,'Z')
        [IndexSmoke]::Click($edit,$at[0],($at[1]+$at[3])/2)
    }
    Write-Host 'PASS: standalone confirmation, Esc, zoom 25..800%, line, parentheses, script, sum and limits.'
}

function Test-Caret([IntPtr]$edit) {
    Set-TestSize $edit '12'
    $pen = [Math]::Max(1, [int][Math]::Floor([IndexSmoke]::GetDpiForWindow($edit)/96+0.5))
    [IndexSmoke]::Choose($edit,11,0,0)
    [IndexSmoke]::Type($edit,'e123')
    [IndexSmoke]::Key($edit,0x25)
    $top = [IndexSmoke]::Caret($edit)
    if ($Capture) { Save-EditorCapture $edit 'caret-numerator.png' }
    [IndexSmoke]::Key($edit,9)
    [IndexSmoke]::Type($edit,'sda')
    $at = [IndexSmoke]::Caret($edit)
    if ($top[2]-$top[0] -ne $pen -or $at[2]-$at[0] -ne $pen) { throw 'Variable caret width in fraction.' }
    if ($Capture) { Save-EditorCapture $edit 'caret-denominator.png' }

    # Read both strokes from the same frame at the end of the denominator.
    Add-Type -AssemblyName System.Drawing
    $period = [IndexSmoke]::GetCaretBlinkTime()
    if ($period -gt 0 -and $period -ne [uint32]::MaxValue) {
        $image = [Drawing.Bitmap]::new(($at[2]+2), ($at[3]+2))
        $seen = @{}
        $watch = [Diagnostics.Stopwatch]::StartNew()
        try {
            while ($seen.Count -lt 2 -and $watch.ElapsedMilliseconds -lt 3*$period+500) {
                $graphics = [Drawing.Graphics]::FromImage($image)
                $dc = $graphics.GetHdc()
                try {
                    if (![IndexSmoke]::PrintWindow($edit,$dc,1)) { throw 'Cannot sample caret.' }
                } finally { $graphics.ReleaseHdc($dc); $graphics.Dispose() }
                $vertical = $image.GetPixel($at[0],$at[1]+1).ToArgb()
                $horizontal = $image.GetPixel($at[0]-4,$at[3]-1).ToArgb()
                if ($vertical -ne $horizontal) { throw 'Caret strokes blink separately.' }
                $seen[$vertical] = $true
                Start-Sleep -Milliseconds 40
            }
            if ($seen.Count -ne 2) { throw 'Caret did not blink.' }
        } finally { $image.Dispose() }
    }

    [IndexSmoke]::Replace($edit,'')
    [IndexSmoke]::Choose($edit,11,0,0)
    [IndexSmoke]::Ctrl($edit,'J')
    [IndexSmoke]::Type($edit,'32')
    [IndexSmoke]::Key($edit,9)
    [IndexSmoke]::Type($edit,'312')
    [IndexSmoke]::Key($edit,9)
    if ($Capture) { Save-EditorCapture $edit 'caret-scripts.png' }
    foreach ($key in 'H','L','J') {
        [IndexSmoke]::Replace($edit,'')
        [IndexSmoke]::Ctrl($edit,'G')
        [IndexSmoke]::Type($edit,'l')
        $plain = [IndexSmoke]::Caret($edit)
        [IndexSmoke]::Ctrl($edit,$key)
        [IndexSmoke]::Key($edit,0x25)
        $before = [IndexSmoke]::Caret($edit)
        if ($plain[0] -ne $before[0]) { throw "Shifted caret after lambda with Ctrl+$key." }
        if ($Capture -and $key -eq 'J') { Save-EditorCapture $edit 'caret-lambda.png' }
    }
    [IndexSmoke]::Replace($edit,'')
    Write-Host "PASS: $pen px caret, blink interval $period ms, lambda followed by Ctrl+H/L/J."
}

function Test-Backspace([IntPtr]$edit) {
    foreach ($upper in $false,$true) {
        foreach ($empty in $false,$true) {
            [IndexSmoke]::Replace($edit,'x')
            [IndexSmoke]::Ctrl($edit,'J')
            if ($upper -or !$empty) { [IndexSmoke]::Type($edit,'i') }
            [IndexSmoke]::Key($edit,9)
            if (!$upper -or !$empty) { [IndexSmoke]::Type($edit,'n') }
            if (!$upper) { [IndexSmoke]::Key($edit,0x28) }
            [IndexSmoke]::Key($edit,0x24)
            $before = [IndexSmoke]::Read($edit)
            [IndexSmoke]::Key($edit,8)
            if ([IndexSmoke]::Read($edit) -cne $before) { throw 'First Backspace changed Ctrl+J.' }
            if ($Capture -and !$empty) { Save-EditorCapture $edit "backspace-upper-$upper.png" }
            [IndexSmoke]::Key($edit,8)
            $expected = if ($upper) { 'x_{i}' } else { 'x^{n}' }
            if ([IndexSmoke]::Read($edit) -cne $expected) { throw "Expected $expected after two Backspaces." }
        }
    }
    [IndexSmoke]::Replace($edit,'a')
    [IndexSmoke]::Choose($edit,0,0,0)
    [IndexSmoke]::Ctrl($edit,'G')
    [IndexSmoke]::Type($edit,'l')
    [IndexSmoke]::Ctrl($edit,'J')
    [IndexSmoke]::Type($edit,'0')
    [IndexSmoke]::Key($edit,9)
    [IndexSmoke]::Type($edit,'2')
    [IndexSmoke]::Key($edit,9)
    [IndexSmoke]::Choose($edit,0,1,0)
    [IndexSmoke]::Choose($edit,10,0,0)
    [IndexSmoke]::Type($edit,'x+1')
    [IndexSmoke]::Key($edit,9)
    [IndexSmoke]::Key($edit,8)
    if ($Capture) { Save-EditorCapture $edit 'backspace-fence.png' }
    if ([IndexSmoke]::Read($edit) -cne 'a⩽λ_{0}^{2}⩾(x+1)') { throw 'Unexpected relation or fence.' }
    [IndexSmoke]::Key($edit,8)
    if ([IndexSmoke]::Read($edit) -cne 'a⩽λ_{0}^{2}⩾') { throw 'Backspace after a fence.' }
    [IndexSmoke]::Choose($edit,13,2,0)
    [IndexSmoke]::Type($edit,'x')
    [IndexSmoke]::Key($edit,9)
    [IndexSmoke]::Key($edit,8)
    if ($Capture) { Save-EditorCapture $edit 'backspace-sum.png' }
    [IndexSmoke]::Key($edit,8)
    if ([IndexSmoke]::Read($edit) -cne 'a⩽λ_{0}^{2}⩾') { throw 'Backspace from an empty limit.' }
    Write-Host 'PASS: Backspace in both Ctrl+J fields, after parentheses and inside a sum.'
}

function Test-FencePositions([IntPtr]$edit) {
    [IndexSmoke]::Type($edit,' f(z)')
    if ([IndexSmoke]::Read($edit) -cne ([IndexSmoke]::WithFences + ' f(z)')) { throw 'Missing comparison text.' }
    $current = 200
    foreach ($zoom in 100,150,200,400) {
        while ($current -gt $zoom) { [IndexSmoke]::Command($edit,32775); $current -= 50 }
        while ($current -lt $zoom) { [IndexSmoke]::Command($edit,32774); $current += 50 }
        [IndexSmoke]::Key($edit,0x23)
        if ($Capture) { Save-EditorCapture $edit "layout-$zoom.png" }
        # 27 UTF-16 units including the template boundaries. All gaps are distinct.
        for ($i = 27; $i -ge 0; --$i) {
            $at = [IndexSmoke]::Caret($edit)
            [IndexSmoke]::Click($edit, $at[0], ($at[1]+$at[3])/2)
            $hit = [IndexSmoke]::Caret($edit)
            if (($at -join ',') -ne ($hit -join ',')) { throw "Missed stop $i at $zoom%, $at -> $hit" }
            if ($i) { [IndexSmoke]::Key($edit,0x25) }
        }
    }
    while ($current -gt 200) { [IndexSmoke]::Command($edit,32775); $current -= 50 }
    [IndexSmoke]::Key($edit,0x23)
    if ($Displays) { Test-Displays $edit }
    Write-Host 'PASS: fence, fraction, sum and f(z), 28 caret positions at four zoom levels.'
}

function Test-IntegralCells([IntPtr]$edit) {
    $signs = '∫∫∬∭∮∯∰∳∲∬∭'
    for ($row = 0; $row -lt $signs.Length; ++$row) {
        for ($col = 0; $col -lt 3; ++$col) {
            if (!$col -and $row -ge 9) { continue }
            [IndexSmoke]::Choose($edit,14,$col,$row)
            $fields = if (!$col) { 'x' } elseif ($row -in 1..8) { 'x','0' } else { 'x','0','1' }
            $expected = [string]$signs[$row]
            foreach ($value in $fields) {
                [IndexSmoke]::Type($edit,$value)
                [IndexSmoke]::Key($edit,9)
                $expected += "{$value}"
            }
            [IndexSmoke]::Type($edit,'z')
            if ([IndexSmoke]::Read($edit) -cne ($expected + 'z')) { throw "Integral order failed at $row,$col" }
            [IndexSmoke]::Ctrl($edit,'Z')
            if ([IndexSmoke]::Read($edit) -cne $expected) { throw "Integral undo failed at $row,$col" }
            [IndexSmoke]::Replace($edit,'')
        }
    }
    Write-Host 'PASS: fields, Tab, following character and undo in all 31 integral cells.'
}

function Save-MatrixSample([IntPtr]$edit, $name, $expected) {
    $actual = [IndexSmoke]::Read($edit)
    if ($actual -cne $expected) { throw "$name expected '$expected', got '$actual'." }
    Save-EditorCapture $edit "$name.png"
    [IndexSmoke]::Replace($edit,'')
}

function Save-MatrixExamples([IntPtr]$edit, $points) {
    [IndexSmoke]::Type($edit,"a=b`r")
    [IndexSmoke]::Shortcut($edit,'E',13)
    [IndexSmoke]::Type($edit,'a=b')
    Save-MatrixSample $edit "styles-ab-$points" "a=b`na=b"
    [IndexSmoke]::Ctrl($edit,[char]0xbb)
    [IndexSmoke]::Type($edit,'f(z) sin(α) A')
    [IndexSmoke]::Ctrl($edit,'J')
    [IndexSmoke]::Type($edit,'мин')
    [IndexSmoke]::Key($edit,9)
    [IndexSmoke]::Type($edit,'k+1')
    [IndexSmoke]::Key($edit,9)
    Save-MatrixSample $edit "text-$points" 'f(z) sin(α) A_{мин}^{k+1}'

    foreach ($column in 1,2) {
        [IndexSmoke]::Choose($edit,14,$column,0)
        [IndexSmoke]::Choose($edit,11,0,0)
        [IndexSmoke]::Type($edit,'x')
        [IndexSmoke]::Ctrl($edit,'H')
        [IndexSmoke]::Type($edit,'2')
        [IndexSmoke]::Key($edit,9)
        [IndexSmoke]::Key($edit,9)
        [IndexSmoke]::Choose($edit,11,0,3)
        [IndexSmoke]::Type($edit,'1-x')
        [IndexSmoke]::Ctrl($edit,'H')
        [IndexSmoke]::Type($edit,'2')
        for ($i = 0; $i -lt 3; ++$i) { [IndexSmoke]::Key($edit,9) }
        [IndexSmoke]::Type($edit,' dx')
        [IndexSmoke]::Key($edit,9)
        [IndexSmoke]::Type($edit,'0')
        [IndexSmoke]::Key($edit,9)
        [IndexSmoke]::Type($edit,'1')
        [IndexSmoke]::Key($edit,9)
        [IndexSmoke]::Type($edit,' ')
        [IndexSmoke]::Choose($edit,11,1,3)
        [IndexSmoke]::Choose($edit,11,0,3)
        [IndexSmoke]::Type($edit,'x')
        [IndexSmoke]::Key($edit,9)
        [IndexSmoke]::Key($edit,9)
        [IndexSmoke]::Type($edit,'3')
        [IndexSmoke]::Key($edit,9)
        Save-MatrixSample $edit "integral-$column-$points" '∫{frac{x^{2}}{√{1-x^{2}}} dx}{0}{1} √{√{x}}{3}'
    }

    [IndexSmoke]::Choose($edit,10,2,0)
    [IndexSmoke]::Choose($edit,11,0,0)
    foreach ($letter in 'a','b','c','d') {
        [IndexSmoke]::Type($edit,$letter)
        [IndexSmoke]::Key($edit,9)
        if ($letter -ne 'd') { [IndexSmoke]::Choose($edit,11,0,0) }
    }
    [IndexSmoke]::Type($edit,'e')
    for ($i = 0; $i -lt 5; ++$i) { [IndexSmoke]::Key($edit,9) }
    [IndexSmoke]::Choose($edit,16,2,0)
    [IndexSmoke]::Type($edit,'a+b+c+d+e+f')
    [IndexSmoke]::Key($edit,9)
    [IndexSmoke]::Type($edit,'n→∞')
    [IndexSmoke]::Key($edit,9)
    Save-MatrixSample $edit "braces-$points" '{frac{a}{frac{b}{frac{c}{frac{d}{e}}}}}→{a+b+c+d+e+f}{n→∞}'

    [IndexSmoke]::Type($edit,'x')
    for ($i = 0; $i -lt 6; ++$i) { [IndexSmoke]::Ctrl($edit,'H'); [IndexSmoke]::Type($edit,'x') }
    for ($i = 0; $i -lt 6; ++$i) { [IndexSmoke]::Key($edit,9) }
    [IndexSmoke]::Type($edit,"`r")
    [IndexSmoke]::Choose($edit,11,0,0)
    [IndexSmoke]::Key($edit,9)
    [IndexSmoke]::Key($edit,9)
    [IndexSmoke]::Type($edit,"`r")
    Save-MatrixSample $edit "empty-$points" "x^{x^{x^{x^{x^{x^{x}}}}}}`nfrac{}{}`n"
    $long = 'x+' * 511 + 'xy'
    [IndexSmoke]::Type($edit,$long)
    Save-MatrixSample $edit "long-$points" $long
}

foreach ($attempt in 1,2) {
    $timer = [Diagnostics.Stopwatch]::StartNew()
    $startInfo = [Diagnostics.ProcessStartInfo]::new($editorExe)
    $startInfo.UseShellExecute = $false
    $startInfo.WindowStyle = 'Hidden'
    $launch = [Diagnostics.Process]::Start($startInfo)
    $created = $timer.ElapsedMilliseconds
    if ($script:server -and !$launch.WaitForExit(3000)) { throw 'Second process did not exit.' }
    while (($edit = Get-TestEditor) -eq [IntPtr]::Zero) {
        if ($timer.ElapsedMilliseconds -gt 5000) { throw 'No standalone window.' }
        Start-Sleep -Milliseconds 10
    }
    if ([IndexSmoke]::Read($edit) -cne '') { throw 'Expected a new blank formula.' }
    Write-Host "Launch $attempt opened in $($timer.ElapsedMilliseconds) ms (process creation $created ms), PID $($script:server.Id)"
    try {
        Write-Host "DPI $([IndexSmoke]::GetDpiForWindow($edit)), $editorExe"
        if ($attempt -eq 1) { Test-Caret $edit }
        Set-TestSize $edit '14'
        if ($attempt -eq 1) { Test-EditorActions $edit; Test-Backspace $edit; Test-Drag $edit }
        $sample = "x$([char]0x1D62) + $([char]0x03B2)$([char]0xB2) = 42"
        [IndexSmoke]::Replace($edit, $sample)
        if ([IndexSmoke]::Read($edit) -cne $sample) { throw 'Unexpected text.' }
        if ($attempt -eq 1) {
            [IndexSmoke]::Replace($edit, 'x')
            $base = [IndexSmoke]::Caret($edit)
            [IndexSmoke]::Ctrl($edit, 'L')
            $lower = [IndexSmoke]::Caret($edit)
            if ($lower[1] -le $base[1] -or $lower[3] -le $base[3] -or
                ($lower[3]-$lower[1]) -ge ($base[3]-$base[1])) { throw 'Invalid lower caret.' }
            [IndexSmoke]::Type($edit, 'i+1')
            [IndexSmoke]::Key($edit, 0x27) # Right
            [IndexSmoke]::Type($edit, ' + β')
            [IndexSmoke]::Ctrl($edit, 'H')
            $upper = [IndexSmoke]::Caret($edit)
            if ($upper[1] -ge $base[1] -or $upper[3] -ge $base[3] -or
                ($upper[3]-$upper[1]) -ge ($base[3]-$base[1])) { throw 'Invalid upper caret.' }
            [IndexSmoke]::Type($edit, 'n−2')
            [IndexSmoke]::Key($edit, 9) # Tab
            [IndexSmoke]::Type($edit, ' = A')
            [IndexSmoke]::Ctrl($edit, 'J')
            if ($Capture) { Save-EditorCapture $edit 'editor-fields.png' }
            [IndexSmoke]::Type($edit, 'мин')
            [IndexSmoke]::Key($edit, 9)
            [IndexSmoke]::Type($edit, 'k+1')
            if ([IndexSmoke]::Read($edit) -cne 'x_{i+1} + β^{n−2} = A_{мин}^{k+1}') { throw 'Invalid fields.' }
            if ($Capture) { Save-EditorCapture $edit 'editor.png' }
            [IndexSmoke]::Key($edit, 0x28) # Down to the other field
            [IndexSmoke]::Key($edit, 0x23)
            [IndexSmoke]::Type($edit, '2')
            if ([IndexSmoke]::Read($edit) -cne 'x_{i+1} + β^{n−2} = A_{мин2}^{k+1}') {
                throw "Down missed field. Got $([IndexSmoke]::Read($edit))"
            }
            [IndexSmoke]::Ctrl($edit, 'Z')
            [IndexSmoke]::Key($edit, 0x27)
            [IndexSmoke]::Type($edit, '!')
            if ([IndexSmoke]::Read($edit) -cne 'x_{i+1} + β^{n−2} = A_{мин}^{k+1}!') { throw 'Right split a pair.' }
            [IndexSmoke]::Ctrl($edit, 'Z')
            [IndexSmoke]::Click($edit, $lower[0], ($lower[1]+$lower[3])/2)
            [IndexSmoke]::Type($edit, 'j')
            if ([IndexSmoke]::Read($edit) -cne 'x_{ji+1} + β^{n−2} = A_{мин}^{k+1}') {
                throw "Click missed field. Base $base, lower $lower, upper $upper. Got $([IndexSmoke]::Read($edit))"
            }
            [IndexSmoke]::Ctrl($edit, 'Z')
            [IndexSmoke]::Key($edit, 0x23) # End
            [IndexSmoke]::Ctrl($edit, 'H')
            [IndexSmoke]::Type($edit, '12')
            if ([IndexSmoke]::Read($edit) -cne 'x_{i+1^{12}} + β^{n−2} = A_{мин}^{k+1}') { throw 'Nested input failed.' }
            Write-Host "Caret heights: base $($base[3]-$base[1]), lower $($lower[3]-$lower[1]), upper $($upper[3]-$upper[1])"
            [IndexSmoke]::Command($edit, 32774) # zoom in while nested
            $nested = [IndexSmoke]::Caret($edit)
            [IndexSmoke]::Command($edit, 32775)
            $normal = [IndexSmoke]::Caret($edit)
            if (($nested[3]-$nested[1]) -le ($normal[3]-$normal[1])) { throw 'Caret did not scale.' }

            [IndexSmoke]::Replace($edit, '=')
            $equalsEnd = [IndexSmoke]::Caret($edit)
            [IndexSmoke]::Key($edit, 0x24) # Home
            $equalsStart = [IndexSmoke]::Caret($edit)
            [IndexSmoke]::Replace($edit, 'a=b')
            [IndexSmoke]::Key($edit, 0x24)
            [IndexSmoke]::Key($edit, 0x27)
            $before = [IndexSmoke]::Caret($edit)
            [IndexSmoke]::Key($edit, 0x27)
            $after = [IndexSmoke]::Caret($edit)
            if (($after[0]-$before[0]) -le ($equalsEnd[0]-$equalsStart[0])) { throw 'Missing math relation spacing.' }
            [IndexSmoke]::Ctrl($edit, 'A')
            [IndexSmoke]::Shortcut($edit, 'E', 13) # Text
            [IndexSmoke]::Key($edit, 0x24)
            [IndexSmoke]::Key($edit, 0x27)
            $textBefore = [IndexSmoke]::Caret($edit)
            [IndexSmoke]::Key($edit, 0x27)
            $textAfter = [IndexSmoke]::Caret($edit)
            if (($textAfter[0]-$textBefore[0]) -ge ($after[0]-$before[0])) { throw 'Unexpected relation spacing in text.' }
            [IndexSmoke]::Ctrl($edit, 'Z')
            [IndexSmoke]::Key($edit, 0x23) # End
            $firstLine = [IndexSmoke]::Caret($edit)
            [IndexSmoke]::PostKey($edit, 13) # Enter, translated by the window message loop
            $wait = [Diagnostics.Stopwatch]::StartNew()
            while ([IndexSmoke]::Read($edit) -cne "a=b`n") {
                if ($wait.ElapsedMilliseconds -gt 3000) { throw 'Enter did not create a line.' }
                Start-Sleep -Milliseconds 10
            }
            $nextLine = [IndexSmoke]::Caret($edit)
            if ($nextLine[1] -le $firstLine[1] -or $nextLine[0] -ge $firstLine[0]) { throw 'Invalid new line caret.' }
            [IndexSmoke]::Type($edit, "c=d`r`r")
            [IndexSmoke]::Key($edit, 0x26) # Up
            [IndexSmoke]::Key($edit, 0x26)
            [IndexSmoke]::Key($edit, 0x23)
            [IndexSmoke]::Type($edit, '!')
            if ([IndexSmoke]::Read($edit) -cne "a=b`nc=d!`n`n") { throw 'Line navigation failed.' }
            [IndexSmoke]::Ctrl($edit, 'Z')
            [IndexSmoke]::Click($edit, $nextLine[0], ($nextLine[1]+$nextLine[3])/2)
            [IndexSmoke]::Type($edit, '!')
            if ([IndexSmoke]::Read($edit) -cne "a=b`n!c=d`n`n") { throw 'Click missed the second line.' }
            [IndexSmoke]::Ctrl($edit, 'Z')
            if ($Capture) { Save-EditorCapture $edit 'editor-lines.png' }
            Write-Host 'PASS: Enter, per-line navigation, mouse, undo and automatic relation spacing.'
        }
        if ($attempt -eq 2) {
            $columns = 4,3,5,4,6,2,2,5,4,4,4,2,3,3,3,4,3,5,3,2
            $cells = 18,12,44,33,48,18,20,59,30,25,36,10,15,5,33,22,36,40,12,6
            $expectedCells = @{
                '2,5' = 'not{}'; '2,8' = '/{}'
                '1,1' = [string][char]0x200b; '1,2' = [string][char]0x200a; '3,9' = '∙'
                '4,19' = '⥂'; '4,20' = '⥄'; '4,22' = [string][char]0xf084; '4,23' = [string][char]0xf085
                '9,19' = 'ϒ'; '9,24' = 'Υ'; '15,11' = '↔{}'; '15,15' = '↔{}'
            }
            $checked = 0
            [IndexSmoke]::Replace($edit,'')
            $hint = [IndexSmoke]::Pane($edit,1006)
            $menu = [IndexSmoke]::OpenPalette($edit,10)
            [IndexSmoke]::Hover($menu,10,0,0)
            if (![IndexSmoke]::IsWindowVisible($hint) -or [IndexSmoke]::Read($hint).Trim() -cne 'Круглые скобки (Ctrl+9)') {
                throw 'Missing shortcut in status line.'
            }
            if ($Capture) { Save-WindowCapture ([IndexSmoke]::Root($edit)) 'palette-hint.png' $menu }
            [IndexSmoke]::Hover($menu,10,3,7)
            if ([IndexSmoke]::IsWindowVisible($hint)) { throw 'Hint on blank cell.' }
            [IndexSmoke]::PostKey($edit,0x27)
            [IndexSmoke]::PostKey($edit,0x27)
            for ($tick = 0; $tick -lt 100 -and [IndexSmoke]::Read($hint).Trim() -cne 'Квадратные скобки (Ctrl+[)'; ++$tick) {
                Start-Sleep -Milliseconds 10
            }
            if ([IndexSmoke]::Read($hint).Trim() -cne 'Квадратные скобки (Ctrl+[)') { throw 'Keyboard hint missing.' }
            [IndexSmoke]::PostKey($edit,27)
            for ($tick = 0; $tick -lt 100 -and [IndexSmoke]::IsWindowVisible($menu); ++$tick) {
                Start-Sleep -Milliseconds 10
            }
            if ([IndexSmoke]::IsWindowVisible($hint)) { throw 'Hint remained after Escape.' }
            Write-Host 'PASS: pointer and keyboard hints, blank cell and Escape.'
            for ($group = 0; $group -lt $columns.Length; $group++) {
                if ($Capture) {
                    $popup = [IndexSmoke]::OpenPalette($edit,$group)
                    Start-Sleep -Milliseconds 100
                    try { Save-WindowCapture $popup ('palette-{0:d2}.png' -f $group) }
                    finally { [IndexSmoke]::PostKey($edit,27) }
                    for ($tick = 0; $tick -lt 100 -and [IndexSmoke]::IsWindowVisible($popup); ++$tick) {
                        Start-Sleep -Milliseconds 10
                    }
                    if ([IndexSmoke]::IsWindowVisible($popup)) { throw 'Palette still visible after Escape.' }
                }
                $first = if ($group -in 1,2) { 1 } else { 0 }
                $count = if ($AllCells) { $cells[$group] } else { $first + 1 }
                for ($i = $first; $i -lt $count; ++$i) {
                    if (($group -eq 2 -and $i -in 14,19,29) -or ($group -eq 10 -and $i -eq 31) -or
                        ($group -eq 14 -and $i -ge 27 -and $i % 3 -eq 0)) { continue }
                    $column = $i % $columns[$group]
                    $row = [Math]::Floor($i / $columns[$group])
                    [IndexSmoke]::Choose($edit,$group,$column,$row)
                    if ($group -eq 18 -and $i -ge 9) {
                        $dialog = Wait-IndexDialog $edit 'Матрица'
                        [IndexSmoke]::Button($dialog,1)
                        for ($tick = 0; $tick -lt 100 -and ![IndexSmoke]::Read($edit); ++$tick) {
                            Start-Sleep -Milliseconds 10
                        }
                    }
                    $actual = [IndexSmoke]::Read($edit)
                    if (!$actual.Length) { throw "No insertion from palette $group cell $i" }
                    $expected = $expectedCells["$group,$i"]
                    if ($expected -and $actual -cne $expected) { throw "Palette $group cell $i gave $actual, expected $expected" }
                    [IndexSmoke]::Ctrl($edit,'Z')
                    if ([IndexSmoke]::Read($edit).Length) { throw "Undo failed for palette $group cell $i" }
                    ++$checked
                }
            }
            Write-Host "PASS: $checked cells, 20 palettes and undo."
            if ($AllCells) { Test-IntegralCells $edit }
            [IndexSmoke]::Choose($edit,11,0,0)
            [IndexSmoke]::Type($edit,'a')
            [IndexSmoke]::Key($edit,0x28)
            [IndexSmoke]::Type($edit,'b')
            [IndexSmoke]::Key($edit,0x26)
            [IndexSmoke]::Type($edit,'c')
            if ([IndexSmoke]::Read($edit) -cne 'frac{ac}{b}') { throw 'Vertical fraction navigation failed.' }
            [IndexSmoke]::Replace($edit,'')
            [IndexSmoke]::Choose($edit,14,1,0)
            if ([IndexSmoke]::Read($edit) -cne '∫{}{}{}') { throw 'Missing upper limit.' }
            [IndexSmoke]::Replace($edit,'')
            [IndexSmoke]::Choose($edit,14,2,1)
            if ([IndexSmoke]::Read($edit) -cne '∫{}{}') { throw 'Expected only a lower limit.' }
            [IndexSmoke]::Replace($edit,'')
            foreach ($points in 14,12) {
                if ($points -eq 12) { Set-TestSize $edit '12' }
                [IndexSmoke]::ComparisonSample($edit)
                if ($Capture) {
                    $name = if ($points -eq 14) { 'templates.png' } else { 'templates-12.png' }
                    Save-EditorCapture $edit $name
                }
                [IndexSmoke]::Replace($edit,'')
                [IndexSmoke]::TemplateSample($edit,$true)
                if ($Capture) { Save-EditorCapture $edit "fences-$points.png" }
                if ($points -eq 14) { Test-FencePositions $edit }
                [IndexSmoke]::Replace($edit,'')
                if ($Capture) { Save-MatrixExamples $edit $points }
            }
            Write-Host 'PASS: 20 palette popups, undo, nested templates and limits.'
        }
    } finally { Close-TestStandalone $edit }
    $timer.Restart()
    while ([IndexSmoke]::IsWindowVisible($edit)) {
        if ($timer.ElapsedMilliseconds -gt 3000) { throw 'Editor did not close.' }
        Start-Sleep -Milliseconds 10
    }
    if ($script:server.HasExited) { throw 'Server exited.' }
}
Write-Host 'PASS: standalone launch and background reuse.'
