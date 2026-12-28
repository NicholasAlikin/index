# Interactive Windows session. Send messages only to the new test windows.
param([switch]$Capture, [switch]$Word)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'EditorDriver.ps1')
if ((Get-TestEditor) -ne [IntPtr]::Zero) { throw 'Close index windows before this test.' }

$source = '\int_0^1 \frac{x^2}{\sqrt{1-x^2}}\,dx'
$integral = '∫{frac{x^{2}}{√{1-x^{2}}}' + [char]0x2009 + 'dx}{0}{1}'
if (-not ('LatexWindow' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class LatexWindow {
    [DllImport("user32", CharSet=CharSet.Unicode)] public static extern bool PostMessage(
        IntPtr hwnd, uint msg, IntPtr w, IntPtr l);
    [DllImport("user32")] public static extern bool IsWindowEnabled(IntPtr hwnd);
    [DllImport("user32", CharSet=CharSet.Unicode)] static extern IntPtr SendMessageTimeout(
        IntPtr hwnd, uint msg, IntPtr w, IntPtr l, uint flags, uint ms, out IntPtr result);
    static IntPtr Send(IntPtr edit, uint msg, IntPtr value) {
        IntPtr result;
        if (SendMessageTimeout(edit, msg, IntPtr.Zero, value, 2, 3000, out result) == IntPtr.Zero)
            throw new Exception("LaTeX input did not respond.");
        return result;
    }
    // WM_SETTEXT may suppress EN_CHANGE on a multiline edit.
    public static void Replace(IntPtr edit, string text) {
        Send(edit, 0x00B1, (IntPtr)(-1)); // EM_SETSEL
        var buffer = Marshal.StringToHGlobalUni(text);
        try { Send(edit, 0x00C2, buffer); } // EM_REPLACESEL
        finally { Marshal.FreeHGlobal(buffer); }
    }
    public static string Selection(IntPtr edit, string text) {
        int range = Send(edit, 0x00B0, IntPtr.Zero).ToInt32(); // EM_GETSEL
        int start = range & 65535;
        return text.Substring(start, (range >> 16) - start);
    }
}
'@
}

function Wait-LatexEditor {
    $timer = [Diagnostics.Stopwatch]::StartNew()
    while (($window = Get-TestEditor) -eq [IntPtr]::Zero) {
        if ($timer.ElapsedMilliseconds -gt 10000) { throw 'No editor window.' }
        Start-Sleep -Milliseconds 20
    }
    return $window
}

function Close-LatexEditor([IntPtr]$edit, [bool]$apply) {
    [IndexSmoke]::Finish($edit, $apply)
    $timer = [Diagnostics.Stopwatch]::StartNew()
    while ([IndexSmoke]::IsWindowVisible($edit)) {
        if ($timer.ElapsedMilliseconds -gt 10000) { throw 'Editor did not close.' }
        Start-Sleep -Milliseconds 20
    }
    if ($script:server.HasExited) { throw 'Server exited.' }
}

function Assert-LatexFormula([IntPtr]$edit, [string]$expected) {
    $actual = [IndexSmoke]::Read($edit)
    if ($actual -cne $expected) { throw "Expected '$expected', got '$actual'." }
}

function Invoke-LatexPanel([IntPtr]$edit, [string]$latex, [switch]$Cancel) {
    $before = [IndexSmoke]::Read($edit)
    $frame = [IndexSmoke]::Root($edit)
    if (![LatexWindow]::PostMessage($frame, 0x0111, 32812, 0)) { throw 'Could not post ID_LATEX_INSERT.' }
    $timer = [Diagnostics.Stopwatch]::StartNew()
    do {
        if ($timer.ElapsedMilliseconds -gt 5000) { throw 'No LaTeX dialog.' }
        Start-Sleep -Milliseconds 20
        $modal = [IndexSmoke]::GetLastActivePopup($frame)
    } until ($modal -and $modal -ne $frame -and [IndexSmoke]::IsWindowVisible($modal))
    if ([IndexSmoke]::Read($modal) -cne 'Вставить LaTeX') { throw 'Unexpected dialog.' }
    try {
        $field = [IndexSmoke]::GetDlgItem($modal, 2700)
        $status = [IndexSmoke]::GetDlgItem($modal, 2701)
        $jump = [IndexSmoke]::GetDlgItem($modal, 2702)
        $ok = [IndexSmoke]::GetDlgItem($modal, 1)
        if ([IndexSmoke]::Read($field) -or [LatexWindow]::IsWindowEnabled($ok)) { throw 'Expected empty input.' }
        if ($Cancel) {
            $bad = 'x+\wrong+y'
            [LatexWindow]::Replace($field, $bad)
            if ([LatexWindow]::IsWindowEnabled($ok) -or ![IndexSmoke]::IsWindowVisible($jump) -or
                ![IndexSmoke]::Read($status)) { throw 'Missing LaTeX error.' }
            [IndexSmoke]::Button($modal, 2702)
            if ([IndexSmoke]::Read($field) -cne $bad -or [LatexWindow]::Selection($field, $bad) -cne '\wrong') {
                throw 'Unknown command was lost or incorrectly selected.'
            }
            if ($Capture) { Save-WindowCapture $modal 'latex-error.png' }
        }
        [LatexWindow]::Replace($field, $latex)
        if (![LatexWindow]::IsWindowEnabled($ok) -or [IndexSmoke]::IsWindowVisible($jump)) {
            throw "Rejected '$latex': $([IndexSmoke]::Read($status))"
        }
        Assert-LatexFormula $edit $before
        if ($Cancel -and $Capture) {
            # Let the disabled -> enabled button animation finish.
            Start-Sleep -Milliseconds 250
            Save-WindowCapture $modal 'latex-preview.png'
        }
        if ($Cancel) { [IndexSmoke]::Button($modal, 2) } else { [IndexSmoke]::Button($modal, 1) }
        $timer.Restart()
        while ([IndexSmoke]::IsWindowVisible($modal) -or ![LatexWindow]::IsWindowEnabled($frame)) {
            if ($timer.ElapsedMilliseconds -gt 5000) { throw 'LaTeX dialog did not close.' }
            Start-Sleep -Milliseconds 20
        }
        if ($Cancel) { Assert-LatexFormula $edit $before }
    } finally {
        if ([IndexSmoke]::IsWindowVisible($modal)) { [IndexSmoke]::Button($modal, 2) }
    }
}

function Get-IntegralStops([IntPtr]$edit) {
    Assert-LatexFormula $edit $integral
    # 24 UTF-16 units including the eight fields' boundaries.
    [IndexSmoke]::Key($edit, 0x24)
    [IndexSmoke]::Caret($edit) -join ','
    for ($i = 1; $i -le 24; ++$i) {
        [IndexSmoke]::Key($edit, 0x27)
        [IndexSmoke]::Caret($edit) -join ','
    }
}

$launch = Start-Process -FilePath $editorExe -WindowStyle Hidden -PassThru
if ($script:server -and !$launch.WaitForExit(3000)) { throw 'Second launch did not exit.' }
$edit = Wait-LatexEditor
try {
    Assert-LatexFormula $edit ''
    [IndexSmoke]::Type($edit, 'q+x+z')
    [IndexSmoke]::Key($edit, 0x25)
    [IndexSmoke]::Key($edit, 0x25)
    $end = [IndexSmoke]::Caret($edit)
    [IndexSmoke]::Key($edit, 0x25)
    [IndexSmoke]::Extend($edit, $end)
    Invoke-LatexPanel $edit $source -Cancel
    Invoke-LatexPanel $edit $source
    Assert-LatexFormula $edit "q+$integral+z"
    [IndexSmoke]::Ctrl($edit, 'Z')
    Assert-LatexFormula $edit 'q+x+z'
    [IndexSmoke]::Type($edit, 'y')
    Assert-LatexFormula $edit 'q+y+z'

    [IndexSmoke]::Replace($edit, '')
    [IndexSmoke]::Choose($edit, 14, 2, 0)
    [IndexSmoke]::Choose($edit, 11, 0, 0)
    [IndexSmoke]::Type($edit, 'x')
    [IndexSmoke]::Ctrl($edit, 'H')
    [IndexSmoke]::Type($edit, '2')
    [IndexSmoke]::Key($edit, 9)
    [IndexSmoke]::Key($edit, 9)
    [IndexSmoke]::Choose($edit, 11, 0, 3)
    [IndexSmoke]::Type($edit, '1-x')
    [IndexSmoke]::Ctrl($edit, 'H')
    [IndexSmoke]::Type($edit, '2')
    for ($i = 0; $i -lt 3; ++$i) { [IndexSmoke]::Key($edit, 9) }
    [IndexSmoke]::Choose($edit, 1, 0, 1)
    foreach ($value in 'dx', '0', '1') {
        [IndexSmoke]::Type($edit, $value)
        [IndexSmoke]::Key($edit, 9)
    }
    $manual = Get-IntegralStops $edit
    [IndexSmoke]::Replace($edit, '')
    Invoke-LatexPanel $edit $source
    $imported = Get-IntegralStops $edit
    if (($manual -join '|') -cne ($imported -join '|')) { throw 'Manual and imported caret positions differ.' }
    if ($Capture) { Save-EditorCapture $edit 'latex-import.png' }

    [IndexSmoke]::Key($edit, 0x24)
    $fields = @{ 1='a'; 2='b'; 4='c'; 7='d'; 8='e'; 12='f'; 20='g'; 22='h' }
    for ($i = 1; $i -le 22; ++$i) {
        [IndexSmoke]::Key($edit, 0x27)
        if ($fields[$i]) { [IndexSmoke]::Type($edit, $fields[$i]) }
    }
    Assert-LatexFormula $edit ('∫{afrac{bx^{c2}}{d√{e1-x^{f2}}}' + [char]0x2009 + 'dx}{g0}{h1}')
    Write-Host 'PASS: LaTeX diagnostics, cancel, selection, undo, 25 caret positions, edits in all eight fields.'
} finally {
    Close-TestStandalone $edit
}

if (!$Word) { return }
Assert-IndexRegistration
$path = Join-Path $PSScriptRoot "..\build\LatexSmoke-$([guid]::NewGuid()).docx"
$app = $doc = $shape = $edit = $null
$owned = $false
try {
    Write-Host "Existing WINWORD processes: $((Get-Process WINWORD -ErrorAction SilentlyContinue).Id)"
    $app = New-Object -ComObject Word.Application
    if ($app.Visible -or $app.Documents.Count) { throw 'Expected a separate hidden Word instance.' }
    $owned = $true
    $doc = $app.Documents.Add()
    $shape = $doc.InlineShapes.AddOLEObject($className)
    if ((Get-TestEditor) -eq [IntPtr]::Zero) { $shape.OLEFormat.DoVerb(0) }
    $edit = Wait-LatexEditor
    Assert-LatexFormula $edit ''
    Invoke-LatexPanel $edit $source
    Assert-LatexFormula $edit $integral
    Close-LatexEditor $edit $true
    $edit = $null
    $doc.SaveAs2($path, 16, $false, '', $false)
    $doc.Close(0)
    $doc = $null
    $revised = $integral.Replace('{0}{1}', '{0}{n}')
    foreach ($change in $true, $false) {
        $doc = $app.Documents.Open($path, $false, $false, $false)
        if ($doc.InlineShapes.Count -ne 1) { throw 'Expected one embedded formula.' }
        $shape = $doc.InlineShapes.Item(1)
        if ($shape.OLEFormat.ProgID -ne $className -or $shape.Width -le 0 -or $shape.Height -le 0) {
            throw 'Invalid formula in DOCX.'
        }
        if ((Get-TestEditor) -ne [IntPtr]::Zero) { throw 'Unexpected open editor.' }
        $shape.OLEFormat.DoVerb(0)
        $edit = Wait-LatexEditor
        if ($change) {
            Assert-LatexFormula $edit $integral
            [IndexSmoke]::Key($edit, 0x25)
            [IndexSmoke]::Key($edit, 8)
            [IndexSmoke]::Type($edit, 'n')
        }
        Assert-LatexFormula $edit $revised
        Close-LatexEditor $edit $change
        $edit = $null
        if ($change) { $doc.Save() }
        $doc.Close(0)
        $doc = $null
    }
    Write-Host "PASS: imported LaTeX, saved DOCX, reopened, edited upper limit, reopened again. $path"
} finally {
    try {
        if ($edit -and [IndexSmoke]::IsWindowVisible($edit)) { Close-LatexEditor $edit $false }
    } finally {
        try { if ($doc) { $doc.Close(0) } }
        finally {
            if ($owned -and !$app.Visible -and !$app.Documents.Count) { $app.Quit(0) }
            $shape = $doc = $app = $null
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
        }
    }
}
