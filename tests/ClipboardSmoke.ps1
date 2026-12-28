# Default to an empty clipboard. Never read or save previous contents.
param([switch]$ReplaceClipboard, [switch]$Matrix)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'EditorDriver.ps1')
Add-Type -AssemblyName System.Windows.Forms
Add-Type -TypeDefinition @'
using System.Runtime.InteropServices;
public static class ClipboardCheck {
    [DllImport("user32", SetLastError=true)] public static extern int CountClipboardFormats();
    [DllImport("user32", CharSet=CharSet.Unicode)] public static extern uint RegisterClipboardFormat(string name);
    [DllImport("user32")] public static extern bool IsClipboardFormatAvailable(uint id);
    [DllImport("user32")] public static extern uint GetClipboardSequenceNumber();
    [DllImport("user32")] public static extern System.IntPtr GetClipboardOwner();
    [DllImport("user32")] public static extern uint GetWindowThreadProcessId(System.IntPtr hwnd, out int pid);
}
'@
Assert-IndexRegistration
function Get-TestClipboardSequence {
    $ownerId = 0
    [void][ClipboardCheck]::GetWindowThreadProcessId([ClipboardCheck]::GetClipboardOwner(),[ref]$ownerId)
    if ($ownerId -ne $script:server.Id) { throw "Clipboard not owned by index at line $($MyInvocation.ScriptLineNumber), owner PID $ownerId." }
    [ClipboardCheck]::GetClipboardSequenceNumber()
}

function Assert-MatrixCopy([IntPtr]$edit, [string]$sample) {
    if ([IndexSmoke]::Read($edit) -cne $sample) { throw "Incorrect matrix contents $([IndexSmoke]::Read($edit))." }
    [IndexSmoke]::Key($edit,0x25) # Last cell
    [IndexSmoke]::PostCommand($edit,32817)
    $dialog = Wait-IndexDialog $edit 'Матрица'
    try {
        foreach ($id in 2802,2803,2806,2811) {
            if (![IndexSmoke]::Checked($dialog,$id)) { throw "Matrix lost setting $id." }
        }
    } finally { [IndexSmoke]::Button($dialog,2) }
}

if ((Get-TestEditor) -ne [IntPtr]::Zero) { throw 'Close index windows before this test.' }
# Never request an existing data object or enumerate its formats.
$before = [ClipboardCheck]::GetClipboardSequenceNumber()
if (!$before -or (!$ReplaceClipboard -and ([ClipboardCheck]::CountClipboardFormats() -ne 0 -or
    [Runtime.InteropServices.Marshal]::GetLastWin32Error() -ne 0))) {
    Write-Host 'SKIP: clipboard occupied or unavailable, left untouched.'
    return
}
$sample = 'y_{i+1} = π'
$word = $doc = $edit = $null
$standalone = $true
$owned = $false
$restoreAt = $null
try {
    Write-Host "Existing WINWORD processes: $((Get-Process WINWORD -ErrorAction SilentlyContinue).Id)"
    $word = New-Object -ComObject Word.Application
    if ($word.Visible -or $word.Documents.Count) { throw 'Expected a separate hidden Word instance.' }
    $owned = $true
    $doc = $word.Documents.Add()
    $startInfo = [Diagnostics.ProcessStartInfo]::new($editorExe)
    $startInfo.UseShellExecute = $false
    $startInfo.WindowStyle = 'Hidden'
    $launch = [Diagnostics.Process]::Start($startInfo)
    if ($script:server -and !$launch.WaitForExit(3000)) { throw 'Second process did not exit.' }
    $timer = [Diagnostics.Stopwatch]::StartNew()
    while (($edit = Get-TestEditor) -eq [IntPtr]::Zero) {
        if ($timer.ElapsedMilliseconds -gt 5000) { throw 'No standalone window.' }
        Start-Sleep -Milliseconds 20
    }
    if ([IndexSmoke]::Read($edit) -cne '') { throw 'Expected an empty editor.' }
    if ([IndexSmoke]::IsWindowVisible([IndexSmoke]::Pane($edit,1002))) { throw 'Unexpected copy button.' }
    [IndexSmoke]::Type($edit, 'q+')
    [IndexSmoke]::Type($edit, 'y')
    [IndexSmoke]::Ctrl($edit, 'L')
    [IndexSmoke]::Type($edit, 'i+1')
    [IndexSmoke]::Key($edit, 9)
    [IndexSmoke]::Type($edit, ' = π')
    [IndexSmoke]::Type($edit,'+z')
    [IndexSmoke]::Key($edit,0x25)
    [IndexSmoke]::Key($edit,0x25)
    $end = [IndexSmoke]::Caret($edit)
    [IndexSmoke]::Key($edit,0x24)
    [IndexSmoke]::Key($edit,0x27)
    [IndexSmoke]::Key($edit,0x27)
    [IndexSmoke]::Extend($edit, $end)
    [IndexSmoke]::Shortcut($edit,'B',13)
    $whole = "q+$sample+z"
    if ([ClipboardCheck]::GetClipboardSequenceNumber() -ne $before) { throw 'Clipboard changed.' }
    [IndexSmoke]::Ctrl($edit,'C')
    $restoreAt = Get-TestClipboardSequence
    if (![IndexSmoke]::IsWindowVisible($edit) -or [IndexSmoke]::Read($edit) -cne $whole) { throw 'Ctrl+C changed source.' }
    $doc.Content.Text = 'a  a'
    $doc.Content.Font.Name = 'Times New Roman'
    $doc.Content.Font.Size = 14
    if ((Get-TestClipboardSequence) -ne $restoreAt) { throw 'Clipboard changed before Word paste.' }
    # Execute Word's own Ctrl+V binding in this hidden instance only. Never
    # send keys to the foreground window or run a custom command / macro.
    $doc.Range(2,2).Select()
    $paste = $word.FindKey($word.BuildKeyCode(512,86)) # wdKeyControl, wdKeyV
    if ($paste.KeyCategory -ne 1 -or $paste.Command -ne 'EditPaste') {
        throw "Nonstandard Word Ctrl+V binding: $($paste.Command)"
    }
    if ((Get-TestClipboardSequence) -ne $restoreAt) { throw 'Clipboard changed before Ctrl+V.' }
    $paste.Execute()
    if ($doc.InlineShapes.Count -ne 1) { throw 'Expected an inline shape.' }
    $shape = $doc.InlineShapes.Item(1)
    if ($shape.OLEFormat.ProgID -ne $className) { throw 'Expected an embedded formula.' }
    $xml = [xml]$doc.Content.WordOpenXML
    $ole = $xml.GetElementsByTagName('o:OLEObject')[0]
    $position = [int]$ole.ParentNode.ParentNode.rPr.position.val
    if ($position -ge 0) { throw 'Missing automatic Word baseline.' }
    Write-Host "Word before save: $($shape.OLEFormat.ProgID), shift $($position/2) pt"
    $path = Join-Path $PSScriptRoot "..\build\ClipboardSmoke-$([guid]::NewGuid()).docx"
    $doc.SaveAs2($path,16,$false,'',$false)
    Write-Host "Saved $path"
    if (![IndexSmoke]::IsWindowVisible($edit)) { throw 'Standalone closed during paste.' }
    $restoreAt = Get-TestClipboardSequence
    $fragment = [ClipboardCheck]::RegisterClipboardFormat('index.Fragment.1')
    if (![ClipboardCheck]::IsClipboardFormatAvailable($fragment)) { throw 'Missing index.Fragment.1.' }
    if ([Windows.Forms.Clipboard]::GetText() -cne $sample) { throw 'Incorrect Unicode text.' }
    [IndexSmoke]::Replace($edit,'')
    [IndexSmoke]::Ctrl($edit,'V')
    [IndexSmoke]::Ctrl($edit,'A')
    $style = [IndexSmoke]::Read([IndexSmoke]::Pane($edit,1004))
    if ([IndexSmoke]::Read($edit) -cne $sample -or !$style.Contains('Вектор')) { throw 'Lost styled fields.' }
    $restoreAt = Get-TestClipboardSequence
    Set-TestZoom $edit 800
    [IndexSmoke]::Ctrl($edit,'C')
    $timer.Restart()
    while ([ClipboardCheck]::GetClipboardSequenceNumber() -eq $restoreAt) {
        if ($timer.ElapsedMilliseconds -gt 3000) { throw 'Ctrl+C did not copy after zoom.' }
        Start-Sleep -Milliseconds 30
    }
    Start-Sleep -Milliseconds 120
    $restoreAt = Get-TestClipboardSequence
    if (![IndexSmoke]::IsWindowVisible($edit)) { throw 'Ctrl+C closed standalone.' }
    $doc.Range(0,0).Select()
    if ((Get-TestClipboardSequence) -ne $restoreAt) { throw 'Clipboard changed before second paste.' }
    $paste.Execute()
    $other = $doc.InlineShapes.Item(1)
    if ($doc.InlineShapes.Count -ne 2 -or $other.Width -ne $shape.Width -or $other.Height -ne $shape.Height) {
        throw 'Editor zoom changed Word dimensions.'
    }
    Write-Host "PASS: 200% and 800% paste at $($shape.Width) x $($shape.Height) pt in Word."
    $other.Delete()
    $restoreAt = Get-TestClipboardSequence
    Close-TestStandalone $edit
    $standalone = $false
    $shape.OLEFormat.DoVerb(0)
    $edit = Get-TestEditor
    if (!$edit -or [IndexSmoke]::Read($edit) -cne $sample) { throw 'Pasted source did not round-trip.' }
    if ([IndexSmoke]::IsWindowVisible([IndexSmoke]::Pane($edit,1002))) { throw 'Unexpected update button.' }
    # Copy a changed draft from a Word edit session, then cancel. This must
    # neither overwrite the original object nor close its editor on copy.
    [IndexSmoke]::Type($edit,'+1')
    if ((Get-TestClipboardSequence) -ne $restoreAt) { throw 'Clipboard changed before second copy.' }
    [IndexSmoke]::Shortcut($edit,'C',13)
    $restoreAt = Get-TestClipboardSequence
    if (![IndexSmoke]::IsWindowVisible($edit) -or [Windows.Forms.Clipboard]::GetText() -cne "$sample+1") {
        throw 'Copying the full draft failed.'
    }
    $restoreAt = Get-TestClipboardSequence
    [IndexSmoke]::Finish($edit, $false)
    $timer.Restart()
    while ([IndexSmoke]::IsWindowVisible($edit)) {
        if ($timer.ElapsedMilliseconds -gt 5000) { throw 'Cancel failed.' }
        Start-Sleep -Milliseconds 20
    }
    $shape.OLEFormat.DoVerb(0)
    $edit = Get-TestEditor
    if (!$edit -or [IndexSmoke]::Read($edit) -cne $sample) { throw 'Copy committed draft into Word.' }
    Write-Host "PASS: selected fragment, Unicode, internal paste, standalone -> clipboard -> Word -> DoVerb(0) -> '$sample'"
    if ($Matrix) {
        # Use the open test draft as a source. The second object must keep
        # the matrix even when the original edit is cancelled.
        [IndexSmoke]::Replace($edit,'')
        [IndexSmoke]::Choose($edit,18,2,0)
        [IndexSmoke]::PostCommand($edit,32817)
        $dialog = Wait-IndexDialog $edit 'Матрица'
        try {
            foreach ($id in 2802,2803,2806,2811) { [IndexSmoke]::Button($dialog,$id) }
            $grid = [IndexSmoke]::GetDlgItem($dialog,2812)
            [IndexSmoke]::Key($grid,0x27)
            [IndexSmoke]::Key($grid,32)
            [IndexSmoke]::Button($dialog,1)
        } finally {
            if ([IndexSmoke]::IsWindowVisible($dialog)) { [IndexSmoke]::Button($dialog,2) }
        }
        [IndexSmoke]::Choose($edit,11,0,0)
        foreach ($value in 'a','b','','12','α','34') { # Leave fraction, then first cell
            [IndexSmoke]::Type($edit,$value)
            [IndexSmoke]::Key($edit,9)
        }
        $matrixText = 'matrix{{frac{a}{b}}{12}}{{α}{34}}'
        if ([IndexSmoke]::Read($edit) -cne $matrixText) { throw "Unexpected source matrix $([IndexSmoke]::Read($edit))." }
        [IndexSmoke]::Ctrl($edit,'A')
        if ((Get-TestClipboardSequence) -ne $restoreAt) { throw 'Clipboard changed before matrix copy.' }
        [IndexSmoke]::Ctrl($edit,'C')
        $restoreAt = Get-TestClipboardSequence
        if ([Windows.Forms.Clipboard]::GetText() -cne $matrixText) { throw 'Incorrect matrix Unicode text.' }
        [IndexSmoke]::Replace($edit,'')
        if ((Get-TestClipboardSequence) -ne $restoreAt) { throw 'Clipboard changed before matrix paste.' }
        [IndexSmoke]::Ctrl($edit,'V')
        Assert-MatrixCopy $edit $matrixText
        [IndexSmoke]::Finish($edit,$false)
        $timer.Restart()
        while ([IndexSmoke]::IsWindowVisible($edit)) {
            if ($timer.ElapsedMilliseconds -gt 5000) { throw 'Cannot cancel matrix source.' }
            Start-Sleep -Milliseconds 20
        }
        $doc.Range(0,0).Select()
        if ((Get-TestClipboardSequence) -ne $restoreAt) { throw 'Clipboard changed before Word matrix paste.' }
        $paste.Execute()
        if ($doc.InlineShapes.Count -ne 2) { throw 'Missing matrix object.' }
        $restoreAt = Get-TestClipboardSequence
        $doc.Save()
        $doc.Close(0)
        $doc = $word.Documents.Open($path,$false,$false,$false)
        $matrixShape = $doc.InlineShapes.Item(1)
        if ($matrixShape.OLEFormat.ProgID -ne $className -or $matrixShape.Height -le 0) { throw 'Invalid matrix object.' }
        $matrixShape.OLEFormat.DoVerb(0)
        $edit = Get-TestEditor
        Assert-MatrixCopy $edit $matrixText
        [IndexSmoke]::Command($edit,32821) # Add column on the right
        [IndexSmoke]::Key($edit,9)
        [IndexSmoke]::Type($edit,'x')
        $revised = 'matrix{{frac{a}{b}}{12}{}}{{α}{34}{x}}'
        if ([IndexSmoke]::Read($edit) -cne $revised) { throw 'Cannot edit the saved matrix.' }
        [IndexSmoke]::Finish($edit,$true)
        $timer.Restart()
        while ([IndexSmoke]::IsWindowVisible($edit)) {
            if ($timer.ElapsedMilliseconds -gt 5000) { throw 'Cannot commit the new column.' }
            Start-Sleep -Milliseconds 20
        }
        $doc.Save()
        $doc.Close(0)
        $doc = $word.Documents.Open($path,$false,$false,$false)
        $doc.InlineShapes.Item(1).OLEFormat.DoVerb(0)
        $edit = Get-TestEditor
        Assert-MatrixCopy $edit $revised
        Write-Host 'PASS: matrix via Ctrl+C, Ctrl+V into index and Word, reopen DOCX, inspect formatting and add a column.'
    }
} finally {
    if ($edit -and [IndexSmoke]::IsWindowVisible($edit)) {
        if ($standalone) { Close-TestStandalone $edit }
        else { [IndexSmoke]::Finish($edit, $false) }
    }
    try {
        if ($restoreAt -and $restoreAt -eq [ClipboardCheck]::GetClipboardSequenceNumber()) {
            [Windows.Forms.Clipboard]::Clear()
        }
    } finally {
        if ($doc) { $doc.Close(0) }
        if ($owned -and !$word.Visible -and !$word.Documents.Count) { $word.Quit(0) }
    }
}
