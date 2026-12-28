# Run in a fresh pwsh -STA after build.ps1 and registration of the Release editor.
param([switch]$ReplaceClipboard, [switch]$Ribbon)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'EditorDriver.ps1')
Assert-IndexRegistration
if ((Get-TestEditor) -ne [IntPtr]::Zero) { throw 'Close index windows before this test.' }
$build = (Resolve-Path "$PSScriptRoot\..\build").Path
$path = Join-Path $build "WordAddinSmoke-$([guid]::NewGuid()).docx"
$complex = Join-Path $build "WordHeadings-$([guid]::NewGuid()).docx"
[void][Reflection.Assembly]::LoadFrom((Join-Path $build 'WordSmoke.dll'))

Add-Type -AssemblyName System.Windows.Forms
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class WordTestClipboard {
    [DllImport("user32", SetLastError=true)] public static extern int CountClipboardFormats();
    [DllImport("user32")] public static extern uint GetClipboardSequenceNumber();
    [DllImport("user32")] static extern IntPtr GetClipboardOwner();
    [DllImport("user32")] static extern uint GetWindowThreadProcessId(IntPtr hwnd, out int pid);
    public static int Owner() {
        int pid;
        GetWindowThreadProcessId(GetClipboardOwner(), out pid);
        return pid;
    }
}
'@

function Copy-FirstParagraph {
    $source = $doc.Paragraphs.First.Range
    $target = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
    # Never fetch clipboard data to decide whether to run Copy/Paste.
    $before = [WordTestClipboard]::GetClipboardSequenceNumber()
    $empty = [WordTestClipboard]::CountClipboardFormats() -eq 0 -and
             [Runtime.InteropServices.Marshal]::GetLastWin32Error() -eq 0
    if (!$wordId -or !$before -or (!$empty -and !$ReplaceClipboard) -or
        $before -ne [WordTestClipboard]::GetClipboardSequenceNumber()) {
        Write-Host 'Using Range.FormattedText without touching the clipboard.'
        $target.FormattedText = $source.FormattedText
        return
    }

    $source.Copy()
    $sequence = [WordTestClipboard]::GetClipboardSequenceNumber()
    try {
        if ($sequence -eq $before -or [WordTestClipboard]::Owner() -ne $wordId) {
            throw 'Test Word does not own the clipboard.'
        }
        $target.Paste()
        $sequence = [WordTestClipboard]::GetClipboardSequenceNumber()
        Write-Host 'Copied and pasted the entire first paragraph via Word.'
    } finally {
        if ([WordTestClipboard]::Owner() -eq $wordId -and
            [WordTestClipboard]::GetClipboardSequenceNumber() -eq $sequence) {
            [Windows.Forms.Clipboard]::Clear()
        }
    }
}

function Find-RibbonItem($parent, [string]$name) {
    $item = $parent.FindFirst([Windows.Automation.TreeScope]::Descendants,
        [Windows.Automation.PropertyCondition]::new([Windows.Automation.AutomationElement]::NameProperty, $name))
    if (!$item -or $item.Current.ProcessId -ne $wordId) { throw "Missing $name in test Word." }
    return $item
}

function Open-IndexTab {
    $frame = [Windows.Automation.AutomationElement]::FromHandle([IntPtr]$doc.ActiveWindow.Hwnd)
    if ($frame.Current.ProcessId -ne $wordId) { throw 'Wrong Word window.' }
    $tab = Find-RibbonItem $frame 'index'
    $tab.GetCurrentPattern([Windows.Automation.SelectionItemPattern]::Pattern).Select()
    Start-Sleep -Milliseconds 250
    return $frame
}

function Test-ShortcutSwitch {
    $frame = Open-IndexTab
    $group = Find-RibbonItem $frame 'Сочетания клавиш'
    $left = Find-RibbonItem $group 'index'
    $right = Find-RibbonItem $group 'MathType'
    $mathType = @($word.AddIns | Where-Object { $_.Installed -and $_.Name -like 'MathType Commands*' })
    if (!$mathType.Count) {
        $switch = Find-RibbonItem $group 'Сочетания клавиш — index'
        if ($left.Current.IsEnabled -or $right.Current.IsEnabled -or $switch.Current.IsEnabled) { throw 'Expected index only.' }
        Write-Host 'PASS: Q shortcuts belong to index without the MathType template.'
        return
    }
    $switch = Find-RibbonItem $group 'Сочетания клавиш — MathType'
    if (!$switch.Current.IsEnabled -or $left.Current.BoundingRectangle.Right -gt $switch.Current.BoundingRectangle.Left -or
        $switch.Current.BoundingRectangle.Right -gt $right.Current.BoundingRectangle.Left) { throw 'Unexpected switch layout.' }
    $keys = 1617,1105,1361 # Ctrl+Alt+Q, Alt+Q, Alt+Shift+Q
    $before = foreach ($key in $keys) { $word.FindKey($key).Command }
    foreach ($action in 'index','index','MathType','switch','switch') {
        $button = if ($action -eq 'switch') { $switch } else { Find-RibbonItem $group $action }
        $state = if ($action -ne 'switch') { $action } elseif ($state -eq 'index') { 'MathType' } else { 'index' }
        $button.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
        Start-Sleep -Milliseconds 350
        $switch = Find-RibbonItem $group "Сочетания клавиш — $state"
        $saved = @($doc.Variables | Where-Object { $_.Name -eq 'IndexEquationShortcuts' -and $_.Value -eq 'index' })
        if ([bool]$saved.Count -ne ($state -eq 'index')) {
            throw "Wrong shortcut preference after switching to $state."
        }
        if ($action -eq 'switch') { Save-WindowCapture ([IntPtr]$doc.ActiveWindow.Hwnd) "word-switch-$state.png" }
        $after = foreach ($key in $keys) { $word.FindKey($key).Command }
        if (($before -join '|') -ne ($after -join '|')) { throw 'Template bindings changed.' }
    }
    Write-Host 'PASS: document shortcut preference, switching back and unchanged Word bindings.'
}

function Invoke-RibbonEquation([string]$mode) {
    $names = @{right='Номер справа'; left='Номер слева'; inline='В строку'; display='Отдельной строкой'}
    $frame = Open-IndexTab
    $group = Find-RibbonItem $frame 'Вставка формул'
    $button = Find-RibbonItem $group $names[$mode]
    $button.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
}

function Invoke-Equation([string]$mode, [string]$text, $existing = $null) {
    $current = Get-TestEditor
    Write-Host "Testing $mode '$text', PID $wordId, Ribbon=$Ribbon"
    if (($word.Visible -and !$Ribbon) -or $word.Documents.Count -ne 1 -or $current -ne [IntPtr]::Zero) {
        throw "Unexpected state. Visible=$($word.Visible), documents=$($word.Documents.Count), editor=$current."
    }
    if ($existing) { $existing.OLEFormat.DoVerb(0) }
    elseif ($Ribbon) { Invoke-RibbonEquation $mode }
    else { [IndexWord.Smoke]::Run($word, $mode) }
    $timer = [Diagnostics.Stopwatch]::StartNew()
    while (($edit = Get-TestEditor) -eq [IntPtr]::Zero) {
        if ($timer.ElapsedMilliseconds -gt 10000) { throw "Editor did not open for $mode." }
        Start-Sleep -Milliseconds 20
    }
    $commit = $false
    $frame = [IndexSmoke]::Root($edit)
    if ($Ribbon) {
        while ($word.UndoRecord.IsRecordingCustomRecord) {
            if ($timer.ElapsedMilliseconds -gt 10000) { throw 'Ribbon command did not finish.' }
            Start-Sleep -Milliseconds 25
        }
    }
    try {
        if (!$existing) {
            if ([IndexSmoke]::Read($edit) -cne '') { throw 'Expected a new blank formula.' }
            [IndexSmoke]::Type($edit, $text)
        }
        if ([IndexSmoke]::Read($edit) -cne $text) { throw "Expected '$text' in $mode." }
        $commit = !$existing
    } finally {
        [IndexSmoke]::Finish($edit, $commit)
        $timer.Restart()
        while ([IndexSmoke]::IsWindow($frame)) {
            if ($timer.ElapsedMilliseconds -gt 10000) { throw 'Editor did not close.' }
            Start-Sleep -Milliseconds 20
        }
    }
}

function Assert-Objects([int]$count) {
    if ($doc.InlineShapes.Count -ne $count) { throw "Expected $count objects." }
    for ($i = 1; $i -le $count; ++$i) {
        $shape = $doc.InlineShapes.Item($i)
        if ($shape.Type -ne 1 -or $shape.OLEFormat.ProgID -ne $className -or
            $shape.Width -le 0 -or $shape.Height -le 0) { throw "Invalid embedded formula $i." }
    }
}

function Assert-Text($range, [string]$expected) {
    $range.TextRetrievalMode.IncludeFieldCodes = $false
    $range.TextRetrievalMode.IncludeHiddenText = $false
    if ($range.Text -cne $expected) { throw "Expected '$expected', got '$($range.Text)'." }
}

function Assert-Numbers([int]$count) {
    Assert-Objects $count
    Assert-Text $doc.Paragraphs.Item(2).Range "Текст между формулами.`r"
    for ($i = 1; $i -le $count; ++$i) {
        $line = $doc.InlineShapes.Item($i).Range.Paragraphs.First.Range
        Assert-Text $line "`t$ole`t($i)`r"
        $line.TextRetrievalMode.IncludeFieldCodes = $true
        if ($line.Text -notmatch '\bSEQ\s+"?IndexEquation\b') { throw "Missing SEQ in formula $i." }
    }
    Write-Host "Verified $count editable equations numbered 1 through $count."
}

function Update-Document {
    # Word's Ctrl+A, F9 in the main story. Deliberately skip the add-in's refresh command.
    $word.Selection.WholeStory()
    $result = $word.Selection.Fields.Update()
    if ($result) { throw "Word failed to update field $result." }
}

$ole = [char]1
$previous = @((Get-Process WINWORD -ErrorAction SilentlyContinue).Id)
Write-Host "Existing WINWORD processes: $previous"
$word = $doc = $null
$owned = $false
try {
    $word = New-Object -ComObject Word.Application
    if ($word.Visible -or $word.Documents.Count) { throw 'Expected a separate hidden Word instance.' }
    $owned = $true
    $new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $previous })
    $wordId = if ($new.Count -eq 1) { $new[0].Id }
    if (!$wordId) { throw 'Could not identify the new Word process.' }
    $doc = $word.Documents.Add()
    if ($Ribbon) {
        Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes
        if (!$word.COMAddIns.Item('Index.WordAddin').Connect) { throw 'Index.WordAddin not connected.' }
        $word.Visible = $true
        Start-Sleep -Milliseconds 800
        Test-ShortcutSwitch
    }
    Invoke-Equation right 'a=b'
    $word.Selection.TypeParagraph()
    if ($word.Selection.Style.NameLocal -ne $doc.Styles.Item(-1).NameLocal) {
        throw 'Enter after the display did not restore the Normal style.'
    }
    $word.Selection.TypeText('Текст между формулами.')
    $word.Selection.TypeParagraph()
    Invoke-Equation right 'c=d'
    $word.Selection.TypeParagraph()
    Assert-Numbers 2
    Copy-FirstParagraph
    Update-Document
    Assert-Numbers 3
    if ($Ribbon) {
        $word.Selection.Collapse(0)
        Start-Sleep -Milliseconds 600
        Save-WindowCapture ([IntPtr]$doc.ActiveWindow.Hwnd) 'word-addin.png'
    }
    $second = $doc.InlineShapes.Item(2).Range.Paragraphs.First.Range
    [void]$second.Delete()
    Update-Document
    Assert-Numbers 2
    if ($Ribbon) { $word.Visible = $false }
    $doc.SaveAs2($path, 16, $false, '', $false)
    $doc.Close(0)
    $doc = $null
    $doc = $word.Documents.Open($path, $false, $false, $false)
    Assert-Numbers 2
    foreach ($i in 1, 2) { Invoke-Equation reopen 'a=b' $doc.InlineShapes.Item($i) }
    $doc.Close(0)
    $doc = $null
    Write-Host "PASS numbered paragraph copy, delete, field updates and reopen. $path"

    $doc = $word.Documents.Add()
    if ($Ribbon) { $word.Visible = $true; Start-Sleep -Milliseconds 800 }
    Invoke-Equation left 'x=1'
    $word.Selection.TypeParagraph()
    $word.Selection.TypeText('aabb')
    [void]$word.Selection.MoveLeft(1, 2)
    Invoke-Equation display 'x=2'
    $word.Selection.TypeParagraph()
    $word.Selection.TypeText('до')
    Invoke-Equation inline 'x=3'
    $word.Selection.TypeText('после')
    Assert-Text $doc.Paragraphs.Item(1).Range "(1)`t$ole`r"
    Assert-Text $doc.Paragraphs.Item(2).Range "aa`r"
    Assert-Text $doc.Paragraphs.Item(3).Range "`t$ole`r"
    Assert-Text $doc.Paragraphs.Item(4).Range "до${ole}после`r"
    Assert-Text $doc.Paragraphs.Item(5).Range "bb`r"
    $word.Selection.TypeParagraph()
    $table = $doc.Tables.Add($word.Selection.Range, 1, 1)
    $doc.Range($table.Range.Start, $table.Range.Start).Select()
    Invoke-Equation right 'x=4'
    $word.Selection.TypeText('!')
    Assert-Objects 4
    Assert-Text $table.Cell(1, 1).Range "`t$ole`t(2)!`r`a"
    if ($Ribbon) { $word.Visible = $false }
    $doc.Close(0)
    $doc = $null
    Write-Host 'PASS left, display, inline, paragraph split and cell.'

    $doc = $word.Documents.Add()
    [IndexWord.Smoke]::Numbers($word)
    $doc.SaveAs2($complex, 16, $false, '', $false)
    $doc.Close(0)
    $doc = $null
    $doc = $word.Documents.Open($complex, $false, $false, $false)
    [IndexWord.Smoke]::Reopen($word)
    Write-Host 'PASS number formats and counters.'
} finally {
    try {
        if ($Ribbon -and $owned -and $doc -and $word.Documents.Count -eq 1) { $word.Visible = $false }
        if ($doc) { $doc.Close(0) }
    }
    finally {
        if ($owned -and !$word.Visible -and !$word.Documents.Count) { $word.Quit(0) }
    }
}

