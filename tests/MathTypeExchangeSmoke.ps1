# Fresh pwsh -STA. Requires a registered editor and MathType 7 desktop.
param([string]$Bin = "$PSScriptRoot\..\bin")
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\EditorDriver.ps1"
Assert-IndexRegistration
if ((Get-TestEditor) -ne [IntPtr]::Zero) { throw 'Close index windows before this test.' }
$assembly = [Reflection.Assembly]::LoadFrom((Resolve-Path "$Bin\Index.Word.dll").Path)
$flags = [Reflection.BindingFlags]'Static,NonPublic'
$exchange = $assembly.GetType('IndexWord.MathTypeExchange')
$numbers = $assembly.GetType('IndexWord.Numbers')
$dir = (New-Item -ItemType Directory -Path "$PSScriptRoot\..\build\MTWord-$(New-Guid)").FullName
# Use a private copy of the repository fixture to seed an empty test document.
Copy-Item -LiteralPath "$PSScriptRoot\..\documentation\gui-reference\word-numbering.docx" -Destination "$dir\seed.docx"
$before = @((Get-Process WINWORD -ErrorAction SilentlyContinue).Id)
Write-Host "Existing WINWORD processes: $before"
$word = New-Object -ComObject Word.Application
if ($word.Visible -or $word.Documents.Count) { throw 'Expected an empty, hidden instance.' }
$doc = $seed = $edit = $null
Add-Type @'
using System.Runtime.InteropServices;
public static class WordObjectClipboard {
    [DllImport("user32")] public static extern bool IsClipboardFormatAvailable(uint format);
    [DllImport("user32", CharSet=CharSet.Unicode)] public static extern uint RegisterClipboardFormat(string name);
}
'@
function Test-ObjectPaste($shape) {
    $shape.Select()
    $word.Selection.Copy()
    if ($shape.OLEFormat.ProgID -eq 'Equation.index.1') {
        $ef = [WordObjectClipboard]::RegisterClipboardFormat('MathType EF')
        $wait = [Diagnostics.Stopwatch]::StartNew()
        while (![WordObjectClipboard]::IsClipboardFormatAvailable($ef)) {
            if ($wait.ElapsedMilliseconds -gt 2000) { throw 'Missing MathType EF for index object.' }
            Start-Sleep -Milliseconds 25
        }
    }
    [IndexSmoke]::Replace($edit,'')
    [IndexSmoke]::Ctrl($edit,'V')
    Start-Sleep -Milliseconds 150
    $value = [IndexSmoke]::Read($edit)
    Write-Host "$($shape.OLEFormat.ProgID) → index: $value"
    if ($value -cne 'S=a^{2}') { throw 'Word object paste failed.' }
}
try {
    $new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before })
    if ($new.Count -ne 1) { throw 'Could not identify test Word.' }
    Write-Host "Test PID $($new[0].Id)"
    $seed = $word.Documents.Open("$dir\seed.docx",$false,$false,$false)
    $doc = $word.Documents.Add()
    $doc.Range(0,0).FormattedText = $seed.InlineShapes.Item(4).Range.FormattedText
    $seed.Close(0)
    $seed = $null
    if ($doc.InlineShapes.Count -ne 1) { throw 'Missing seed equation.' }
    $pos = $doc.Content.End - 1
    $field = $numbers.GetMethod('Insert',$flags).Invoke($null,@($doc.Range($pos,$pos)))
    $doc.Content.InsertParagraphAfter()
    $pos = $doc.Content.End - 1
    $numbers.GetMethod('Reference',$flags).Invoke($null,@($doc.Range($pos,$pos),$field))
    $doc.SaveAs2("$dir\source.docx",16,$false,'',$false)
    $doc.Close(0)
    $hash = (Get-FileHash "$dir\source.docx").Hash
    $doc = $word.Documents.Open("$dir\source.docx",$false,$false,$false)
    $count = $exchange.GetMethod('ExportCopy',$flags).Invoke($null,@($doc,"$dir\journal.docx",$false))
    if ($count -ne 1 -or $doc.InlineShapes.Item(1).OLEFormat.ProgID -ne 'Equation.index.1') { throw 'Source changed.' }
    $doc.Close(0)
    $doc = $null
    if ($hash -ne (Get-FileHash "$dir\source.docx").Hash) { throw 'Source file changed.' }
    Copy-Item "$dir\journal.docx" "$dir\sample.docx"
    $doc = $word.Documents.Open("$dir\journal.docx",$false,$false,$false)
    $count = $exchange.GetMethod('ExportCopy',$flags).Invoke($null,@($doc,"$dir\index.docx",$true))
    $copy = $word.Documents.Open("$dir\index.docx",$false,$false,$false)
    try {
        $links = @($copy.Fields | Where-Object Type -eq 3)
        if ($count -ne 1 -or $copy.InlineShapes.Item(1).OLEFormat.ProgID -ne 'Equation.index.1' -or
            $copy.Fields.Update() -or $links.Count -ne 1 -or $links[0].Result.Text -ne '(1)' -or
            $links[0].Code.Text -notmatch 'IndexEq') { throw 'Broken index copy.' }
    } finally { $copy.Close(0) }
    if ($doc.InlineShapes.Item(1).OLEFormat.ProgID -ne 'Equation.DSMT4' -or $doc.Fields.Update()) {
        throw 'Missing MathType equation or broken fields.'
    }
    $refs = @($doc.Fields | Where-Object Type -eq 3)
    if ($refs.Count -ne 1 -or $refs[0].Result.Text -ne '(1)' -or $refs[0].Code.Text -notmatch 'ZEqnNum') {
        throw 'Broken journal reference.'
    }
    $doc.ExportAsFixedFormat("$dir\journal.pdf",17)
    if ((Get-TestEditor) -ne [IntPtr]::Zero) { throw 'Unexpected editor.' }
    $exchange.GetMethod('Open',$flags).Invoke($null,@($doc.InlineShapes.Item(1).Range,$true))
    $edit = Get-TestEditor
    if (!$edit -or [IndexSmoke]::Read($edit) -cne 'S=a^{2}') { throw 'Index failed to open the imported power.' }
    $frame = [IndexSmoke]::Root($edit)
    foreach ($file in 'source','sample') {
        $sample = $word.Documents.Open("$dir\$file.docx",$false,$true,$false)
        try { Test-ObjectPaste $sample.InlineShapes.Item(1) }
        finally { $sample.Close(0) }
    }
    [IndexSmoke]::Replace($edit,'a=b')
    [IndexSmoke]::Finish($edit,$true)
    $timer = [Diagnostics.Stopwatch]::StartNew()
    while ([IndexSmoke]::IsWindow($frame)) {
        if ($timer.ElapsedMilliseconds -gt 10000) { throw 'Editor did not close.' }
        Start-Sleep -Milliseconds 20
    }
    $edit = $null
    $doc.SaveAs2("$dir\edited.docx",16,$false,'',$false)
    $doc.Close(0)
    $doc = $word.Documents.Open("$dir\edited.docx",$false,$false,$false)
    if ((Get-TestEditor) -ne [IntPtr]::Zero) { throw 'Unexpected editor.' }
    $exchange.GetMethod('Open',$flags).Invoke($null,@($doc.InlineShapes.Item(1).Range,$true))
    $edit = Get-TestEditor
    if (!$edit -or [IndexSmoke]::Read($edit) -cne 'a=b') { throw 'Edited data did not persist.' }
    Write-Host "PASS Word → MathType, REF, PDF, index edit and reopen. $dir"
} finally {
    if ($edit -and [IndexSmoke]::IsWindowVisible($edit)) { [IndexSmoke]::Finish($edit,$false) }
    if ($seed) { $seed.Close(0) }
    if ($doc) { $doc.Close(0) }
    if (!$word.Visible -and !$word.Documents.Count) { $word.Quit(0) }
}
