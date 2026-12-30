# Run in a fresh pwsh after connecting the Release add-in.
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\EditorDriver.ps1"
Assert-IndexRegistration
if ((Get-TestEditor) -ne [IntPtr]::Zero) { throw 'Close index windows before this test.' }
$path = Join-Path $PSScriptRoot "..\build\WordSize-$(New-Guid).docx"
$before = @((Get-Process WINWORD -ErrorAction SilentlyContinue).Id)
Write-Host "Existing WINWORD processes: $before"
$word = New-Object -ComObject Word.Application
if ($word.Visible -or $word.Documents.Count) { throw 'Expected an empty, hidden instance.' }
$doc = $null
function Open-TestEquation($shape) {
    if ((Get-TestEditor) -eq [IntPtr]::Zero) { $shape.OLEFormat.DoVerb(0) }
    for ($i = 0; $i -lt 100; ++$i) {
        if (($edit = Get-TestEditor) -ne [IntPtr]::Zero) { return $edit }
        Start-Sleep -Milliseconds 50
    }
    throw 'No editor window.'
}
function Set-WordPoints($points) {
    $old = $doc.InlineShapes.Item(1).Width
    $word.Selection.Font.Size = [single]$points
    for ($i = 0; $i -lt 100; ++$i) {
        Start-Sleep -Milliseconds 50
        if ($doc.InlineShapes.Item(1).Width -ne $old) { return }
    }
    throw "No replacement at $points pt."
}
try {
    if (!$word.COMAddIns.Item('Index.WordAddin').Connect) { throw 'Connect the add-in first.' }
    $doc = $word.Documents.Add()
    $shape = $doc.InlineShapes.AddOLEObject($className)
    $edit = Open-TestEquation $shape
    try {
        [IndexSmoke]::Replace($edit,'abc')
        Set-TestSize $edit '12'
    } finally { [IndexSmoke]::Finish($edit,$true) }
    Start-Sleep -Milliseconds 500
    $doc.Range(0,0).InsertBefore('text ')
    $shape.Select()
    Set-WordPoints 24
    Set-WordPoints 17
    $end = $doc.Content.End - 1
    $doc.Range($end,$end).FormattedText = $doc.InlineShapes.Item(1).Range.FormattedText
    $doc.Content.Select()
    Set-WordPoints 15.5
    $doc.SaveAs2($path,16,$false,'',$false)
    $doc.Close(0)
    $doc = $null
    $doc = $word.Documents.Open($path,$false,$true,$false)
    if ($doc.InlineShapes.Count -ne 2 -or $doc.Range(0,5).Text -cne 'text ') { throw 'Changed surrounding content.' }
    foreach ($number in 1,2) {
        $edit = Open-TestEquation $doc.InlineShapes.Item($number)
        try {
            $label = [IndexSmoke]::Read([IndexSmoke]::Pane($edit,1005))
            if ([IndexSmoke]::Read($edit) -cne 'abc' -or $label -notmatch '15[.,]5 пт') { throw "Unexpected formula or size $label" }
        } finally { [IndexSmoke]::Finish($edit,$false) }
        Start-Sleep -Milliseconds 400
    }
    Write-Host "PASS Word font size, repeated change, two formulas, mixed selection and DOCX reopen. $label"
} finally {
    if ($doc -and !$word.Visible) { $doc.Close(0) }
    if (!$word.Visible -and !$word.Documents.Count) { $word.Quit(0) }
}
