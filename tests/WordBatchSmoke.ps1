# Run in a fresh pwsh -STA with a MathType DOCX and a known-good index copy.
param([Parameter(Mandatory)][string]$Source, [Parameter(Mandatory)][string]$Reference)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path "$PSScriptRoot\..").Path
$dir = (New-Item -ItemType Directory "$root\build\Batch-$(New-Guid)").FullName
Copy-Item -LiteralPath $Source -Destination "$dir\source.docx"
Copy-Item -LiteralPath $Reference -Destination "$dir\reference.docx"
$hash = (Get-FileHash "$dir\source.docx").Hash
$assembly = [Reflection.Assembly]::LoadFrom("$root\bin\Index.Word.dll")
$static = [Reflection.BindingFlags]'Static,NonPublic'
$instance = [Reflection.BindingFlags]'Instance,NonPublic'
$exchange = $assembly.GetType('IndexWord.MathTypeExchange')
$numbers = $assembly.GetType('IndexWord.Numbers')
$map = $assembly.GetType('IndexWord.ReferencePicker+PageMap')

function Test-PageList($doc) {
    $saved = $doc.Saved
    $fields = $numbers.GetMethod('List',$static).Invoke($null,@($doc))
    if (!$fields.Count) { throw 'Expected numbered equations.' }
    $ranges = @(foreach ($f in $fields) { $f.Result })
    $timer = [Diagnostics.Stopwatch]::StartNew()
    $pages = $map.GetConstructors($instance)[0].Invoke(@($doc.ActiveWindow,$doc,$fields.Count))
    $read = $map.GetMethod('Read',$instance)
    $actual = @(foreach ($range in $ranges) { $read.Invoke($pages,@($range)) })
    Write-Host "Page list for $($fields.Count) fields in $($timer.ElapsedMilliseconds) ms"
    if ($doc.Saved -ne $saved) { throw 'Page lookup modified the document.' }
    foreach ($i in 0..($ranges.Count - 1)) {
        $expected = $ranges[$i].Information(1) # wdActiveEndAdjustedPageNumber
        if ($actual[$i] -ne "$expected") { throw "Row $i shows $($actual[$i]), expected $expected" }
    }
}

function Get-VisibleText($doc) {
    $range = $doc.Content
    $range.TextRetrievalMode.IncludeFieldCodes = $false
    $range.TextRetrievalMode.IncludeHiddenText = $false
    return $range.Text
}

$before = @((Get-Process WINWORD -ErrorAction SilentlyContinue).Id)
Write-Host "Existing WINWORD processes: $before"
$word = New-Object -ComObject Word.Application
if ($word.Visible -or $word.Documents.Count) { throw 'Expected a separate empty Word instance.' }
$doc = $null
try {
    $new = @(Get-Process WINWORD | Where-Object Id -NotIn $before)
    if ($new.Count -ne 1) { throw 'Could not identify test Word.' }
    Write-Host "Test PID $($new[0].Id)"
    $doc = $word.Documents.Open("$dir\reference.docx",$false,$false,$false)
    Test-PageList $doc
    $text = Get-VisibleText $doc
    $shapes = $doc.InlineShapes.Count
    $math = $doc.OMaths.Count
    $doc.Close(0)
    $doc = $word.Documents.Open("$dir\source.docx",$false,$false,$false)
    $timer = [Diagnostics.Stopwatch]::StartNew()
    $count = $exchange.GetMethod('ExportCopy',$static).Invoke($null,@($doc,"$dir\out.docx",$true))
    Write-Host "Exported $count equations in $($timer.ElapsedMilliseconds) ms"
    if (!$count -or !$doc.Saved) { throw 'Export failed or source modified.' }
    $doc.Close(0)
    $doc = $null
    if ($hash -ne (Get-FileHash "$dir\source.docx").Hash) { throw 'Source file changed.' }
    $doc = $word.Documents.Open("$dir\out.docx",$false,$false,$false)
    if ($doc.InlineShapes.Count -ne $shapes -or $doc.OMaths.Count -ne $math) { throw 'Object count changed.' }
    if ((Get-VisibleText $doc) -cne $text) { throw 'Visible results differ before update.' }
    $numbers.GetMethod('Update',$static).Invoke($null,@($doc))
    if ((Get-VisibleText $doc) -cne $text) { throw 'Visible results differ after update.' }
    Write-Host "PASS Word batch copy and page numbers. $dir"
} finally {
    if ($doc -and !$word.Visible -and $word.Documents.Count -eq 1) { $doc.Close(0) }
    if (!$word.Visible -and !$word.Documents.Count) { $word.Quit(0) }
}
