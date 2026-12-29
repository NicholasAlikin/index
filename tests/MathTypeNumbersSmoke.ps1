param([switch]$Ribbon)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path "$PSScriptRoot\..").Path
$base = "$env:windir\assembly\GAC_MSIL"
$build = Join-Path $root 'build'
$driver = Join-Path $build 'MathTypeNumbersSmoke.dll'
$csc = "$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$options = @('/nologo','/target:library','/platform:x64','/codepage:65001','/warnaserror',
    '/reference:System.Windows.Forms.dll','/reference:System.Drawing.dll',
    "/link:$base\Office\15.0.0.0__71e9bce111e9429c\Office.dll",
    "/link:$base\Microsoft.Office.Interop.Word\15.0.0.0__71e9bce111e9429c\Microsoft.Office.Interop.Word.dll")
$src = 'Numbers.cs','Tags.cs','Dialogs.cs','MathTypeNumbers.cs' | ForEach-Object {Join-Path $root "src\word\$_"}
& $csc @options "/out:$driver" @src "$PSScriptRoot\MathTypeNumbersSmoke.cs"
if ($LASTEXITCODE) {throw 'Failed to build MathTypeNumbersSmoke.dll'}
[void][Reflection.Assembly]::LoadFrom($driver)
Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes
function Find-MathTypeControl($parent, [string[]]$names) {
    foreach ($name in $names) {
        $item = $parent.FindFirst([Windows.Automation.TreeScope]::Descendants,
            [Windows.Automation.PropertyCondition]::new([Windows.Automation.AutomationElement]::NameProperty, $name))
        if ($item -and $item.Current.ProcessId -eq $wordId) { return $item }
    }
    throw "Missing $names in test Word."
}
function Test-MathTypeInsert {
    $word.Visible = $true
    try {
        $frame = [Windows.Automation.AutomationElement]::FromHandle([IntPtr]$doc.ActiveWindow.Hwnd)
        if ($frame.Current.ProcessId -ne $wordId) { throw 'Wrong Word process.' }
        Start-Sleep -Milliseconds 600
        $pos = $doc.Paragraphs.Item(2).Range.Start
        $doc.Range($pos, $pos).Select()
        $tab = Find-MathTypeControl $frame 'MathType'
        $tab.GetCurrentPattern([Windows.Automation.SelectionItemPattern]::Pattern).Select()
        Start-Sleep -Milliseconds 400
        $group = Find-MathTypeControl $frame @('Номера формул','Номера уравнений','Equation Numbers')
        $insert = Find-MathTypeControl $group @('Вставить номер','Insert Number')
        $insert.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
        Start-Sleep -Milliseconds 500
        $insert.GetCurrentPattern([Windows.Automation.ExpandCollapsePattern]::Pattern).Expand()
        Start-Sleep -Milliseconds 400
        $update = Find-MathTypeControl $frame @('Обновить','Update')
        $update.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
        Start-Sleep -Milliseconds 500
        [IndexWord.MathTypeNumbersSmoke]::CheckResults($doc, $pattern, '312323')
    } finally { $word.Visible = $false }
}
$before = @((Get-Process WINWORD -ErrorAction SilentlyContinue).Id)
Write-Host "Existing Word instances [$before]"
$word = New-Object -ComObject Word.Application
if ($word.Visible -or $word.Documents.Count) { throw 'Expected a separate empty Word instance.' }
$doc = $null
try {
    foreach ($pattern in '({n})','[{n}]','{n}') {
        $doc = $word.Documents.Add()
        $frame = [Windows.Automation.AutomationElement]::FromHandle([IntPtr]$doc.ActiveWindow.Hwnd)
        $wordId = $frame.Current.ProcessId
        if (!$wordId -or $wordId -in $before) { throw 'Wrong Word process.' }
        Write-Host "Test Word PID $wordId"
        [IndexWord.MathTypeNumbersSmoke]::Run($doc, $pattern)
        $path = Join-Path $build "MathTypeNumbers-$([guid]::NewGuid()).docx"
        $doc.SaveAs2($path, 12, $false, '', $false)
        $doc.Close(0)
        $doc = $word.Documents.Open($path, $false, $false, $false)
        [IndexWord.MathTypeNumbersSmoke]::Verify($doc, $pattern)
        $doc.ExportAsFixedFormat([IO.Path]::ChangeExtension($path, '.pdf'), 17)
        if ($Ribbon) { Test-MathTypeInsert }
        [IndexWord.MathTypeNumbersSmoke]::Import($doc, $pattern, [bool]$Ribbon)
        $doc.Close(0)
        $doc = $null
    }
} finally {
    if (!$word.Visible -and $doc -and $word.Documents.Count -eq 1) { $doc.Close(0) }
    if (!$word.Visible -and !$word.Documents.Count) { $word.Quit(0) }
}
