# Run in a fresh pwsh -STA after a Release build. Leave the test windows in front.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class NumberFocus {
    [DllImport("user32")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32")] public static extern bool SetForegroundWindow(IntPtr hwnd);
}
'@
[Windows.Forms.Application]::EnableVisualStyles()
[void][Reflection.Assembly]::LoadFrom((Resolve-Path "$PSScriptRoot\..\build\WordSmoke.dll"))

function Assert-ForegroundWindow([IntPtr]$expected, $step) {
    [Windows.Forms.Application]::DoEvents()
    Start-Sleep -Milliseconds 150
    $actual = [NumberFocus]::GetForegroundWindow()
    if ($actual -ne $expected) { throw "$step expected $expected, got $actual" }
}

$previous = @((Get-Process WINWORD -ErrorAction SilentlyContinue).Id)
$owned = $false
$doc = $other = $form = $null
try {
    $word = New-Object -ComObject Word.Application
    if ($word.Visible -or $word.Documents.Count) { throw 'Expected separate hidden Word.' }
    $new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $previous })
    if ($new.Count -ne 1) { throw 'Cannot identify test Word.' }
    $owned = $true
    Write-Host "Test Word PID $($new[0].Id)"
    $doc = $word.Documents.Add()
    $word.Visible = $true
    $frame = [IntPtr]$doc.ActiveWindow.Hwnd
    # Put an unrelated window directly behind each dialog before closing it.
    $other = [Windows.Forms.Form]::new()
    $other.Text = 'index focus test'
    $other.Show()
    foreach ($action in 'background','close','apply','cancel') {
        [IndexWord.Smoke]::Run($word, 'format')
        $form = [Windows.Forms.Application]::OpenForms | Where-Object Text -like 'Формат номеров формул*'
        ($form.Controls | Where-Object Text -eq 'Разделы нумерации документа').PerformClick()
        $table = $form.OwnedForms[0]
        if (![NumberFocus]::SetForegroundWindow($other.Handle)) {
            throw 'Windows did not grant foreground activation to the test window.'
        }
        $other.Activate()
        $table.Activate()
        Assert-ForegroundWindow $table.Handle 'Before table close'
        if ($action -eq 'cancel') { $table.CancelButton.PerformClick() } else { $table.Close() }
        Assert-ForegroundWindow $form.Handle 'Table to format'
        $other.Activate()
        $form.Activate()
        Assert-ForegroundWindow $form.Handle 'Before format close'
        switch ($action) {
            'cancel' { $form.CancelButton.PerformClick() }
            'close' { $form.Close() }
            'apply' { $form.AcceptButton.PerformClick() }
            'background' {
                $other.Activate()
                Assert-ForegroundWindow $other.Handle 'Before background close'
                $form.Close()
            }
        }
        if ($action -eq 'background') { Assert-ForegroundWindow $other.Handle 'Background unchanged' }
        else { Assert-ForegroundWindow $frame "$action to Word" }
        Write-Host "PASS $action"
    }
} finally {
    if ($form -and !$form.IsDisposed) { $form.Close() }
    if ($other) { $other.Close() }
    if ($owned -and $doc -and $word.Documents.Count -eq 1) { $word.Visible = $false }
    if ($doc) { $doc.Close(0) }
    if ($owned -and !$word.Visible -and !$word.Documents.Count) { $word.Quit(0) }
}
