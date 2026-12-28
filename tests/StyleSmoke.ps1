# Test the status controls and dialogs in a new editor. Leave user preferences alone.
param([switch] $Capture)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'EditorDriver.ps1')
if ((Get-TestEditor) -ne [IntPtr]::Zero) { throw 'Close index windows before this test.' }

function Assert-Pane([int]$id, $expected) {
    $value = [IndexSmoke]::Read([IndexSmoke]::Pane($edit,$id))
    if (!$value.Contains($expected)) { throw "Expected $expected in '$value'." }
}

$start = [Diagnostics.ProcessStartInfo]::new($editorExe)
$start.UseShellExecute = $false
$start.WindowStyle = 'Hidden'
$launch = [Diagnostics.Process]::Start($start)
if ($script:server -and !$launch.WaitForExit(3000)) { throw 'Second launch did not exit.' }
$timer = [Diagnostics.Stopwatch]::StartNew()
while (($edit = Get-TestEditor) -eq [IntPtr]::Zero) {
    if ($timer.ElapsedMilliseconds -gt 5000) { throw 'No standalone window.' }
    Start-Sleep -Milliseconds 20
}
$modal = $null
try {
    Assert-Pane 1004 'Математика'
    Assert-Pane 1005 'Обычный'
    foreach ($style in 'Математика', 'Текст') {
        if ($style -eq 'Текст') { [IndexSmoke]::Shortcut($edit, 'E', 13) }
        foreach ($move in 'immediate', 'click', 'arrow') {
            [IndexSmoke]::Ctrl($edit, 'G')
            Assert-Pane 1004 'Греческий'
            [IndexSmoke]::Type($edit, 'l')
            Assert-Pane 1004 $style
            if ($move -eq 'click') {
                $at = [IndexSmoke]::Caret($edit)
                [IndexSmoke]::Click($edit, $at[0], ($at[1]+$at[3])/2)
            }
            if ($move -eq 'arrow') {
                [IndexSmoke]::Key($edit,0x25)
                [IndexSmoke]::Key($edit,0x27)
            }
            Assert-Pane 1004 $style
            [IndexSmoke]::Key($edit,8)
            Assert-Pane 1004 $style
            [IndexSmoke]::Type($edit, "a`rb")
            Assert-Pane 1004 $style
            if ([IndexSmoke]::Read($edit) -cne "a`nb") { throw "Greek mode stuck after Backspace ($move)." }
            [IndexSmoke]::Replace($edit, '')
        }
    }
    [IndexSmoke]::Ctrl($edit,[char]0xbb)
    [IndexSmoke]::Shortcut($edit, 'B', 13)
    Assert-Pane 1004 'Вектор'
    [IndexSmoke]::Type($edit, 'A')
    [IndexSmoke]::Shortcut($edit,[char]0xbb,13)
    Assert-Pane 1007 '250'
    Assert-Pane 1004 'Вектор'
    [IndexSmoke]::Shortcut($edit,[char]0xbd,13)
    Assert-Pane 1007 '200'
    [IndexSmoke]::Ctrl($edit,[char]0xbb)
    [IndexSmoke]::Type($edit, ' = sin(α) + ')
    [IndexSmoke]::Ctrl($edit, 'U')
    [IndexSmoke]::Type($edit, 'V')
    Assert-Pane 1004 'Математика'
    [IndexSmoke]::Shortcut($edit, 'G', 13)
    [IndexSmoke]::Type($edit, 'bD')
    [IndexSmoke]::Ctrl($edit,[char]0x6b)
    if ([IndexSmoke]::Read($edit) -cne 'A = sin(α) + VβΔ') { throw 'Greek input failed' }
    [IndexSmoke]::Type($edit, ' ≤ 42')
    if ($Capture) { Save-EditorCapture $edit 'styled.png' }
    [IndexSmoke]::Ctrl($edit, 'A')
    Assert-Pane 1004 'Смешанный'
    [IndexSmoke]::Shortcut($edit, 'U', 29)
    Assert-Pane 1004 'Пользователя 2'
    [IndexSmoke]::Ctrl($edit, 'Z')
    Assert-Pane 1004 'Смешанный'
    $modal = Open-Definition $edit 1004 'Определение стилей'
    if ($Capture) { Save-EditorCapture $modal 'styles.png' }
    [IndexSmoke]::Button($modal, 2000)
    if ($Capture) { Start-Sleep -Milliseconds 300; Save-EditorCapture $modal 'styles-simple.png' }
    [IndexSmoke]::Button($modal, 2001)
    [IndexSmoke]::Button($modal, 2002)
    if ([IndexSmoke]::Read([IndexSmoke]::GetDlgItem($modal,2210)) -ne 'Symbol') { throw 'Wrong factory User2' }
    [IndexSmoke]::Check($modal, 2004, $false)
    [IndexSmoke]::Button($modal, 2302)
    [IndexSmoke]::Button($modal, 2003)
    [IndexSmoke]::Button($modal, 2)
    Assert-Pane 1004 'Смешанный'
    $modal = Open-Definition $edit 1005 'Настройка размеров'
    [IndexSmoke]::Button($modal, 2002)
    if ($Capture) { Save-EditorCapture $modal 'sizes.png' }
    [IndexSmoke]::Check($modal, 2004, $false)
    $full = [IndexSmoke]::GetDlgItem($modal,2500)
    [IndexSmoke]::SetText($full,'18')
    if ([IndexSmoke]::Read($full) -cne '18') { throw 'Cannot set Full' }
    [IndexSmoke]::Button($modal, 1)
    Assert-Pane 1005 '18 пт'
    Assert-Pane 1004 'Смешанный'
    [IndexSmoke]::Ctrl($edit, 'Z')
    [IndexSmoke]::Command($edit, 32804)
    Assert-Pane 1005 'Символ'
    [IndexSmoke]::Ctrl($edit, 'Z')
    Assert-Pane 1005 'Обычный'
    [IndexSmoke]::Replace($edit, '')
    Close-TestStandalone $edit
    $timer.Restart()
    while ([IndexSmoke]::IsWindowVisible($edit)) {
        if ($timer.ElapsedMilliseconds -gt 3000) { throw 'Blank editor did not close after profile change.' }
        Start-Sleep -Milliseconds 20
    }
    Write-Host 'PASS: styles, Greek input, status, both double clicks, selection, apply, undo, blank close.'
} finally {
    if ($modal -and [IndexSmoke]::IsWindowVisible($modal)) { [IndexSmoke]::Button($modal, 2) }
    if ($edit -and [IndexSmoke]::IsWindowVisible($edit)) { Close-TestStandalone $edit }
}
