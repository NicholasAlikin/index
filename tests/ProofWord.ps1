# Fresh hidden Word, one index object per page with two plain text anchors.
param([ValidatePattern('^[a-zA-Z0-9_-]+$')][string]$Run = 'proof',
      [int[]]$Points = @(10,12,14), [ValidateRange(1,19)][int]$Last = 19,
      [switch]$Measure, [switch]$Capture, [switch]$CompareScript)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\EditorDriver.ps1"
$folder = [IO.Directory]::CreateDirectory((Join-Path $PSScriptRoot "..\build\stage7\$Run"))
Assert-IndexRegistration
if ((Get-TestEditor) -ne [IntPtr]::Zero) { throw 'Close index windows before this test.' }

# Each token is one typed substring, palette command or Tab.
function Write-Sample([IntPtr]$edit, [int]$n) {
    $chi = 'χ _ 0 | ^ (0) |'
    $chi1 = 'χ _ 1 | ^ (0) |'
    $chij = 'χ _ 0 | ^ (j) |'
    $partial = "F ∂ ^ 2 | $chij | ∂s ^ 2 | |"
    $du = 'F ∂u | ∂n |'
    $dv = 'F ∂v | ∂n |'
    $tokens = switch ($n) {
        1 { 'R a |' }
        2 { 'a _ 1 | f' }
        3 { 'χ ^ (0) | = S ε ^ k | χ _ k | ^ (0) | (ξ,ζ) | k=0 | ∞ |' }
        4 { "N ( χ _ 2 | ^ (j) | ) = II ( 2b $partial +λ _ 0 | $chij ) dη _ j | dη _ j | | −3 $partial" }
        5 { "λ _ 1 | =− F IIO L ( $chi ) $chi1 dS | Ω | +B ( $chi1 , $chi ) | IIO ( ∇ ^ 2 | $chi −b $chi ) $chi dS | Ω | |" }
        6 { "B(u,v)=b CO ( F ∂Δu | ∂n | v−Δu $dv + $du Δv−u F ∂Δv | ∂n | ) ds | Γ | +λ _ 0 | CO ( $du v−u $dv ) ds | Γ |" }
        7 { 'a=b' }
        8 { [IndexSmoke]::Shortcut($edit,'E',13); 'a=b' }
        9 { 'f(z)' }
        10 { 'sin(α)' }
        11 { 'A _ мин | ^ k+1 |' }
        12 { '( F x+1 | a | ) = S x _ i | | i=1 | n |' }
        13 { 'F x+1 | R a | | = S x _ i | | i=1 | n | + CS f(z) thin dz | Γ |' }
        14 { 'IS F x ^ 2 | | R 1−x ^ 2 | | | thin dx | 0 | 1 | em RR R x | | 3 |' }
        15 { 'IC F x ^ 2 | | R 1−x ^ 2 | | | thin dx | 0 | 1 | em RR R x | | 3 |' }
        16 { '{ F a | F b | F c | F d | e | | | | | arrow a+b+c+d+e+f | n→∞ |' }
        17 { 'C 0a |' }
        18 { 'x ^ x ^ x ^ x ^ x ^ x ^ x | | | | | | enter F | | enter' }
        19 { 'x+' * 511 + 'xy' }
    }
    $buttons = @{
        '(' = 10,0,0; '{' = 10,2,0; F = 11,0,0; R = 11,0,3; RR = 11,1,3
        S = 13,2,0; II = 14,0,2; IIO = 14,1,2; CO = 14,1,4; CS = 14,2,4
        C = 14,0,4; IS = 14,2,0; IC = 14,1,0; arrow = 16,2,0
    }
    foreach ($t in $tokens.Split(' ', [StringSplitOptions]::RemoveEmptyEntries)) {
        if ($buttons.Keys -ccontains $t) {
            $b = $buttons[$t]
            [IndexSmoke]::Choose($edit,$b[0],$b[1],$b[2])
        } else {
            switch -CaseSensitive ($t) {
                '_' { [IndexSmoke]::Ctrl($edit,'L') }
                '^' { [IndexSmoke]::Ctrl($edit,'H') }
                '|' { [IndexSmoke]::Key($edit,9) }
                ')' { [IndexSmoke]::Key($edit,9) }
                'thin' { [IndexSmoke]::Type($edit,[char]0x2009) }
                'em' { [IndexSmoke]::Type($edit,[char]0x2003) }
                'enter' { [IndexSmoke]::Type($edit,[char]13) }
                default { [IndexSmoke]::Type($edit,$t) }
            }
        }
    }
}

function Edit-Sample($shape, $size, $n) {
    if ((Get-TestEditor) -eq [IntPtr]::Zero) { $shape.OLEFormat.DoVerb(0) }
    $timer = [Diagnostics.Stopwatch]::StartNew()
    while (($edit = Get-TestEditor) -eq [IntPtr]::Zero) {
        if ($timer.ElapsedMilliseconds -gt 10000) { throw 'Editor did not open.' }
        Start-Sleep -Milliseconds 20
    }
    if ([IndexSmoke]::Read($edit)) { throw 'Expected an empty new equation.' }
    $ok = $false
    try {
        Set-TestSize $edit $size
        Write-Sample $edit $n
        $linear = [IndexSmoke]::Read($edit)
        if (!$linear -or ($n -lt 18 -and $linear.Contains('{}'))) { throw "Incomplete sample $n $linear" }
        if ($Capture) {
            $current = 200
            foreach ($z in 100,150,200,400) {
                while ($current -gt $z) { [IndexSmoke]::Command($edit,32775); $current -= 50 }
                while ($current -lt $z) { [IndexSmoke]::Command($edit,32774); $current += 50 }
                if ([IndexSmoke]::Read($edit) -cne $linear) { throw "Zoom changed sample $n" }
                [IndexSmoke]::CheckCaretVisible($edit)
                Save-EditorCapture $edit "stage7\$Run\$size-$n-$z.png"
            }
        }
        $ok = $true
    } finally { [IndexSmoke]::Finish($edit, $ok) }
    $timer.Restart()
    while ([IndexSmoke]::IsWindowVisible($edit)) {
        if ($timer.ElapsedMilliseconds -gt 10000) { throw 'Editor did not close.' }
        Start-Sleep -Milliseconds 20
    }
    Write-Host "$size #$n $($shape.Width) x $($shape.Height) $linear"
    return $linear
}

$word = $doc = $null
$own = $false
Write-Host "Existing WINWORD processes: $((Get-Process WINWORD -ErrorAction SilentlyContinue).Id)"
try {
    $word = New-Object -ComObject Word.Application
    if ($word.Visible -or $word.Documents.Count) { throw 'Expected a separate hidden Word instance.' }
    $own = $true
    Write-Host "Word $($word.Version) build $($word.Build)"
    foreach ($size in $Points) {
        $path = Join-Path $folder.FullName "$size.docx"
        if (Test-Path -LiteralPath $path) { throw "Pick a new Run name. Already exists: $path" }
        $doc = $word.Documents.Add()
        $doc.PageSetup.PageWidth = 760
        $doc.PageSetup.PageHeight = 310
        $doc.PageSetup.LeftMargin = $doc.PageSetup.RightMargin = 30
        $doc.PageSetup.TopMargin = $doc.PageSetup.BottomMargin = 36
        $doc.Content.Text = (@("a$([char]0x2003)$([char]0x2003)a") * $Last) -join [char]13
        $doc.Content.Font.Name = 'Times New Roman'
        $doc.Content.Font.Size = $size
        $doc.Content.Font.Italic = 0
        $doc.Content.Font.Bold = 0
        $doc.Content.ParagraphFormat.SpaceAfter = 0
        $doc.Content.ParagraphFormat.SpaceBefore = 0
        $doc.Content.ParagraphFormat.LineSpacingRule = 0
        $doc.Content.ParagraphFormat.FirstLineIndent = 0
        $doc.Content.ParagraphFormat.LeftIndent = 0
        $lines = foreach ($n in 1..$Last) {
            if ($word.Visible -or $word.Documents.Count -ne 1 -or (Get-TestEditor) -ne [IntPtr]::Zero) { throw 'Unexpected window.' }
            $para = $doc.Paragraphs.Item($n)
            if ($n -gt 1) { $para.PageBreakBefore = -1 }
            $x = $para.Range.Start + 2
            $pos = $doc.Range($x,$x)
            $item = $doc.InlineShapes.AddOLEObject($className,[Type]::Missing,$false,$false,[Type]::Missing,[Type]::Missing,[Type]::Missing,$pos)
            $linear = Edit-Sample $item $size $n
            if ($n -eq 19) {
                $item.LockAspectRatio = -1
                $item.Width = 600
            }
            $linear
        }
        if ($Measure -and $size -eq 14 -and $Last -ge 13) {
            . "$PSScriptRoot\PerformanceWord.ps1"
            Measure-WordEdits -Document $doc -Number 13 -Expected $lines[12]
        }
        $lines | ConvertTo-Json -AsArray | Set-Content (Join-Path $folder.FullName "$size.json")
        $doc.SaveAs2($path,16)
        $doc.Close(0)
        $doc = $null
        $doc = $word.Documents.Open($path,$false,$false,$false)
        if ($doc.InlineShapes.Count -ne $Last) { throw 'Object count changed.' }
        $doc.ExportAsFixedFormat([IO.Path]::ChangeExtension($path, '.pdf'),17)
        if ($CompareScript) {
            $doc.Close(0)
            $doc = $null
            $aligned = [IO.Path]::ChangeExtension($path,'.aligned.docx')
            & "$PSScriptRoot\..\Align-Index.ps1" $path $aligned
            $doc = $word.Documents.Open($aligned,$false,$false,$false)
            if ($doc.InlineShapes.Count -ne $Last) { throw 'Aligned object count changed.' }
            $doc.ExportAsFixedFormat([IO.Path]::ChangeExtension($aligned, '.pdf'),17)
        }
        # Check that a run-level baseline adjustment leaves OLE activation intact.
        if ($word.Visible -or $word.Documents.Count -ne 1 -or (Get-TestEditor) -ne [IntPtr]::Zero) { throw 'Unexpected window.' }
        $doc.InlineShapes.Item(1).OLEFormat.DoVerb(0)
        $timer = [Diagnostics.Stopwatch]::StartNew()
        while (($edit = Get-TestEditor) -eq [IntPtr]::Zero) {
            if ($timer.ElapsedMilliseconds -gt 10000) { throw 'Could not reactivate the aligned root.' }
            Start-Sleep -Milliseconds 20
        }
        try {
            if ([IndexSmoke]::Read($edit) -cne '√{a}') { throw 'Aligned root changed.' }
        } finally { [IndexSmoke]::Finish($edit, $false) }
        while ([IndexSmoke]::IsWindowVisible($edit)) {
            if ($timer.ElapsedMilliseconds -gt 15000) { throw 'Aligned root did not close.' }
            Start-Sleep -Milliseconds 20
        }
        Write-Host "PASS: reactivated aligned root, $size pt"
        $doc.Close(0)
        $doc = $null
    }
} finally {
    if ($doc) { $doc.Close(0) }
    if ($own -and !$word.Visible -and !$word.Documents.Count) { $word.Quit(0) }
}
