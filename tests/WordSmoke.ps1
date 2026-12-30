# Run in an interactive Windows session, after registration. No keyboard/mouse input.
$ErrorActionPreference = 'Stop'
$first = 'x_{i}'
$second = 'x_{i+1} + β^{n−2} = A_{мин}^{k+1}'
$folder = [IO.Directory]::CreateDirectory((Join-Path $PSScriptRoot '..\build'))
$path = Join-Path $folder.FullName "WordSmoke-$([guid]::NewGuid()).docx"

. (Join-Path $PSScriptRoot 'EditorDriver.ps1')

function Edit-TestFormula($shape, $expected, $replacement, [bool]$apply, [scriptblock]$action) {
    $timer = [Diagnostics.Stopwatch]::StartNew()
    if ((Get-TestEditor) -eq [IntPtr]::Zero) {
        $timer.Restart()
        $shape.OLEFormat.DoVerb(0)
    }
    while (($edit = Get-TestEditor) -eq [IntPtr]::Zero) {
        if ($timer.Elapsed.TotalSeconds -gt 10) { throw 'No editor window after DoVerb.' }
        Start-Sleep -Milliseconds 20
    }
    $frame = [IndexSmoke]::Root($edit)
    $success = $false
    try {
        $actual = [IndexSmoke]::Read($edit)
        if ($null -ne $expected -and $actual -cne $expected) { throw "Expected '$expected', got '$actual'." }
        Write-Host "Opened '$actual', server PID $($script:server.Id), $($timer.ElapsedMilliseconds) ms to read"
        if ($action) { & $action $edit }
        else { [IndexSmoke]::Replace($edit, $replacement) }
        $actual = [IndexSmoke]::Read($edit)
        if ($actual -cne $replacement) { throw "Expected '$replacement', got '$actual'." }
        $success = $true
    } finally { [IndexSmoke]::Finish($edit, ($success -and $apply)) }
    $timer.Restart()
    # Word can hide the OLE frame before completing the previous activation.
    while ([IndexSmoke]::IsWindow($frame)) {
        if ($timer.Elapsed.TotalSeconds -gt 10) { throw 'Editor did not close.' }
        Start-Sleep -Milliseconds 20
    }
    if ($script:server.HasExited) { throw 'Server quit after editing.' }
}

function Get-TestShape($document) {
    if ($document.InlineShapes.Count -ne 1) { throw 'Expected one inline shape.' }
    $item = $document.InlineShapes.Item(1)
    if ($item.OLEFormat.ProgID -ne $className) { throw "Unexpected ProgID $($item.OLEFormat.ProgID)" }
    if ($item.Width -le 0 -or $item.Height -le 0) { throw 'Invalid size.' }
    Write-Host "Reopened $className, $($item.Width) x $($item.Height) pt"
    return $item
}

function Get-VectorHash([byte[]]$wmf) {
    if ($wmf.Length -ge 88 -and [BitConverter]::ToUInt32($wmf, 40) -eq 0x464d4520) {
        $offset = $curves = $fills = 0
        while ($offset + 8 -le $wmf.Length) {
            $type = [BitConverter]::ToUInt32($wmf,$offset)
            $bytes = [BitConverter]::ToUInt32($wmf,$offset + 4)
            if ($bytes -lt 8 -or $offset + $bytes -gt $wmf.Length) { throw 'Invalid EMF record.' }
            if ($type -in 5,88) { ++$curves } # EMR_POLYBEZIERTO, EMR_POLYBEZIERTO16
            if ($type -eq 62) { ++$fills }
            $offset += $bytes
        }
        if (!$curves -or !$fills) { throw 'Missing EMF curves or fill.' }
        Write-Host "EMF: $curves Bezier records, $fills fills"
        return [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($wmf))
    }
    # Word may include a 22-byte placeable header before METAHEADER.
    $start = if ([BitConverter]::ToUInt32($wmf, 0) -eq 0x9ac6cdd7u) { 22 } else { 0 }
    $offset = $start + 2 * [BitConverter]::ToUInt16($wmf, $start + 2)
    $hasContours = $false
    while ($offset + 6 -le $wmf.Length) {
        $bytes = 2L * [BitConverter]::ToUInt32($wmf, $offset)
        if ($bytes -lt 6 -or $offset + $bytes -gt $wmf.Length) { throw 'Invalid WMF record.' }
        $fn = [BitConverter]::ToUInt16($wmf, $offset + 4)
        if ($fn -in 0x0521,0x0a32) { throw 'Text disables smoothing in the Word preview.' }
        if ($fn -eq 0x0538) { # META_POLYPOLYGON
            $count = [BitConverter]::ToUInt16($wmf, $offset + 6)
            $points = ($bytes - 8 - 2 * $count) / 4
            if (!$count -or $points -lt 3) { throw 'Empty WMF path.' }
            $hasContours = $true
            Write-Host "WMF PolyPolygon: $count contours, $points points"
        }
        $offset += $bytes
    }
    if (!$hasContours) { throw 'Missing vector contours in Word preview.' }
    return [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($wmf))
}

function Read-PartXml($zip, $name) {
    $reader = [IO.StreamReader]::new($zip.GetEntry($name).Open())
    try { return [xml]$reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Test-VectorPdf($file) {
    # Single-object test page. Word writes a Flate-compressed vector form.
    $pdf = [IO.File]::ReadAllBytes($file)
    $text = [Text.Encoding]::Latin1.GetString($pdf)
    if ($text -match '/Subtype\s*/Image\b') { throw 'Found bitmap in test PDF.' }
    foreach ($match in [regex]::Matches($text, '(?<!end)stream\r?\n')) {
        $start = $match.Index + $match.Length
        if ($pdf[$start] -ne 120) { continue }
        $inputBytes = [IO.MemoryStream]::new($pdf, $start, $pdf.Length - $start, $false)
        $inflate = [IO.Compression.ZLibStream]::new($inputBytes, [IO.Compression.CompressionMode]::Decompress)
        $reader = [IO.StreamReader]::new($inflate,[Text.Encoding]::Latin1)
        try { $drawing = $reader.ReadToEnd() } finally { $reader.Dispose(); $inputBytes.Dispose() }
        $lines = [regex]::Matches($drawing, '\s+l\b').Count
        $curves = [regex]::Matches($drawing, '\s+[cvy]\b').Count
        if (($lines + $curves) -gt 50 -and $drawing -match '\s+m\b' -and $drawing -match '\s+f\b') {
            Write-Host "PDF: $lines lines, $curves curves, $($pdf.Length) bytes"
            return
        }
    }
    throw 'No filled vector path found in PDF.'
}

function Test-WordPreview($previewWidth,$previewHeight,$file,$hasTemplates) {
    # Read the actual Word preview. Saving OLE text alone won't catch a blank or solid WMF.
    Add-Type -AssemblyName System.Drawing
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $xml = Read-PartXml $zip 'word/document.xml'
        $rels = (Read-PartXml $zip 'word/_rels/document.xml.rels').Relationships.Relationship
        $ole = $xml.GetElementsByTagName('o:OLEObject')
        if ($ole.Count -ne 1 -or $ole[0].ProgID -ne $className) { throw 'Unexpected document object.' }
        $shape = $ole[0].ParentNode.shape
        if ($shape.id -ne $ole[0].ShapeID) { throw 'Preview shape mismatch.' }
        $ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        $objectId = $ole[0].GetAttribute('id',$ns)
        $imageId = $shape.imagedata.GetAttribute('id',$ns)
        $object = $zip.GetEntry('word/' + ($rels | Where-Object Id -eq $objectId).Target)
        $imagePart = $zip.GetEntry('word/' + ($rels | Where-Object Id -eq $imageId).Target)
        if (!$imagePart -or $imagePart.Name -notmatch '\.(wmf|emf)$') { throw 'Missing vector image.' }
        Write-Host "$($imagePart.FullName), $($imagePart.Length) bytes"
        if (!$object) { throw 'No embedded object.' }
        $storage = [IO.Path]::ChangeExtension($path, '.bin')
        [IO.Compression.ZipFileExtensions]::ExtractToFile($object, $storage)
        try {
            & (Join-Path $folder.FullName 'Release\OleTransfer.exe') $storage $classId | Out-Host
            if ($LASTEXITCODE) { throw 'OLE transfer failed.' }
        } finally {
            Remove-Item -LiteralPath $storage
        }
        $stream = $imagePart.Open()
        $buffer = [IO.MemoryStream]::new()
        $stream.CopyTo($buffer)
        if ($imagePart.Name -match '\.wmf$') {
            $bytes = $buffer.ToArray()
            $offset = if ([BitConverter]::ToUInt32($bytes,0) -eq 0x9ac6cdd7u) { 40 } else { 18 }
            $delta = [BitConverter]::ToUInt16($bytes,$offset+20)
            $position = $ole[0].ParentNode.ParentNode.rPr.position
            if ([Text.Encoding]::ASCII.GetString($bytes,$offset+10,8) -cne 'MathType' -or
                !$delta -or $delta % 8 -or !$position -or [int]$position.val -ne -$delta/8) {
                throw "Word baseline mismatch after editing. WMF $delta/16 pt, DOCX $($position.val)/2 pt."
            }
            Write-Host "Automatic baseline shift $($position.val/2) pt"
        }
        $vectorHash = Get-VectorHash $buffer.ToArray()
        $buffer.Position = 0
        $image = [Drawing.Imaging.Metafile]::new($buffer)
        $bitmap = [Drawing.Bitmap]::new($previewWidth,$previewHeight)
        $graphics = [Drawing.Graphics]::FromImage($bitmap)
        $graphics.Clear([Drawing.Color]::White)
        $graphics.DrawImage($image,0,0,$previewWidth,$previewHeight)
        $bitmap.Save((Join-Path $folder.FullName $file), [Drawing.Imaging.ImageFormat]::Png)
        $ink = @(0,0,0)
        for ($y = 0; $y -lt $previewHeight; $y += 2) {
            $row = [Math]::Floor(3 * $y / $previewHeight)
            for ($x = 0; $x -lt $previewWidth; $x += 2) {
                if ($bitmap.GetPixel($x,$y).R -lt 128) { ++$ink[$row] }
            }
        }
        if ($hasTemplates) {
            if (($ink | Measure-Object -Minimum).Minimum -lt 25) { throw "Incomplete template WMF: $ink" }
        } elseif ($ink[0] -lt 80 -or $ink[1] -lt 20 -or $ink[2] -ne 0) {
            throw "Expected two visible lines and a blank third line in WMF. Dark samples per row: $ink"
        }
        return $vectorHash
    } finally {
        foreach ($resource in $graphics,$bitmap,$image,$stream,$buffer,$zip) {
            if ($resource) { $resource.Dispose() }
        }
    }
}

Assert-IndexRegistration
if ((Get-TestEditor) -ne [IntPtr]::Zero) { throw 'Close index editor windows before running this test.' }
$word = $doc = $shape = $null
$owned = $false
try {
    Write-Host "Existing WINWORD processes: $((Get-Process WINWORD -ErrorAction SilentlyContinue).Id)"
    $word = New-Object -ComObject Word.Application
    if ($word.Visible -or $word.Documents.Count) { throw 'Expected a separate hidden Word instance.' }
    $owned = $true
    $doc = $word.Documents.Add()
    Write-Host "Word $($word.Version) build $($word.Build), inserting $className, test file $path"
    $start = [Diagnostics.Stopwatch]::StartNew()
    $shape = $doc.InlineShapes.AddOLEObject($className)
    Write-Host "AddOLEObject took $($start.ElapsedMilliseconds) ms"
    Edit-TestFormula $shape '' $first $true {
        param($edit)
        Set-TestSize $edit '16,5'
        [IndexSmoke]::Type($edit, 'x')
        [IndexSmoke]::Ctrl($edit, 'L')
        [IndexSmoke]::Type($edit, 'i')
    }
    $doc.SaveAs2($path, 16, $false, '', $false)
    $doc.Close(0)
    $doc = $null

    $doc = $word.Documents.Open($path, $false, $false, $false)
    $shape = Get-TestShape $doc
    $width = $shape.Width
    $height = $shape.Height
    Edit-TestFormula $shape $first "$first+12" $false {
        param($edit)
        if ([IndexSmoke]::Pane($edit,1002) -ne [IntPtr]::Zero -or [IndexSmoke]::Pane($edit,1003) -ne [IntPtr]::Zero) {
            throw 'Unexpected action buttons.'
        }
        Set-TestZoom $edit 400
        [IndexSmoke]::Type($edit,'+1')
        [IndexSmoke]::Ctrl($edit,'S')
        $wait = [Diagnostics.Stopwatch]::StartNew()
        while ($shape.Width -le $width) {
            if ($wait.ElapsedMilliseconds -gt 5000) { throw 'Ctrl+S did not update Word.' }
            Start-Sleep -Milliseconds 40
        }
        [IndexSmoke]::PostKey($edit,27)
        Start-Sleep -Milliseconds 100
        if (![IndexSmoke]::IsWindowVisible($edit) -or ![IndexSmoke]::IsWindowEnabled([IndexSmoke]::Root($edit))) {
            throw 'Ctrl+S or Esc interrupted editing.'
        }
        [IndexSmoke]::Type($edit,'2')
    }
    # Explicit discard only reverts changes since the last Ctrl+S.
    Edit-TestFormula $shape "$first+1" $first $true {
        param($edit)
        [IndexSmoke]::Key($edit,8)
        [IndexSmoke]::Key($edit,8)
    }
    Write-Host 'PASS: Ctrl+S in Word, continued editing, Esc, discard after save, automatic update on close.'
    Edit-TestFormula $shape 'x_{i}' $second $true {
        param($edit)
        $label = [IndexSmoke]::Read([IndexSmoke]::Pane($edit,1005))
        if (!$label.Contains('16.5 пт')) { throw "Missing stored Full size '$label'." }
        [IndexSmoke]::Key($edit, 0x25)
        [IndexSmoke]::Type($edit, '+1')
        [IndexSmoke]::Key($edit, 9)
        [IndexSmoke]::Type($edit, ' + β')
        [IndexSmoke]::Ctrl($edit, 'H')
        [IndexSmoke]::Type($edit, 'n−2')
        [IndexSmoke]::Key($edit, 9)
        [IndexSmoke]::Type($edit, ' = ')
        [IndexSmoke]::Ctrl($edit, 'B')
        [IndexSmoke]::Type($edit, 'A')
        [IndexSmoke]::Ctrl($edit, 'J')
        [IndexSmoke]::Type($edit, 'мин')
        [IndexSmoke]::Key($edit, 9)
        [IndexSmoke]::Shortcut($edit, 'U', 13)
        [IndexSmoke]::Command($edit, 32806) # User 1 size
        [IndexSmoke]::Type($edit, 'k+1')
    }
    $doc.Save()
    $doc.Close(0)
    $doc = $null

    $doc = $word.Documents.Open($path, $false, $false, $false)
    $shape = Get-TestShape $doc
    if ($shape.Width -le $width) { throw 'Longer formula did not grow in Word.' }
    if ($shape.Height -le $height) { throw 'Indexed formula did not grow vertically.' }
    Edit-TestFormula $shape $second 'x_{i+1} + β^{n−2} = A_{мин}^{k+10}' $false {
        param($edit)
        [IndexSmoke]::Key($edit, 0x25) # Left from the base line enters the saved upper field
        foreach ($pane in 1004,1005) {
            $label = [IndexSmoke]::Read([IndexSmoke]::Pane($edit,$pane))
            if (!$label.Contains('Пользователя 1')) { throw "Missing stored style or size '$label'." }
        }
        [IndexSmoke]::Type($edit, '0')
    }
    Edit-TestFormula $shape $second 'discard' $false
    Edit-TestFormula $shape $second $second $false {
        param($edit)
        [IndexSmoke]::Key($edit, 0x25)
        [IndexSmoke]::Key($edit, 0x24)
        [IndexSmoke]::Key($edit, 0x25)
        $label = [IndexSmoke]::Read([IndexSmoke]::Pane($edit,1004))
        if (!$label.Contains('Вектор')) { throw "Missing vector style before indices '$label'." }
    }
    $previousHeight = $shape.Height
    $multiline = "$second`nc=d`n"
    Edit-TestFormula $shape $second $multiline $true {
        param($edit)
        [IndexSmoke]::Type($edit, "`rc=d`r")
    }
    $doc.Save()
    $doc.Close(0)
    $doc = $null
    $doc = $word.Documents.Open($path, $false, $false, $false)
    $shape = Get-TestShape $doc
    if ($shape.Height -le $previousHeight) { throw 'Multiline formula did not grow vertically.' }
    $previewWidth = 480
    $previewHeight = [int]($previewWidth * $shape.Height / $shape.Width)
    Edit-TestFormula $shape $multiline $multiline $false { param($edit) }
    $doc.Close(0)
    $doc = $null

    $null = Test-WordPreview $previewWidth $previewHeight 'word-styles.png' $false
    $doc = $word.Documents.Open($path, $false, $false, $false)
    $shape = Get-TestShape $doc
    $templates = [IndexSmoke]::Templates
    Edit-TestFormula $shape $multiline $templates $true {
        param($edit)
        [IndexSmoke]::Replace($edit,'')
        [IndexSmoke]::TemplateSample($edit)
    }
    $doc.Save()
    $doc.Close(0)
    $doc = $word.Documents.Open($path, $false, $false, $false)
    $shape = Get-TestShape $doc
    $previewHeight = [int]($previewWidth * $shape.Height / $shape.Width)
    Edit-TestFormula $shape $templates $templates $false { param($edit) }
    $doc.Close(0)
    $doc = $null
    $null = Test-WordPreview $previewWidth $previewHeight 'word-template.png' $true

    $previous = $templates
    $changed = [IndexSmoke]::WithIntegral.Replace('{Γ}', '{Γ+1}')
    foreach ($step in '12','14','limits') {
        $doc = $word.Documents.Open($path, $false, $false, $false)
        $shape = Get-TestShape $doc
        if ($step -eq 'limits') {
            $expected = $changed
            $editLimits = {
                param($edit)
                [IndexSmoke]::Key($edit, 0x25) # Left into the contour label
                [IndexSmoke]::Type($edit, '+1')
            }
            Edit-TestFormula $shape $previous $expected $false $editLimits
            Edit-TestFormula $shape $previous $expected $true $editLimits
        } else {
            $expected = [IndexSmoke]::WithIntegral
            Edit-TestFormula $shape $previous $expected $true {
                param($edit)
                [IndexSmoke]::Replace($edit,'')
                Set-TestSize $edit $step
                [IndexSmoke]::ComparisonSample($edit)
            }
        }
        $doc.Save()
        $doc.Close(0)
        $doc = $word.Documents.Open($path, $false, $false, $false)
        $shape = Get-TestShape $doc
        $previewHeight = [int]($previewWidth * $shape.Height / $shape.Width)
        Edit-TestFormula $shape $expected $expected $false { param($edit) }
        $doc.Close(0)
        $doc = $null
        $hash = Test-WordPreview $previewWidth $previewHeight "word-integral-$step.png" $true
        if ($step -eq 'limits' -and $lastHash -eq $hash) { throw 'Stale WMF after editing limits.' }
        $lastHash = $hash
        $previous = $expected
    }
    $sample = [IndexSmoke]::WithFences + ' f(z)'
    $revised = $sample.Replace('{a}', '{b+2}').Replace('{n}', '{m}')
    foreach ($step in 'fences','revised') {
        $doc = $word.Documents.Open($path, $false, $false, $false)
        $shape = Get-TestShape $doc
        if ($step -eq 'fences') {
            $expected = $sample
            Edit-TestFormula $shape $previous $sample $true {
                param($edit)
                [IndexSmoke]::Replace($edit,'')
                [IndexSmoke]::TemplateSample($edit,$true)
                [IndexSmoke]::Type($edit,' f(z)')
            }
        } else {
            $expected = $revised
            Edit-TestFormula $shape $sample $revised $true {
                param($edit)
                # Move past the plain text, then into the sum's upper limit.
                for ($i = 0; $i -lt 6; ++$i) { [IndexSmoke]::Key($edit,0x25) }
                [IndexSmoke]::Key($edit,8)
                [IndexSmoke]::Type($edit,'m')
                # Home within the field, then move left to the previous field.
                # Upper limit -> lower -> summand -> denominator.
                [IndexSmoke]::Key($edit,0x24)
                [IndexSmoke]::Key($edit,0x25)
                [IndexSmoke]::Key($edit,0x24)
                [IndexSmoke]::Key($edit,0x25)
                [IndexSmoke]::Key($edit,0x24)
                for ($i = 0; $i -lt 4; ++$i) { [IndexSmoke]::Key($edit,0x25) }
                [IndexSmoke]::Key($edit,8)
                [IndexSmoke]::Type($edit,'b+2')
            }
        }
        $doc.Save()
        $doc.Close(0)
        $doc = $word.Documents.Open($path, $false, $false, $false)
        $shape = Get-TestShape $doc
        Edit-TestFormula $shape $expected $expected $false { param($edit) }
        $previewHeight = [int]($previewWidth * $shape.Height / $shape.Width)
        $pdf = [IO.Path]::ChangeExtension($path, "$step.pdf")
        $doc.ExportAsFixedFormat($pdf, 17)
        $doc.Close(0)
        $doc = $null
        $hash = Test-WordPreview $previewWidth $previewHeight "word-$step.png" $true
        Test-VectorPdf $pdf
        if ($lastHash -eq $hash) { throw "Stale WMF after $step." }
        $lastHash = $hash
    }
    $doc = $word.Documents.Open($path, $false, $false, $false)
    $shape = Get-TestShape $doc
    Edit-TestFormula $shape $revised ([IndexSmoke]::Groups) $true {
        param($edit)
        [IndexSmoke]::Replace($edit,'')
        [IndexSmoke]::GroupSample($edit)
    }
    $doc.Save()
    $doc.Close(0)
    $doc = $null
    $doc = $word.Documents.Open($path, $false, $false, $false)
    $shape = Get-TestShape $doc
    $previewWidth = 1100
    $previewHeight = [int]($previewWidth * $shape.Height / $shape.Width)
    Edit-TestFormula $shape ([IndexSmoke]::Groups) ([IndexSmoke]::Groups.Replace('n→∞','n→0')) $false {
        param($edit)
        [IndexSmoke]::Key($edit,0x25) # Left from the end into the lower label
        [IndexSmoke]::Key($edit,8)
        [IndexSmoke]::Type($edit,'0')
    }
    Edit-TestFormula $shape ([IndexSmoke]::Groups) ([IndexSmoke]::Groups) $false { param($edit) }
    $pdf = [IO.Path]::ChangeExtension($path, 'groups.pdf')
    $doc.ExportAsFixedFormat($pdf, 17)
    $doc.Close(0)
    $doc = $null
    $null = Test-WordPreview $previewWidth $previewHeight 'word-groups.png' $true
    Test-VectorPdf $pdf
    Write-Host "PASS: insertion, six template groups, edit, save/reopen, size, cancel, server reuse, preview. $path"
} finally {
    try { if ($doc) { $doc.Close(0) } }
    finally {
        if ($owned -and !$word.Visible -and !$word.Documents.Count) { $word.Quit(0) }
        $shape = $doc = $word = $null
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}
