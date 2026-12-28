# PowerShell 7. Adjust only inline index objects in a new copy of a DOCX.
[CmdletBinding()]
param([Parameter(Mandatory,Position=0)][string]$Path,
      [Parameter(Position=1)][string]$OutputPath)
$ErrorActionPreference = 'Stop'
$source = (Get-Item -LiteralPath $Path -ErrorAction Stop).FullName
if (!$OutputPath) { $OutputPath = [IO.Path]::ChangeExtension($source,'.aligned.docx') }
$dest = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
if ([IO.Path]::GetExtension($source) -ne '.docx' -or [IO.Path]::GetExtension($dest) -ne '.docx') {
    throw 'Expected a DOCX and a new destination ending in .docx.'
}
if ([IO.File]::Exists($dest)) { throw "Destination already exists: $dest" }

function Read-IndexXml($entry) {
    $stream = $entry.Open()
    try {
        $xml = [Xml.XmlDocument]::new()
        $xml.PreserveWhitespace = $true
        $xml.XmlResolver = $null
        $reader = [Xml.XmlReader]::Create($stream)
        try { $xml.Load($reader) } finally { $reader.Dispose() }
        return $xml
    } finally { $stream.Dispose() }
}

function Get-IndexDepth($entry) {
    # WMF may have an Aldus header. Inspect records, never search arbitrary
    # bytes for a signature. A Word baseline may precede the height fraction.
    $stream = $entry.Open()
    $reader = [IO.BinaryReader]::new($stream)
    try {
        if ($stream.Length -lt 40) { return }
        $offset = if ($reader.ReadUInt32() -eq 0x9ac6cdd7u) { 22 } else { 0 }
        if ($stream.Length -lt $offset + 40) { return }
        $null = $reader.ReadBytes($offset + 18 - 4)
        foreach ($index in 0,1) {
            if ($stream.Length -lt $offset + 40 + 22*$index -or
                $reader.ReadUInt32() -ne 11 -or $reader.ReadUInt16() -ne 0x0626 -or
                $reader.ReadUInt16() -ne 15 -or $reader.ReadUInt16() -ne 12) { return }
            $tag = [Text.Encoding]::ASCII.GetString($reader.ReadBytes(8))
            $depth = $reader.ReadUInt32()
            if ($tag -ceq 'indexBL1' -and $depth -le 1000000) { return $depth / 1000000.0 }
            if ($tag -cne 'MathType' -or ($depth -band 0xffff)) { return }
        }
    } finally { $reader.Dispose() }
}

$copy = [IO.MemoryStream]::new()
try {
    $inputFile = [IO.File]::OpenRead($source)
    try { $inputFile.CopyTo($copy) } finally { $inputFile.Dispose() }
    $copy.Position = 0
    $zip = [IO.Compression.ZipArchive]::new($copy, [IO.Compression.ZipArchiveMode]::Update, $true)
    $found = $adjusted = 0
    try {
        if ($zip.Entries.FullName -like '_xmlsignatures/*') { throw 'Signed documents are not supported.' }
        $part = $zip.GetEntry('word/document.xml')
        $doc = Read-IndexXml $part
        $rels = Read-IndexXml ($zip.GetEntry('word/_rels/document.xml.rels'))
        $images = @{}
        $objects = @{}
        foreach ($link in $rels.DocumentElement.ChildNodes) {
            if ($link.TargetMode -eq 'External') { continue }
            if ($link.Type -like '*/image' -and $link.Target -match '^media/[^/\\]+\.wmf$') {
                $images[$link.Id] = $zip.GetEntry('word/' + $link.Target)
            } elseif ($link.Type -like '*/oleObject' -and $link.Target -match '^embeddings/[^/\\]+\.bin$') {
                $objects[$link.Id] = $zip.GetEntry('word/' + $link.Target)
            }
        }
        $w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        $r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        $ns = [Xml.XmlNamespaceManager]::new($doc.NameTable)
        $ns.AddNamespace('w',$w)
        $ns.AddNamespace('o','urn:schemas-microsoft-com:office:office')
        $ns.AddNamespace('v','urn:schemas-microsoft-com:vml')
        foreach ($ole in $doc.SelectNodes('//w:r/w:object/o:OLEObject[(@ProgID="index.Equation.1" or @ProgID="Equation.index.1") and @Type="Embed"]',$ns)) {
            ++$found
            if (!$objects[$ole.GetAttribute('id',$r)] -or $ole.DrawAspect -eq 'Icon') { continue }
            $run = $ole.ParentNode.ParentNode
            if ($run.SelectNodes('*[not(self::w:rPr)]',$ns).Count -ne 1) { continue }
            $shape = $ole.ParentNode.SelectSingleNode('v:shape',$ns)
            if (!$shape -or $shape.id -ne $ole.ShapeID -or $shape.style -match 'position\s*:\s*absolute') { continue }
            $image = $shape.SelectSingleNode('v:imagedata',$ns)
            if (!$image -or $shape.style -notmatch '(?:^|;)\s*height:\s*(\d*\.?\d+)(pt|in)(?:;|$)') { continue }
            $height = [double]$Matches[1]
            if ($Matches[2] -eq 'in') { $height *= 72 }
            $preview = $images[$image.GetAttribute('id',$r)]
            if (!$preview) { continue }
            $fraction = Get-IndexDepth $preview
            if ($null -eq $fraction) { continue }
            $shift = -[Math]::Round(2 * $height * $fraction)
            if ($shift -lt -3168) { continue }
            $properties = $run.SelectSingleNode('w:rPr',$ns)
            if (!$properties) { $properties = $run.PrependChild($doc.CreateElement('w','rPr',$w)) }
            $position = $properties.SelectSingleNode('w:position',$ns)
            if (!$position) {
                $after = $properties.SelectSingleNode('w:sz|w:szCs|w:highlight|w:u|w:vertAlign|w:lang|w:rPrChange',$ns)
                $position = $properties.InsertBefore($doc.CreateElement('w','position',$w),$after)
            }
            $null = $position.SetAttribute('val',$w,[string][int]$shift)
            ++$adjusted
        }
        if (!$adjusted) { throw 'No supported inline index previews with baseline metadata in document body.' }
        $stream = $part.Open()
        try {
            $stream.SetLength(0)
            $doc.Save($stream)
        } finally { $stream.Dispose() }
    } finally { $zip.Dispose() }
    $out = [IO.File]::Open($dest,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write)
    try { $copy.WriteTo($out) } finally { $out.Dispose() }
    Write-Host "Aligned $adjusted of $found index objects in $dest"
} finally { $copy.Dispose() }
