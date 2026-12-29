# Word /a and a copy with unregistered class IDs simulate a recipient's
# machine. No registry writes, macro changes or clipboard access.
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path "$PSScriptRoot\..").Path
$dir = (New-Item -ItemType Directory -Path "$root\build\WordPortable-$(New-Guid)").FullName
$control = "$dir\control.docx"
$unknown = "$dir\unknown.docx"
$saved = "$dir\saved.docx"
Copy-Item -LiteralPath "$root\documentation\gui-reference\word-numbering.docx" -Destination $control
Copy-Item -LiteralPath $control -Destination $unknown
$missing = New-Guid
$fake = 'Equation.NoSrv.1'
if ((Test-Path "Registry::HKEY_CLASSES_ROOT\$fake") -or
    (Test-Path "Registry::HKEY_CLASSES_ROOT\CLSID\{$missing}")) { throw 'Unexpected registered class.' }
function Read-PartBytes($entry) {
    $s = $entry.Open()
    $ms = [IO.MemoryStream]::new()
    try { $s.CopyTo($ms); return ,$ms.ToArray() } finally { $s.Dispose(); $ms.Dispose() }
}
function Get-FormulaHashes($path) {
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $parts = @($zip.Entries | Where-Object FullName -Match '^word/(embeddings/.*\.bin|media/.*\.wmf)$')
        if ($parts.Count -ne 12) { throw 'Expected six OLE objects and six WMFs.' }
        foreach ($part in $parts) {
            [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([byte[]](Read-PartBytes $part)))
        }
    } finally { $zip.Dispose() }
}
$zip = [IO.Compression.ZipFile]::Open($unknown, [IO.Compression.ZipArchiveMode]::Update)
try {
    $old = [Text.Encoding]::Latin1.GetString(([guid]'68d31a42-66ac-4090-8b07-bed7b74924c3').ToByteArray())
    $new = [Text.Encoding]::Latin1.GetString($missing.ToByteArray())
    $parts = @($zip.Entries | Where-Object FullName -Match '^word/(embeddings/.*\.bin|document.xml)$')
    if ($parts.Count -ne 7) { throw 'Wrong fixture.' }
    foreach ($part in $parts) {
        $text = [Text.Encoding]::Latin1.GetString((Read-PartBytes $part))
        if ($part.FullName.EndsWith('.bin') -and !$text.Contains($old)) { throw 'No original CLSID.' }
        $bytes = [Text.Encoding]::Latin1.GetBytes($text.Replace($old,$new).Replace('Equation.index.1',$fake))
        $s = $part.Open()
        try { $s.SetLength(0); $s.Write($bytes) } finally { $s.Dispose() }
    }
} finally { $zip.Dispose() }
function Test-Numbers($document, $id) {
    if ($document.InlineShapes.Count -ne 6) { throw 'Lost formula.' }
    foreach ($shape in $document.InlineShapes) {
        $actual = $shape.OLEFormat.ProgID
        if ($shape.Type -ne 1 -or ($actual -ne $id -and !($id -eq $fake -and !$actual))) { throw "Expected $id." }
    }
    $numbers = @($document.Fields | Where-Object Type -eq 35 | ForEach-Object { $_.Result.Text } | Where-Object { $_ })
    $refs = @($document.Fields | Where-Object Type -eq 3 | ForEach-Object { $_.Result.Text })
    Write-Host "Numbers $numbers, references $refs"
    if (($numbers -join '') -cne '(1.1)(1.2)(2.1)(2.2)(А.4)(Б.6)' -or ($refs -join '') -cne '(1.1)(1.2)') {
        throw 'Unexpected numbers or links.'
    }
}
function Get-VectorPaths($path) {
    $pdf = [IO.File]::ReadAllBytes($path)
    $text = [Text.Encoding]::Latin1.GetString($pdf)
    foreach ($match in [regex]::Matches($text, '(?<!end)stream\r?\n')) {
        $start = $match.Index + $match.Length
        if ($pdf[$start] -ne 120) { continue }
        $inputBytes = [IO.MemoryStream]::new($pdf, $start, $pdf.Length - $start, $false)
        $inflate = [IO.Compression.ZLibStream]::new($inputBytes,[IO.Compression.CompressionMode]::Decompress)
        $reader = [IO.StreamReader]::new($inflate,[Text.Encoding]::Latin1)
        try { $drawing = $reader.ReadToEnd() } finally { $reader.Dispose() }
        foreach ($m in [regex]::Matches($drawing, '(?m)^[-.0-9 ]+ [mlcvy]\b')) { $m.Value }
    }
}
Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Runtime.InteropServices;
public class PortableWord {
    delegate bool Visit(IntPtr w,IntPtr data);
    [DllImport("user32")] static extern bool EnumWindows(Visit callback,IntPtr data);
    [DllImport("user32")] static extern bool EnumChildWindows(IntPtr w,Visit callback,IntPtr data);
    [DllImport("user32")] static extern int GetClassName(IntPtr w,StringBuilder name,int n);
    [DllImport("user32")] static extern uint GetWindowThreadProcessId(IntPtr w,out int pid);
    [DllImport("oleacc")] static extern int AccessibleObjectFromWindow(IntPtr w, uint id, ref Guid iid, [MarshalAs(UnmanagedType.IDispatch)] out object result);
    public static object Find(int pid) {
        object item=null;
        EnumWindows((root,d) => {
            int id;
            GetWindowThreadProcessId(root,out id);
            if (id!=pid) return true;
            EnumChildWindows(root,(w,d2) => {
                var name=new StringBuilder(128);
                GetClassName(w,name,128);
                if (name.ToString()!="_WwG") return true;
                GetWindowThreadProcessId(w,out id);
                if (id!=pid) return true;
                var guid = new Guid("00020400-0000-0000-C000-000000000046");
                AccessibleObjectFromWindow(w,0xFFFFFFF0u,ref guid,out item);
                return item==null;
            },IntPtr.Zero);
            return item==null;
        },IntPtr.Zero);
        return item;
    }
}
'@
$path = (Get-Item 'registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\winword.exe').GetValue('')
$previous = @((Get-Process WINWORD -ErrorAction SilentlyContinue).Id)
Write-Host "WINWORD before: $previous"
$p = Start-Process -FilePath $path -ArgumentList /a,/q,/w -PassThru -WindowStyle Hidden
Write-Host "Launched $($p.Id)"
if ($p.Id -in $previous) { throw 'PID already in use.' }
for ($i=0; $i -lt 100; ++$i) {
    if ($p.HasExited) { throw 'Word quit.' }
    $window = [PortableWord]::Find($p.Id)
    if ($window) { break }
    Start-Sleep -Milliseconds 100
}
if (!$window) { throw "No Word window in $($p.Id)" }
$word = $window.Application
Write-Host "Word visible $($word.Visible) Documents $($word.Documents.Count)"
if ($word.Documents.Count -ne 1 -or $word.ActiveDocument.Path -or $word.ActiveDocument.Content.End -ne 1 -or !$word.ActiveDocument.Saved) { throw 'Expected a separate blank Word instance.' }
$word.Visible = $false
try {
    if (($word.COMAddIns | Where-Object Connect) -or ($word.AddIns | Where-Object Installed)) {
        throw 'Expected no Word add-ins under /a.'
    }
    $word.ActiveDocument.Close(0)
    foreach ($inputDoc in $control,$unknown,$saved) {
        $doc = $word.Documents.Open($inputDoc,$false,$false,$false)
        $id = if ($inputDoc -eq $control) { 'Equation.index.1' } else { $fake }
        Write-Host "$inputDoc with $id"
        Test-Numbers $doc $id
        if ($doc.Fields.Update()) { throw 'Field update failed.' }
        Test-Numbers $doc $id
        $doc.ExportAsFixedFormat("$inputDoc.pdf",17)
        if ($inputDoc -eq $unknown) { $doc.SaveAs2($saved,16,$false,'',$false) }
        $doc.Close(0)
        $doc = $null
    }
} finally {
    if ($doc -and !$word.Visible -and $word.Documents.Count -eq 1) { $doc.Close(0) }
    if (!$word.Visible -and !$word.Documents.Count) { $word.Quit(0) }
}
if (Compare-Object (Get-FormulaHashes $unknown) (Get-FormulaHashes $saved)) { throw 'OLE data or WMF changed.' }
$original = @(Get-VectorPaths "$control.pdf")
if ($original.Count -lt 100) { throw "Too few PDF vector operations. $($original.Count)" }
foreach ($file in $unknown,$saved) {
    if (($original -join '|') -cne ((Get-VectorPaths "$file.pdf") -join '|')) { throw 'PDF paths differ.' }
}
Write-Host "PASS Word /a, 6 missing OLE classes, WMFs, F9, 2 references, save/reopen, $($original.Count) PDF path operations."
