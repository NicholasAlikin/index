# Run in a 64-bit PowerShell session with Word closed. Registration is per-user.
param([switch] $Remove)
$ErrorActionPreference = 'Stop'
if (![Environment]::Is64BitProcess) { throw 'Use 64-bit PowerShell.' }
$session = (Get-Process -Id $PID).SessionId
if (Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object SessionId -eq $session) {
    throw 'Close Word before installing or uninstalling the index tab.'
}
$progId = 'Index.WordAddin'
$guid = '{F1BF13B0-A688-45D6-87C1-706FBEF4D22A}'
$clsid = "Software\Classes\CLSID\$guid"
$prog = "Software\Classes\$progId"
$addin = "Software\Microsoft\Office\Word\Addins\$progId"
$library = Join-Path $PSScriptRoot 'bin\Index.Word.dll'
$editor = Join-Path $PSScriptRoot 'bin\index.exe'
$uri = ([uri]$library).AbsoluteUri
$hkcu = [Microsoft.Win32.Registry]::CurrentUser
function Set-IndexKey([string]$Path, [hashtable]$Values) {
    $key = $hkcu.CreateSubKey($Path)
    try { foreach ($entry in $Values.GetEnumerator()) { $key.SetValue($entry.Key, $entry.Value) } }
    finally { $key.Dispose() }
}

if ($Remove) {
    $server = $hkcu.OpenSubKey("$clsid\InprocServer32")
    if (!$server) { throw 'The index tab is not registered.' }
    try {
        if ($server.GetValue('CodeBase') -ne $uri -or $server.GetValue('Class') -ne 'IndexWord.Addin') {
            throw 'The registration belongs to another copy.'
        }
    } finally { $server.Dispose() }
    foreach ($path in $addin, $prog, $clsid) { $hkcu.DeleteSubKeyTree($path, $false) }
    Write-Host 'Removed the index tab. Equation OLE registration was left intact.'
    return
}

if (!(Test-Path -LiteralPath $editor) -or !(Test-Path -LiteralPath $library)) {
    throw 'Build the Release configuration or copy bin\index.exe and bin\Index.Word.dll first.'
}
$assembly = [Reflection.AssemblyName]::GetAssemblyName($library)
if ($assembly.Name -ne 'Index.Word') { throw 'Unexpected add-in assembly.' }
$process = Start-Process -FilePath $editor -ArgumentList '-RegServer' -WindowStyle Hidden -PassThru -Wait
if ($process.ExitCode) { throw 'Could not register the index equation editor.' }
Set-IndexKey $prog @{ '' = 'index Word add-in' }
Set-IndexKey "$prog\CLSID" @{ '' = $guid }
Set-IndexKey $clsid @{ '' = 'index Word add-in' }
Set-IndexKey "$clsid\ProgID" @{ '' = $progId }
Set-IndexKey "$clsid\InprocServer32" @{
    '' = 'mscoree.dll'
    ThreadingModel = 'Both'
    Class = 'IndexWord.Addin'
    Assembly = $assembly.FullName
    RuntimeVersion = 'v4.0.30319'
    CodeBase = $uri
}
Set-IndexKey $addin @{
    FriendlyName = 'index'
    Description = 'index — формулы, нумерация и ссылки'
    LoadBehavior = 3
}
Write-Host "Registered $library. Open Word to use the index tab."
