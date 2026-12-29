# Verify the package and registry operations under a unique temporary key, without starting Word.
$ErrorActionPreference = 'Stop'
if (![Environment]::Is64BitProcess) { throw 'Use 64-bit PowerShell.' }
$bin = (Resolve-Path "$PSScriptRoot\..\bin").Path
$zip = [IO.Compression.ZipFile]::OpenRead("$bin\index-word-x64.zip")
try {
    $expected = 'index.exe','Index.Word.dll','Index.WordSetup.exe','Index.WordSetup.md','INSTALL.txt'
    if (Compare-Object $expected $zip.Entries.FullName) { throw 'Unexpected ZIP contents.' }
    foreach ($entry in $zip.Entries) {
        $path = if ($entry.Name -eq 'INSTALL.txt') { "$PSScriptRoot\..\documentation\INSTALL.txt" } else { "$bin\$($entry.Name)" }
        $stream = $entry.Open()
        try {
            if ((Get-FileHash -InputStream $stream).Hash -ne (Get-FileHash -LiteralPath $path).Hash) {
                throw "ZIP mismatch for $path"
            }
        } finally { $stream.Dispose() }
    }
} finally { $zip.Dispose() }

# Use a private copy without the Word DLL, so installation cannot register it.
$folder = [IO.Directory]::CreateDirectory("$bin\..\build\Profiles-$([guid]::NewGuid())").FullName
Copy-Item -LiteralPath "$bin\index.exe","$bin\Index.WordSetup.exe" -Destination $folder
$attempt = Start-Process "$folder\Index.WordSetup.exe" -ArgumentList '-Install' -WindowStyle Hidden -Wait -PassThru
if ($attempt.ExitCode -ne 1) { throw 'Expected setup to require the DLL.' }
foreach ($points in 10,12,14) {
    $file = "$folder\Preferences\Times+Symbol+Tensor $points.eqp"
    if (!(Select-String -LiteralPath $file -Pattern "^Full=$points pt$")) { throw "Missing $points pt profile." }
}
Add-Content -LiteralPath $file -Value '; user change'
$hash = (Get-FileHash -LiteralPath $file).Hash
$again = Start-Process "$folder\index.exe" -ArgumentList '-preferences' -WindowStyle Hidden -Wait -PassThru
if ($again.ExitCode -or $hash -ne (Get-FileHash -LiteralPath $file).Hash) { throw 'Profile overwritten.' }
Write-Host 'PASS: setup generates profiles, editor preserves existing files.'

$setup = [Reflection.Assembly]::LoadFrom("$bin\Index.WordSetup.exe").GetType('IndexWord.WordSetup', $true)
$flags = [Reflection.BindingFlags]'Static,NonPublic'
$register = $setup.GetMethod('Register', $flags)
$remove = $setup.GetMethod('Remove', $flags)
$dll = [Reflection.Assembly]::LoadFrom("$bin\Index.Word.dll")
$addin = $dll.GetType('IndexWord.Addin', $true)
$prog = $addin.GetCustomAttributes([Runtime.InteropServices.ProgIdAttribute], $false)[0].Value
$clsid = $addin.GUID.ToString('B')
if ($prog -ne 'Index.WordAddin' -or $clsid -ne '{F1BF13B0-A688-45D6-87C1-706FBEF4D22A}') {
    throw 'The persistent Word add-in identity changed.'
}
$reader = [IO.StreamReader]::new($dll.GetManifestResourceStream('IndexWord.Ribbon.xml'))
try { [xml]$ribbon = $reader.ReadToEnd() } finally { $reader.Dispose() }
$tabs = @($ribbon.customUI.ribbon.tabs.tab)
if ($tabs.Count -ne 1 -or $tabs[0].id -ne 'IndexTab') { throw 'Expected one IndexTab.' }
$server = "Software\Classes\CLSID\$clsid\InprocServer32"
$office = "Software\Microsoft\Office\Word\Addins\$prog"
$library = 'C:\Test folder\Формулы\Index.Word.dll'
$other = 'D:\Another folder\Index.Word.dll'
$test = "Software\Index.WordSetup.Test.$([guid]::NewGuid().ToString('N'))"
$user = [Microsoft.Win32.Registry]::CurrentUser
$root = $user.CreateSubKey($test)
function Read-TestValue($path, $name) {
    $key = $root.OpenSubKey($path)
    if (!$key) { throw "Missing $path" }
    try { $key.GetValue($name) } finally { $key.Dispose() }
}
try {
    $assembly = $dll.FullName -replace 'Version=[^,]+','Version=0.0.0.1'
    foreach ($path in $other,$other,$library,$library) {
        $register.Invoke($null, @($root, $path, $assembly))
        $keys = $root.OpenSubKey('Software\Microsoft\Office\Word\Addins')
        try {
            if ($keys.SubKeyCount -ne 1 -or $keys.GetSubKeyNames()[0] -ne $prog) {
                throw 'Expected one Word add-in after upgrade or relocation.'
            }
        } finally { $keys.Dispose() }
        if ((Read-TestValue $server 'CodeBase') -ne ([uri]$path).AbsoluteUri -or
            (Read-TestValue $server 'Class') -ne $addin.FullName -or
            (Read-TestValue $server 'Assembly') -ne $assembly -or
            (Read-TestValue "Software\Classes\$prog\CLSID" '') -ne $clsid -or
            (Read-TestValue $office 'LoadBehavior') -isnot [int] -or
            (Read-TestValue $office 'LoadBehavior') -ne 3) { throw 'Registration mismatch.' }
        $assembly = $dll.FullName
    }
    try {
        $remove.Invoke($null, @($root, $other))
        throw 'Removal from the wrong folder succeeded.'
    } catch [System.Management.Automation.MethodInvocationException] {
        if ($_.Exception.GetBaseException() -isnot [InvalidOperationException]) { throw }
    }
    if ((Read-TestValue $office 'LoadBehavior') -ne 3) { throw 'Wrong folder changed the add-in.' }
    $remove.Invoke($null, @($root, $library))
    foreach ($key in $office, "Software\Classes\$prog", "Software\Classes\CLSID\$clsid") {
        if ($root.OpenSubKey($key)) { throw "Unexpected key after removal: $key" }
    }
} finally {
    $root.Dispose()
    $user.DeleteSubKeyTree($test)
}
Write-Host 'PASS: ZIP contents, registration, relocation, repeat install, owner check, removal.'
