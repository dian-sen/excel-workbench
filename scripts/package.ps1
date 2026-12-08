#requires -version 2.0
<# Offline packaging only. Never downloads, restores, installs, or changes host settings. #>
[CmdletBinding()]
param(
    [ValidateSet('x86','x64')][string[]]$Platforms = @('x86','x64'),
    [ValidateSet('Auto','Framework','Roslyn')][string]$Compiler = 'Auto',
    [switch]$SkipBuild,
    [switch]$SkipTests,
    [switch]$ValidateOnly,
    [string]$BuildRoot,
    [string]$OutputRoot
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2.0
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$rootPrefix = $root.TrimEnd([char[]]@('\','/')) + [IO.Path]::DirectorySeparatorChar
if (-not $BuildRoot) { $BuildRoot = Join-Path $root 'artifacts' }
if (-not $OutputRoot) { $OutputRoot = Join-Path $root 'dist' }
if (-not [IO.Path]::IsPathRooted($BuildRoot)) { $BuildRoot = Join-Path $root $BuildRoot }
if (-not [IO.Path]::IsPathRooted($OutputRoot)) { $OutputRoot = Join-Path $root $OutputRoot }
$BuildRoot = [IO.Path]::GetFullPath($BuildRoot)
$OutputRoot = [IO.Path]::GetFullPath($OutputRoot)
function Get-Sha256([string]$Path) {
    $stream = [IO.File]::OpenRead($Path)
    $algorithm = [Security.Cryptography.SHA256]::Create()
    try { return [BitConverter]::ToString($algorithm.ComputeHash($stream)).Replace('-','').ToLowerInvariant() }
    finally { $stream.Close(); $algorithm.Dispose() }
}
function Assert-File([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw ('Required package file is missing: ' + $Path) }
}
$pinFile = Join-Path $root 'vendor/SHA256SUMS'
Assert-File $pinFile
$pins = @{}
foreach ($line in [IO.File]::ReadAllLines($pinFile)) {
    if ($line -match '^([a-fA-F0-9]{64})  (.+)$') {
        $relative = $matches[2].Replace('\','/')
        if (-not $relative.StartsWith('vendor/') -or $relative.Contains('../') -or [IO.Path]::IsPathRooted($relative)) { throw ('Invalid vendor manifest path: ' + $relative) }
        $pins[$relative] = $matches[1].ToLowerInvariant()
        $full = Join-Path $root $relative
        Assert-File $full
        if ((Get-Sha256 $full) -ne $pins[$relative]) { throw ('SHA256 mismatch: ' + $relative) }
    }
}
$requiredVendor = @(
    'vendor/licenses/DocumentFormat.OpenXml.2.20.0-LICENSE.txt',
    'vendor/licenses/ExcelDataReader.3.6.0-LICENSE.txt',
    'vendor/licenses/NPOI.2.4.1-LICENSE.txt',
    'vendor/licenses/NPOI.2.4.1-LICENSE.txt.source.json',
    'vendor/licenses/SharpZipLib.1.3.3-LICENSE.txt',
    'vendor/licenses/SharpZipLib.1.3.3-LICENSE.txt.source.json',
    'vendor/packages/npoi.2.4.1.nupkg',
    'vendor/packages/npoi.2.4.1.nupkg.download.json',
    'vendor/packages/NPOI.nuspec',
    'vendor/packages/sharpziplib.1.3.3.nupkg',
    'vendor/packages/sharpziplib.1.3.3.nupkg.download.json',
    'vendor/packages/SharpZipLib.nuspec',
    'vendor/lib/NPOI.2.4.1/net45/NPOI.dll',
    'vendor/lib/SharpZipLib.1.3.3/net45/ICSharpCode.SharpZipLib.dll',
    'vendor/licenses/Microsoft.NETFramework.ReferenceAssemblies.net46-LICENSE.txt',
    'vendor/runtime/NDP46-KB3045557-x86-x64-AllOS-ENU.exe',
    'vendor/runtime/authenticode-evidence.json',
    'vendor/assembly-evidence.json'
)
foreach ($relative in $requiredVendor) {
    if (-not $pins.ContainsKey($relative)) { throw ('Required asset missing from vendor/SHA256SUMS: ' + $relative) }
}
$runtimeRelative = 'vendor/runtime/NDP46-KB3045557-x86-x64-AllOS-ENU.exe'
if ($pins[$runtimeRelative] -ne 'b21d33135e67e3486b154b11f7961d8e1cfd7a603267fb60febb4a6feab5cf87') { throw 'Unexpected .NET Framework 4.6 installer hash.' }
if ($ValidateOnly) {
    & (Join-Path $root 'scripts/build.ps1') -Platforms $Platforms -Compiler $Compiler -SkipTests:$SkipTests -ValidateOnly
    Write-Output ('Packaging inputs validated; ' + $pins.Count + ' vendor files checked. No build or archive writes performed.')
    return
}
if (-not $SkipBuild) {
    & (Join-Path $root 'scripts/build.ps1') -Platforms $Platforms -Compiler $Compiler -SkipTests:$SkipTests -OutputRoot $BuildRoot
}
# ZipArchive is in the installed .NET Framework 4.5+ runtime; no external ZIP program is needed.
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
function Add-Mapping($Map, [string]$Source, [string]$Entry) {
    Assert-File $Source
    $normalized = $Entry.Replace('\','/')
    if ($normalized.StartsWith('/') -or $normalized.Contains('../')) { throw ('Unsafe archive entry: ' + $Entry) }
    if ($Map.ContainsKey($normalized)) { throw ('Duplicate archive entry: ' + $normalized) }
    $Map[$normalized] = $Source
}
function Add-Tree($Map, [string]$Relative) {
    $directory = Join-Path $root $Relative
    if (-not (Test-Path -LiteralPath $directory -PathType Container)) { return }
    foreach ($file in @(Get-ChildItem -LiteralPath $directory -Recurse | Where-Object { -not $_.PSIsContainer } | Sort-Object FullName)) {
        # A mapped drive root already ends in a separator. Strip exactly one validated prefix.
        if (-not $file.FullName.StartsWith($rootPrefix, [StringComparison]::OrdinalIgnoreCase)) { throw ('Source outside package root: ' + $file.FullName) }
        $relativeFile = $file.FullName.Substring($rootPrefix.Length).Replace('\','/')
        # Ship only current v2 evidence; preserve legacy/local logs in the development checkout.
        if ($Relative -eq 'records' -and $relativeFile -notmatch '^records/(v2-[A-Za-z0-9-]+\.log|test-host\.json)$') { continue }
        # Only the current two-entry UI examples belong in release archives.
        if ($Relative -eq 'samples' -and $relativeFile -notmatch '^samples/(README[.]md|sample-[AB][.]xlsx)$') { continue }
        # Never distribute local GUI workbooks or rules that can contain private data and absolute paths.
        if ($relativeFile -match '^(records/ui|tests/IOPrivateTemp)(/|$)' -or $relativeFile -match '(^|/)(bin|obj|temp|tmp|benchmark-inputs|benchmark-exports|benchmarkinputs|benchmarkexports)(/|$)' -or $relativeFile.EndsWith('.part') -or $relativeFile.EndsWith('.pyc') -or $relativeFile.Contains('/__pycache__/')) { continue }
        # Test fixtures are generated at runtime; only root C# test sources are distributable.
        if ($Relative -eq 'tests' -and $relativeFile -notmatch '^tests/[^/]+[.]cs$') { continue }
        Add-Mapping $Map $file.FullName $relativeFile
    }
}
function Add-RootDocuments($Map) {
    foreach ($file in @(Get-ChildItem -LiteralPath $root | Where-Object { -not $_.PSIsContainer })) {
        if ($file.Name -like 'UI-*') { continue }
        if (@('.md','.txt','.sln','.csproj') -contains $file.Extension.ToLowerInvariant()) { Add-Mapping $Map $file.FullName $file.Name }
    }
}
function Get-ArchiveHashes($Map) {
    $hashes = @{}
    foreach ($entry in @($Map.Keys | Sort-Object)) { $hashes[$entry] = Get-Sha256 $Map[$entry] }
    return $hashes
}
function Get-ArchiveManifest($Hashes) {
    $lines = @()
    foreach ($entry in @($Hashes.Keys | Sort-Object)) { $lines += $Hashes[$entry] + '  ' + $entry }
    return [string]::Join("`n", [string[]]$lines) + "`n"
}
function Test-Archive([string]$Path, $FrozenHashes, [string]$Manifest) {
    $readZip = [IO.Compression.ZipFile]::OpenRead($Path)
    $seen = @{}
    $manifestSeen = $false
    try {
        foreach ($entry in $readZip.Entries) {
            if ($seen.ContainsKey($entry.FullName)) { throw ('Duplicate ZIP entry: ' + $entry.FullName) }
            $seen[$entry.FullName] = $true
            if ($entry.FullName -ceq 'SHA256SUMS') {
                $strictUtf8 = New-Object -TypeName Text.UTF8Encoding -ArgumentList @($false, $true)
                $reader = New-Object -TypeName IO.StreamReader -ArgumentList @($entry.Open(), $strictUtf8)
                try { $storedManifest = $reader.ReadToEnd() } finally { $reader.Dispose() }
                if ($storedManifest -cne $Manifest) { throw ('ZIP manifest mismatch: ' + $Path) }
                $manifestSeen = $true
                continue
            }
            if (-not $FrozenHashes.ContainsKey($entry.FullName)) { throw ('Unexpected ZIP entry: ' + $entry.FullName) }
            $entryStream = $entry.Open(); $algorithm = [Security.Cryptography.SHA256]::Create()
            try { $actual = [BitConverter]::ToString($algorithm.ComputeHash($entryStream)).Replace('-','').ToLowerInvariant() } finally { $entryStream.Dispose(); $algorithm.Dispose() }
            if ($actual -ne $FrozenHashes[$entry.FullName]) { throw ('ZIP verification failed against frozen SHA256: ' + $entry.FullName) }
        }
        if (-not $manifestSeen) { throw ('Missing ZIP manifest: ' + $Path) }
        if ($readZip.Entries.Count -ne ($FrozenHashes.Count + 1)) { throw ('ZIP entry count mismatch: ' + $Path) }
    } finally { $readZip.Dispose() }
}
function Write-Archive([string]$Name, $Map) {
    if ($Map.Count -eq 0) { throw ('Empty archive: ' + $Name) }
    $destination = Join-Path $OutputRoot $Name
    if (Test-Path -LiteralPath $destination) { throw ('Archive already exists; choose a fresh -OutputRoot: ' + $destination) }
    # Freeze once before copying: concurrent source changes must fail verification, not alter the expected hashes.
    $frozenHashes = Get-ArchiveHashes $Map
    $manifest = Get-ArchiveManifest $frozenHashes
    $stream = [IO.File]::Open($destination, [IO.FileMode]::CreateNew, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
    $zip = New-Object -TypeName IO.Compression.ZipArchive -ArgumentList @($stream, [IO.Compression.ZipArchiveMode]::Create, $false)
    try {
        foreach ($entry in @($Map.Keys | Sort-Object)) {
            $null = [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $Map[$entry], $entry, [IO.Compression.CompressionLevel]::Optimal)
        }
        $manifestEntry = $zip.CreateEntry('SHA256SUMS', [IO.Compression.CompressionLevel]::Optimal)
        $utf8NoBom = New-Object -TypeName Text.UTF8Encoding -ArgumentList @($false)
        $writer = New-Object -TypeName IO.StreamWriter -ArgumentList @($manifestEntry.Open(), $utf8NoBom)
        try { $writer.Write($manifest) } finally { $writer.Dispose() }
    } finally { $zip.Dispose(); $stream.Dispose() }
    # Verify decompressed payload and the stored manifest against the same frozen snapshot.
    Test-Archive $destination $frozenHashes $manifest
    Write-Host ('Verified ' + $Name + ': ' + $Map.Count + ' files; SHA256 ' + (Get-Sha256 $destination))
    return $destination
}
$runtimeLibraries = @{
    'DocumentFormat.OpenXml.dll' = 'vendor/lib/DocumentFormat.OpenXml.2.20.0/net46/DocumentFormat.OpenXml.dll'
    'ExcelDataReader.dll' = 'vendor/lib/ExcelDataReader.3.6.0/net45/ExcelDataReader.dll'
    'NPOI.dll' = 'vendor/lib/NPOI.2.4.1/net45/NPOI.dll'
    'ICSharpCode.SharpZipLib.dll' = 'vendor/lib/SharpZipLib.1.3.3/net45/ICSharpCode.SharpZipLib.dll'
}
$requiredAppNames = @('ExcelWorkbench.exe','ExcelWorkbench.exe.config') + @($runtimeLibraries.Keys | Sort-Object)
# Debug symbols can embed developer source paths; users can rebuild them from the source archive.
$optionalAppNames = @()
if (-not $SkipTests) {
    $requiredAppNames += @('ExcelWorkbench.Tests.exe','ExcelWorkbench.Tests.exe.config')
    # Do not distribute test PDBs with developer source paths.
}
foreach ($platform in $Platforms) {
    $appDir = Join-Path $BuildRoot $platform
    foreach ($name in $requiredAppNames) { Assert-File (Join-Path $appDir $name) }
    foreach ($name in $runtimeLibraries.Keys) {
        $relative = $runtimeLibraries[$name]
        if (-not $pins.ContainsKey($relative) -or (Get-Sha256 (Join-Path $appDir $name)) -ne $pins[$relative]) { throw ('Built runtime DLL does not match pinned vendor asset: ' + $platform + '/' + $name) }
    }
}
if (-not (Test-Path -LiteralPath $OutputRoot)) { New-Item -ItemType Directory -Path $OutputRoot -Force | Out-Null }
$archivePaths = @()
foreach ($platform in $Platforms) {
    $map = @{}
    $appDir = Join-Path $BuildRoot $platform
    foreach ($name in $requiredAppNames) { Add-Mapping $map (Join-Path $appDir $name) $name }
    foreach ($name in $optionalAppNames) {
        $filePath = Join-Path $appDir $name
        if (Test-Path -LiteralPath $filePath -PathType Leaf) { Add-Mapping $map $filePath $name }
    }
    Add-RootDocuments $map
    foreach ($relative in @('docs','samples','records','vendor/licenses','vendor/runtime')) { Add-Tree $map $relative }
    Add-Mapping $map (Join-Path $root 'vendor/assembly-evidence.json') 'vendor/assembly-evidence.json'
    $archivePaths += Write-Archive ('ExcelWorkbench-' + $platform + '.zip') $map
}
$sourceMap = @{}
Add-RootDocuments $sourceMap
foreach ($relative in @('src','tests','scripts','docs','samples','records','vendor')) { Add-Tree $sourceMap $relative }
$archivePaths += Write-Archive 'ExcelWorkbench-source.zip' $sourceMap
$checksums = @()
foreach ($path in $archivePaths) {
    Assert-File $path
    $checksums += (Get-Sha256 $path) + '  ' + [IO.Path]::GetFileName($path)
}
$utf8NoBom = New-Object -TypeName Text.UTF8Encoding -ArgumentList @($false)
[IO.File]::WriteAllLines((Join-Path $OutputRoot 'SHA256SUMS'), [string[]]$checksums, $utf8NoBom)
Write-Output ('Offline packages complete: ' + $OutputRoot)
