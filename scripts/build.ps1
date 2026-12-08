#requires -version 2.0
<# Offline .NET Framework 4.6/C# 5 build. No restore, network, install, or host edits. #>
[CmdletBinding()]
param(
    [ValidateSet('x86','x64')][string[]]$Platforms = @('x86','x64'),
    [ValidateSet('Auto','Framework','Roslyn')][string]$Compiler = 'Auto',
    [switch]$SkipTests,
    [switch]$ValidateOnly,
    [string]$OutputRoot
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2.0
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
if (-not $OutputRoot) { $OutputRoot = Join-Path $root 'artifacts' }
if (-not [IO.Path]::IsPathRooted($OutputRoot)) { $OutputRoot = Join-Path $root $OutputRoot }
$OutputRoot = [IO.Path]::GetFullPath($OutputRoot)
function Get-Sha256([string]$Path) {
    $stream = [IO.File]::OpenRead($Path)
    $algorithm = [Security.Cryptography.SHA256]::Create()
    try { return [BitConverter]::ToString($algorithm.ComputeHash($stream)).Replace('-','').ToLowerInvariant() }
    finally { $stream.Close(); $algorithm.Dispose() }
}
function Assert-File([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw ('Required offline asset is missing: ' + $Path) }
}
$pinFile = Join-Path $root 'vendor/SHA256SUMS'
Assert-File $pinFile
$pins = @{}
foreach ($line in [IO.File]::ReadAllLines($pinFile)) {
    if ($line -match '^([a-fA-F0-9]{64})  (.+)$') { $pins[$matches[2].Replace('\','/')] = $matches[1].ToLowerInvariant() }
}
function Assert-Pinned([string]$RelativePath) {
    $normalized = $RelativePath.Replace('\','/')
    $full = Join-Path $root $RelativePath
    Assert-File $full
    if (-not $pins.ContainsKey($normalized)) { throw ('Asset is not pinned in vendor/SHA256SUMS: ' + $RelativePath) }
    if ((Get-Sha256 $full) -ne $pins[$normalized]) { throw ('SHA256 mismatch: ' + $RelativePath) }
    return $full
}
$referenceNames = @(
    'mscorlib','System','System.Core','System.Xml','System.Xml.Linq',
    'System.IO.Compression','System.IO.Compression.FileSystem','WindowsBase',
    'System.Numerics','System.Drawing','System.Windows.Forms','System.Web.Extensions',
    'System.Data','System.Configuration'
)
$references = @()
foreach ($name in $referenceNames) { $references += Assert-Pinned ('vendor/reference-assemblies/net46/' + $name + '.dll') }
$libraryPaths = @(
    'vendor/lib/DocumentFormat.OpenXml.2.20.0/net46/DocumentFormat.OpenXml.dll',
    'vendor/lib/ExcelDataReader.3.6.0/net45/ExcelDataReader.dll',
    'vendor/lib/NPOI.2.4.1/net45/NPOI.dll',
    'vendor/lib/SharpZipLib.1.3.3/net45/ICSharpCode.SharpZipLib.dll'
)
$libraries = @()
foreach ($library in $libraryPaths) { $libraries += Assert-Pinned $library }
$references += $libraries
$frameworkCompiler = Join-Path $env:WINDIR 'Microsoft.NET/Framework/v4.0.30319/csc.exe'
$compilerCommand = $null
$compilerPrefix = @()
$compilerDescription = ''
if (($Compiler -eq 'Auto' -or $Compiler -eq 'Framework') -and (Test-Path -LiteralPath $frameworkCompiler -PathType Leaf)) {
    $compilerCommand = $frameworkCompiler
    $compilerDescription = 'Framework C# compiler (language restricted to C# 5)'
} elseif ($Compiler -eq 'Framework') {
    throw ('Framework compiler not found: ' + $frameworkCompiler)
} else {
    $dotnetRoots = @()
    if ($env:DOTNET_ROOT) { $dotnetRoots += $env:DOTNET_ROOT }
    if ($env:ProgramFiles) { $dotnetRoots += Join-Path $env:ProgramFiles 'dotnet' }
    $dotnetCommand = Get-Command dotnet.exe -ErrorAction SilentlyContinue
    if ($dotnetCommand) { $dotnetRoots += Split-Path -Parent $dotnetCommand.Path }
    foreach ($dotnetRoot in $dotnetRoots) {
        $dotnet = Join-Path $dotnetRoot 'dotnet.exe'
        $sdkRoot = Join-Path $dotnetRoot 'sdk'
        if (-not (Test-Path -LiteralPath $dotnet -PathType Leaf) -or -not (Test-Path -LiteralPath $sdkRoot -PathType Container)) { continue }
        $sdks = @(Get-ChildItem -LiteralPath $sdkRoot | Where-Object { $_.PSIsContainer } | Sort-Object Name -Descending)
        foreach ($sdk in $sdks) {
            $roslyn = Join-Path $sdk.FullName 'Roslyn/bincore/csc.dll'
            if (Test-Path -LiteralPath $roslyn -PathType Leaf) {
                $compilerCommand = $dotnet
                $compilerPrefix = @($roslyn)
                $compilerDescription = 'SDK Roslyn: ' + $roslyn
                break
            }
        }
        if ($compilerCommand) { break }
    }
}
if (-not $compilerCommand) { throw 'No local C# compiler found. Supply a compiler separately; this offline script never installs one.' }
$sourceRoot = Join-Path $root 'src'
$sources = @(Get-ChildItem -Path $sourceRoot -Filter '*.cs' -Recurse | Where-Object { -not $_.PSIsContainer } | Sort-Object FullName | ForEach-Object { $_.FullName })
if ($sources.Count -eq 0) { throw ('No C# sources found under ' + $sourceRoot) }
$testRoot = Join-Path $root 'tests'
$testSources = @()
if (Test-Path -LiteralPath $testRoot -PathType Container) {
    $testSources = @(Get-ChildItem -Path $testRoot -Filter '*.cs' -Recurse | Where-Object { -not $_.PSIsContainer } | Sort-Object FullName | ForEach-Object { $_.FullName })
}
$allTestSources = @($sources) + @($testSources)
if (-not $SkipTests) {
    $hasRunner = $false
    foreach ($file in $allTestSources) { if ([IO.File]::ReadAllText($file) -match '\b(class|struct)\s+TestRunner\b') { $hasRunner = $true; break } }
    if (-not $hasRunner) { throw 'ExcelWorkbench.TestRunner was not found in src/ or tests/. Use -SkipTests until the test runner exists.' }
}
$config = Join-Path $sourceRoot 'App.config'
if (-not (Test-Path -LiteralPath $config -PathType Leaf)) { $config = Join-Path $root 'App.config' }
Assert-File $config
[xml]$configXml = [IO.File]::ReadAllText($config)
$runtime = $configXml.SelectSingleNode('/configuration/startup/supportedRuntime')
if (-not $runtime -or $runtime.GetAttribute('version') -ne 'v4.0' -or $runtime.GetAttribute('sku') -ne '.NETFramework,Version=v4.6') {
    throw 'App.config must declare supportedRuntime version=v4.0 sku=.NETFramework,Version=v4.6.'
}
# NPOI 2.4.1 references SharpZipLib 1.0.0.999; deploy the pinned net45 1.3.3.11 asset.
$bindingNs = New-Object Xml.XmlNamespaceManager($configXml.NameTable)
$bindingNs.AddNamespace('asm', 'urn:schemas-microsoft-com:asm.v1')
$zipBinding = $configXml.SelectSingleNode('/configuration/runtime/asm:assemblyBinding/asm:dependentAssembly[asm:assemblyIdentity/@name="ICSharpCode.SharpZipLib"]', $bindingNs)
if (-not $zipBinding) { throw 'App.config must include the pinned SharpZipLib binding redirect.' }
$zipIdentity = $zipBinding.SelectSingleNode('asm:assemblyIdentity', $bindingNs)
$zipRedirect = $zipBinding.SelectSingleNode('asm:bindingRedirect', $bindingNs)
if (-not $zipRedirect -or $zipIdentity.GetAttribute('publicKeyToken') -ne '1b03e6acf1164f73' -or $zipIdentity.GetAttribute('culture') -ne 'neutral' -or $zipRedirect.GetAttribute('oldVersion') -ne '0.0.0.0-1.3.3.11' -or $zipRedirect.GetAttribute('newVersion') -ne '1.3.3.11') {
    throw 'App.config must redirect ICSharpCode.SharpZipLib 0.0.0.0-1.3.3.11 to the pinned 1.3.3.11 assembly.'
}
$manifest = Join-Path $sourceRoot 'app.manifest'
if (-not (Test-Path -LiteralPath $manifest -PathType Leaf)) { $manifest = Join-Path $root 'app.manifest' }
Assert-File $manifest
Write-Output ('Compiler: ' + $compilerDescription)
Write-Output ('Reference profile: .NET Framework 4.6; ' + $references.Count + ' pinned references; /noconfig /nostdlib+')
Write-Output ('C# sources: ' + $sources.Count + '; architectures: ' + ($Platforms -join ', '))
if ($ValidateOnly) { Write-Output 'Validation passed. No compilation or output writes performed.'; return }
function Quote-Response([string]$Value) {
    if ($Value.IndexOf('"') -ge 0 -or $Value.IndexOf([char]10) -ge 0 -or $Value.IndexOf([char]13) -ge 0) { throw 'Invalid compiler response-file value.' }
    return '"' + $Value + '"'
}
function Compile-Application([string]$Platform, [string]$Name, [string]$EntryPoint, [string]$Target, [string[]]$CompileSources) {
    $destination = Join-Path $OutputRoot $Platform
    if (-not (Test-Path -LiteralPath $destination)) { New-Item -ItemType Directory -Path $destination -Force | Out-Null }
    $exe = Join-Path $destination ($Name + '.exe')
    $responsePath = Join-Path $destination ($Name + '.rsp')
    $arguments = @(
        '/nostdlib+','/nologo','/langversion:5','/optimize+',
        '/utf8output','/debug:pdbonly','/filealign:512',
        ('/target:' + $Target),('/platform:' + $Platform),('/main:' + $EntryPoint),
        ('/out:' + (Quote-Response $exe)),('/win32manifest:' + (Quote-Response $manifest))
    )
    foreach ($reference in $references) { $arguments += '/reference:' + (Quote-Response $reference) }
    foreach ($source in $CompileSources) { $arguments += Quote-Response $source }
    [IO.File]::WriteAllLines($responsePath, [string[]]$arguments, (New-Object Text.UTF8Encoding($true)))
    # /noconfig must be on the real command line; csc ignores it inside a response file.
    $compilerArguments = @($compilerPrefix) + @('/noconfig', ('@' + $responsePath))
    if ($compilerArguments.Count -lt 2 -or $compilerArguments[$compilerArguments.Count - 2] -ne '/noconfig' -or $compilerArguments[$compilerArguments.Count - 1] -ne ('@' + $responsePath)) {
        throw ('Compiler arguments malformed; expected /noconfig and @' + $responsePath)
    }
    Write-Output ('Compiler argument tail: ' + $compilerArguments[$compilerArguments.Count - 2] + ' | ' + $compilerArguments[$compilerArguments.Count - 1])
    Write-Output ('Compiling ' + $Name + ' (' + $Platform + ')')
    & $compilerCommand @compilerArguments
    if ($LASTEXITCODE -ne 0) { throw ('C# compiler failed for ' + $Name + ' (' + $Platform + '), exit ' + $LASTEXITCODE) }
    Assert-File $exe
    Copy-Item -LiteralPath $config -Destination ($exe + '.config') -Force
    foreach ($library in $libraries) { Copy-Item -LiteralPath $library -Destination $destination -Force }
}
foreach ($platform in $Platforms) {
    Compile-Application $platform 'ExcelWorkbench' 'ExcelWorkbench.Program' 'winexe' $sources
    if (-not $SkipTests) { Compile-Application $platform 'ExcelWorkbench.Tests' 'ExcelWorkbench.TestRunner' 'exe' $allTestSources }
}
Write-Output ('Build complete: ' + $OutputRoot)
