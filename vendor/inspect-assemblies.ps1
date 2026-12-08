# Developer verification only. Uses Windows PowerShell reflection-only metadata loading.
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2.0
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$paths = @(
    'vendor/lib/DocumentFormat.OpenXml.2.20.0/net46/DocumentFormat.OpenXml.dll',
    'vendor/lib/ExcelDataReader.3.6.0/net45/ExcelDataReader.dll',
    'vendor/lib/NPOI.2.4.1/net45/NPOI.dll',
    'vendor/lib/SharpZipLib.1.3.3/net45/ICSharpCode.SharpZipLib.dll'
)
$evidence = @()
foreach ($path in $paths) {
    $full = Join-Path $root $path
    $a = [Reflection.Assembly]::ReflectionOnlyLoadFrom($full)
    $target = $null
    foreach ($attribute in $a.GetCustomAttributesData()) {
        if ($attribute.AttributeType.FullName -eq 'System.Runtime.Versioning.TargetFrameworkAttribute') { $target = $attribute.ConstructorArguments[0].Value }
    }
    $fileVersion = [Diagnostics.FileVersionInfo]::GetVersionInfo($full)
    $stream = [IO.File]::OpenRead($full); $algorithm = [Security.Cryptography.SHA256]::Create()
    try { $sha256 = [BitConverter]::ToString($algorithm.ComputeHash($stream)).Replace('-','').ToLowerInvariant() }
    finally { $stream.Dispose(); $algorithm.Dispose() }
    $evidence += New-Object PSObject -Property @{
        Path = $path; Identity = $a.FullName; ImageRuntimeVersion = $a.ImageRuntimeVersion
        TargetFramework = $target; FileVersion = $fileVersion.FileVersion; ProductVersion = $fileVersion.ProductVersion
        SHA256 = $sha256; References = @($a.GetReferencedAssemblies() | ForEach-Object { $_.FullName })
    }
}
$json = ConvertTo-Json -InputObject $evidence -Depth 6
[IO.File]::WriteAllText((Join-Path $root 'vendor/assembly-evidence.json'), $json + [Environment]::NewLine, (New-Object Text.UTF8Encoding($false)))
$evidence | Select-Object Path,Identity,TargetFramework,SHA256 | Format-List
