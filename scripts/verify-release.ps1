#requires -version 2.0
# Verify a finished release only. Never installs runtimes or changes machine settings.
param([Parameter(Mandatory=$true)][string]$PackageRoot,
      [Parameter(Mandatory=$true)][string]$ExtractionRoot,
      [Parameter(Mandatory=$true)][string]$OriginalBuildRoot,
      [Parameter(Mandatory=$true)][string]$TestTemp,
      [string]$ExpectedVersion = '2.5.1.0',
      [string]$SourceFreezeRelative = 'records/v2-5-1-source-freeze.log',
      [string]$BuildFreezeRelative = 'records/v2-5-1-build-inputs.log')
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2.0
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
function Hash([string]$Path) {
 $stream = [IO.File]::OpenRead($Path); $algorithm = [Security.Cryptography.SHA256]::Create()
 try { return [BitConverter]::ToString($algorithm.ComputeHash($stream)).Replace('-','').ToLowerInvariant() }
 finally { $stream.Dispose(); $algorithm.Dispose() }
}
foreach($name in @('PackageRoot','ExtractionRoot','OriginalBuildRoot','TestTemp')) {
 $value = Get-Variable -Name $name -ValueOnly
 Set-Variable -Name $name -Value ([IO.Path]::GetFullPath($value))
}
if(Test-Path -LiteralPath $ExtractionRoot){throw 'Choose a new extraction directory; existing directories are never deleted.'}
$expected=@{}
foreach($line in [IO.File]::ReadAllLines((Join-Path $PackageRoot 'SHA256SUMS'))){
 if($line -notmatch '^([a-f0-9]{64})  (ExcelWorkbench-(x86|x64|source)[.]zip)$'){throw 'Invalid outer SHA256SUMS'}
 if($expected.ContainsKey($matches[3])){throw 'Duplicate outer manifest entry'}
 $expected[$matches[3]]=$matches[1]
}
if($expected.Count -ne 3){throw 'Outer manifest must identify three archives'}
New-Item -ItemType Directory -Path $ExtractionRoot | Out-Null
New-Item -ItemType Directory -Path $TestTemp -Force | Out-Null
$env:TEMP=$TestTemp; $env:TMP=$TestTemp
$report=Join-Path $PackageRoot 'final-verification.log'
function Note([string]$Text){$Text | Tee-Object -FilePath $report -Append}
Note ('FINAL DELIVERY CHECK '+(Get-Date -Format o))
Note ('OS='+[Environment]::OSVersion.VersionString+' CLR='+[Environment]::Version)
foreach($kind in @('x86','x64','source')){
 $zip=Join-Path $PackageRoot ('ExcelWorkbench-'+$kind+'.zip')
 if((Hash $zip) -ne $expected[$kind]){throw ('Outer SHA256 mismatch: '+$kind)}
 $archive=[IO.Compression.ZipFile]::OpenRead($zip)
 try {
  # A complete hash manifest alone does not prove that required deliverables were included.
  foreach($name in @('README.md','docs/install-and-target-verification.md','samples/README.md','samples/sample-A.xlsx','samples/sample-B.xlsx','vendor/runtime/NDP46-KB3045557-x86-x64-AllOS-ENU.exe','vendor/runtime/authenticode-evidence.json','vendor/assembly-evidence.json','SHA256SUMS',$SourceFreezeRelative,$BuildFreezeRelative)){
   if($null -eq $archive.GetEntry($name)){throw ('Missing required archive path: '+$kind+'/'+$name)}
  }
  foreach($entry in $archive.Entries){
   $name=$entry.FullName
   if($name -match '(^/|\\|(^|/)[.][.](/|$)|:|^records/ui/|^tests/IOPrivateTemp/|[.]pdb$)'){throw ('Unsafe archive entry: '+$name)}
   if($name.StartsWith('records/') -and $name -notmatch '^records/(v2-[A-Za-z0-9-]+[.]log|test-host[.]json)$'){throw ('Unexpected record: '+$name)}
   if($name.StartsWith('samples/') -and $name -notmatch '^samples/(README[.]md|sample-[AB][.]xlsx)$'){throw ('Unexpected sample: '+$name)}
   if($name.StartsWith('tests/') -and $name -notmatch '^tests/[^/]+[.]cs$'){throw ('Unexpected local test artifact: '+$name)}
   if($kind -eq 'source' -and $name -match '[.](exe|dll|pdb|rsp)$' -and -not $name.StartsWith('vendor/')){throw ('Unexpected compiled source artifact: '+$name)}
  }
 } finally {$archive.Dispose()}
 $target=Join-Path $ExtractionRoot $kind
 [IO.Compression.ZipFile]::ExtractToDirectory($zip,$target)
 $checked=0; $listed=@{}
 foreach($line in [IO.File]::ReadAllLines((Join-Path $target 'SHA256SUMS'))){
  if($line -notmatch '^([a-f0-9]{64})  (.+)$'){throw 'Invalid internal manifest line'}
  $digest=$matches[1]; $relative=$matches[2]
  if($listed.ContainsKey($relative)){throw ('Duplicate manifest file: '+$relative)}
  $listed[$relative]=$true
  if((Hash (Join-Path $target $relative)) -ne $digest){throw ('Extracted hash mismatch: '+$relative)}
  $checked++
 }
 $actualFiles=@(Get-ChildItem -LiteralPath $target -Recurse | Where-Object {-not $_.PSIsContainer})
 if($actualFiles.Count -ne $checked+1){throw 'Unlisted extracted files'}
 Note ('ARCHIVE '+$kind+' outerSHA256='+$expected[$kind]+' extractedFilesVerified='+$checked+' exclusions=PASS')
 if($kind -ne 'source'){
  foreach($name in @('ExcelWorkbench.exe','ExcelWorkbench.exe.config','ExcelDataReader.dll','DocumentFormat.OpenXml.dll','NPOI.dll','ICSharpCode.SharpZipLib.dll','ExcelWorkbench.Tests.exe','ExcelWorkbench.Tests.exe.config')){
   if((Hash (Join-Path $target $name)) -ne (Hash (Join-Path (Join-Path $OriginalBuildRoot $kind) $name))){throw ('Build identity mismatch: '+$kind+'/'+$name)}
  }
  Note ('BUILD_IDENTITY '+$kind+' PASS')
  $version=[Diagnostics.FileVersionInfo]::GetVersionInfo((Join-Path $target 'ExcelWorkbench.exe')).FileVersion
  if($version -ne $ExpectedVersion){throw ('Incorrect product version: '+$version+' expected '+$ExpectedVersion)}
  Note ('FILE_VERSION '+$kind+' '+$version)
  & (Join-Path $target 'ExcelWorkbench.exe') --version 2>&1 | Tee-Object -FilePath (Join-Path $PackageRoot ('extracted-'+$kind+'-version.log'))
  if($LASTEXITCODE -ne 0){throw ('Extracted app version startup failed: '+$kind)}
  & (Join-Path $target 'ExcelWorkbench.Tests.exe') 2>&1 | Tee-Object -FilePath (Join-Path $PackageRoot ('extracted-'+$kind+'-tests.log'))
  if($LASTEXITCODE -ne 0){throw ('Extracted core tests failed: '+$kind)}
  & (Join-Path $target 'ExcelWorkbench.Tests.exe') SimpleUIWorkflowTests SimpleHeaderUIWorkflowTests SimpleDataUIWorkflowTests SimpleUsabilityUIWorkflowTests SimpleFillUIWorkflowTests 2>&1 | Tee-Object -FilePath (Join-Path $PackageRoot ('extracted-'+$kind+'-ui.log'))
  if($LASTEXITCODE -ne 0){throw ('Extracted UI tests failed: '+$kind)}
  Note ('EXTRACTED_TESTS '+$kind+' defaultCore=PASS ui=PASS headerUI=PASS dataUI=PASS usabilityUI=PASS fillUI=PASS')
 }
}
$source=Join-Path $ExtractionRoot 'source'
$sourceFiles=0; $frozen=@{}
if($SourceFreezeRelative -notmatch '^records/v2-[A-Za-z0-9-]+[.]log$'){throw 'Invalid source freeze path'}
foreach($line in [IO.File]::ReadAllLines((Join-Path $source $SourceFreezeRelative))){
 if([String]::IsNullOrWhiteSpace($line) -or $line.StartsWith('#')){continue}
 if($line -notmatch '^([a-f0-9]{64})  ((src|tests)/[^/]+)$'){throw 'Invalid source freeze record'}
 $relative=$matches[2]; $digest=$matches[1]
 if($frozen.ContainsKey($relative)){throw ('Duplicate source freeze path: '+$relative)}
 $frozen[$relative]=$true
 if((Hash (Join-Path $source $relative)) -ne $digest){throw ('Source freeze mismatch: '+$relative)}
 $sourceFiles++
}
$inputs=@(Get-ChildItem -LiteralPath (Join-Path $source 'src'),(Join-Path $source 'tests') -Recurse | Where-Object {-not $_.PSIsContainer -and $_.Extension -match '^([.]cs|[.]config|[.]manifest)$'})
if($sourceFiles -ne $inputs.Count -or $sourceFiles -lt 40){throw 'Incomplete application and test freeze record'}
foreach($inputFile in $inputs){
 $relative=$inputFile.FullName.Substring($source.Length+1).Replace('\','/')
 if(-not $frozen.ContainsKey($relative)){throw ('Unfrozen source input: '+$relative)}
}
Note ('SOURCE_FREEZE '+$sourceFiles+' files=PASS')
# Freeze every shipped script/vendor input separately from mutable reports and logs.
if($BuildFreezeRelative -notmatch '^records/v2-[A-Za-z0-9-]+[.]log$'){throw 'Invalid build freeze path'}
$buildFrozen=@{}
foreach($line in [IO.File]::ReadAllLines((Join-Path $source $BuildFreezeRelative))){
 if([String]::IsNullOrWhiteSpace($line) -or $line.StartsWith('#')){continue}
 if($line -notmatch '^([a-f0-9]{64})  ((scripts|vendor)/[^:]+)$'){throw 'Invalid build input freeze record'}
 $relative=$matches[2]; $digest=$matches[1]
 if($relative -match '(^|/)[.][.](/|$)|\\' -or $buildFrozen.ContainsKey($relative)){throw ('Unsafe or duplicate build input: '+$relative)}
 $buildFrozen[$relative]=$true
 if((Hash (Join-Path $source $relative)) -ne $digest){throw ('Build input freeze mismatch: '+$relative)}
}
$buildInputs=@(Get-ChildItem -LiteralPath (Join-Path $source 'scripts'),(Join-Path $source 'vendor') -Recurse | Where-Object {-not $_.PSIsContainer})
if($buildFrozen.Count -ne $buildInputs.Count -or $buildFrozen.Count -eq 0){throw 'Incomplete build input freeze record'}
foreach($inputFile in $buildInputs){
 $relative=$inputFile.FullName.Substring($source.Length+1).Replace('\','/')
 if(-not $buildFrozen.ContainsKey($relative)){throw ('Unfrozen build input: '+$relative)}
}
Note ('BUILD_INPUT_FREEZE '+$buildFrozen.Count+' scriptsAndVendorFiles=PASS')
& powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $source 'scripts/build.ps1') -Compiler Framework -OutputRoot (Join-Path $ExtractionRoot 'rebuilt') 2>&1 | Tee-Object -FilePath (Join-Path $PackageRoot 'source-rebuild.log')
if($LASTEXITCODE -ne 0){throw 'Source archive offline rebuild failed'}
foreach($kind in @('x86','x64')){
 $rebuilt=Join-Path (Join-Path $ExtractionRoot 'rebuilt') $kind
 foreach($name in @('ExcelWorkbench.exe.config','ExcelWorkbench.Tests.exe.config','ExcelDataReader.dll','DocumentFormat.OpenXml.dll','NPOI.dll','ICSharpCode.SharpZipLib.dll')){
  if((Hash (Join-Path $rebuilt $name)) -ne (Hash (Join-Path (Join-Path $ExtractionRoot $kind) $name))){throw ('Rebuilt payload identity mismatch: '+$kind+'/'+$name)}
 }
 if([Diagnostics.FileVersionInfo]::GetVersionInfo((Join-Path $rebuilt 'ExcelWorkbench.exe')).FileVersion -ne $ExpectedVersion){throw ('Rebuilt product version mismatch: '+$kind)}
 Note ('REBUILT_PAYLOAD '+$kind+' configsAndDependencies=PASS version=PASS executableByteIdentity=NOT_CLAIMED')
 & (Join-Path (Join-Path (Join-Path $ExtractionRoot 'rebuilt') $kind) 'ExcelWorkbench.Tests.exe') 2>&1 | Tee-Object -FilePath (Join-Path $PackageRoot ('rebuilt-'+$kind+'-tests.log'))
 if($LASTEXITCODE -ne 0){throw ('Rebuilt tests failed: '+$kind)}
 & (Join-Path (Join-Path (Join-Path $ExtractionRoot 'rebuilt') $kind) 'ExcelWorkbench.Tests.exe') SimpleUIWorkflowTests SimpleHeaderUIWorkflowTests SimpleDataUIWorkflowTests SimpleUsabilityUIWorkflowTests SimpleFillUIWorkflowTests 2>&1 | Tee-Object -FilePath (Join-Path $PackageRoot ('rebuilt-'+$kind+'-ui.log'))
 if($LASTEXITCODE -ne 0){throw ('Rebuilt UI tests failed: '+$kind)}
}
Note 'SOURCE_REBUILD x86=PASS x64=PASS rebuiltAllDefaultCoreSuites=PASS rebuiltFiveSTASuites=PASS'
Note 'TARGET_STATUS WindowsServer2008SP2=NOT_TESTED .NET46RuntimeInstallation=NOT_TESTED targetNativeVisualDPI=NOT_TESTED'
Note 'FINAL DELIVERY CHECK PASS'
