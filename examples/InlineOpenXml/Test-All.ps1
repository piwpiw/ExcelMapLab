# Run the unchanged caller, integration suite and optional 900-map test.
param([switch]$Full, [switch]$ExcelReadOnly)
$ErrorActionPreference = 'Stop'
$transcript = & (Join-Path $PSScriptRoot 'Test.cmd')
$transcript | Write-Output
if ($LASTEXITCODE -ne 0) { throw 'VS2017 compatibility build failed.' }
$resultLine = $transcript | Where-Object { $_ -like 'Result: *' } | Select-Object -Last 1
if ($resultLine -notmatch '^Result: "(.+)"$') { throw 'Missing compatibility test path' }
$out = Split-Path $Matches[1] -Parent
$bin = Join-Path $out 'Run'
$tests = Join-Path $PSScriptRoot 'Tests'
if (!(Test-Path "$tests\InlineSuite.cs")) { $tests = Join-Path $PSScriptRoot '..\..\tests' }
$fx = Join-Path "${env:ProgramFiles(x86)}" 'Reference Assemblies\Microsoft\Framework\.NETFramework\v4.8'
$csc = 'csc.exe'
foreach ($edition in 'BuildTools','Community','Professional','Enterprise') {
    $path = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\2017\$edition\MSBuild\15.0\Bin\Roslyn\csc.exe"
    if (Test-Path -LiteralPath $path) { $csc = $path }
}
$references = @('System.Drawing.dll','System.Xml.Linq.dll','System.IO.Compression.dll',
    'System.IO.Compression.FileSystem.dll',"$fx\WindowsBase.dll","$bin\MassExcel.dll",
    "$bin\DocumentFormat.OpenXml.dll","$bin\DocumentFormat.OpenXml.Framework.dll") |
    ForEach-Object { "/reference:$_" }
$cases = 'InlineSuite','InlineFormat','InlineExtras','InlineOptions' | ForEach-Object { "$tests\$_.cs" }
& $csc /nologo /warnaserror /langversion:7.3 /platform:x86 @references "/out:$bin\InlineSuite.exe" @cases
if ($LASTEXITCODE -ne 0) { throw 'Suite build failed' }
& "$bin\InlineSuite.exe" $out
if ($LASTEXITCODE -ne 0) { throw "Suite failed. Files: $out" }
if ($Full -or $ExcelReadOnly) {
    $timer = [Diagnostics.Stopwatch]::StartNew()
    & "$bin\MapHost.exe" 900 "$out\900.xlsx"
    if ($LASTEXITCODE -ne 0) { throw '900-map save failed' }
    Write-Output "PASS 900 maps including draw and verification. $($timer.ElapsedMilliseconds) ms"
}
if ($ExcelReadOnly) {
    & $csc /nologo /langversion:7.3 /platform:x86 /reference:Microsoft.CSharp.dll "/out:$bin\InlineExcel.exe" "$tests\InlineExcel.cs"
    if ($LASTEXITCODE -ne 0) { throw 'Excel probe build failed' }
    & "$bin\InlineExcel.exe" $out
    if ($LASTEXITCODE -ne 0) { throw 'Excel read-only verification failed' }
}
Write-Output "Verified output: $out"
