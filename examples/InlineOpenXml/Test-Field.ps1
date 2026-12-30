# Build the sample caller against Before, then run it with Field and only two SDK DLLs.
param([ValidateRange(1,900)][int]$Maps = 6)
$ErrorActionPreference = 'Stop'
$lib = Join-Path $PSScriptRoot 'lib'
if (!(Test-Path -LiteralPath $lib)) { $lib = Join-Path $PSScriptRoot '..\..\lib' }
$out = Join-Path $PSScriptRoot ('artifacts\field-' + [guid]::NewGuid().ToString('N'))
$bin = Join-Path $out 'Run'
$old = Join-Path $out 'Before'
New-Item -ItemType Directory -Path $bin,$old | Out-Null
$csc = 'csc.exe'
foreach ($edition in 'BuildTools','Community','Professional','Enterprise') {
    $path = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\2017\$edition\MSBuild\15.0\Bin\Roslyn\csc.exe"
    if (Test-Path -LiteralPath $path) { $csc = $path }
}
function Invoke-FieldCompiler {
    & $csc /nologo /langversion:7.3 /define:TRACE /warnaserror /reference:System.Drawing.dll @args
    if ($LASTEXITCODE -ne 0) { throw 'Compilation failed.' }
}
Invoke-FieldCompiler /target:library /reference:Microsoft.CSharp.dll "/out:$old\MassExcel.dll" "$PSScriptRoot\Before\MassExcel.cs"
Invoke-FieldCompiler /platform:x86 "/reference:$old\MassExcel.dll" "/out:$old\MapHost.exe" "$PSScriptRoot\Caller\DrawMap.cs"
Copy-Item -LiteralPath "$old\MapHost.exe" -Destination $bin
$refs = @('System.Xml.Linq.dll','System.IO.Compression.dll','System.IO.Compression.FileSystem.dll',
    'System.Windows.Forms.dll',"${env:ProgramFiles(x86)}\Reference Assemblies\Microsoft\Framework\.NETFramework\v4.8\WindowsBase.dll")
foreach ($name in 'DocumentFormat.OpenXml.dll','DocumentFormat.OpenXml.Framework.dll') {
    Copy-Item -LiteralPath "$lib\$name" -Destination $bin
    $refs += "$bin\$name"
}
$build = @($refs | ForEach-Object { "/reference:$_" }) + @("$PSScriptRoot\After\ExcelMapWriter.cs","$PSScriptRoot\Field\MassExcel.cs")
Invoke-FieldCompiler /target:library "/out:$bin\MassExcel.dll" @build
& "$bin\MapHost.exe" $Maps "$out\maps.xlsx"
if ($LASTEXITCODE -ne 0 -or !(Test-Path "$out\maps.xlsx")) { throw 'Saving maps failed.' }
if ((Get-FileHash "$old\MapHost.exe").Hash -ne (Get-FileHash "$bin\MapHost.exe").Hash) { throw 'Caller changed.' }
Write-Output "PASS unchanged caller, $Maps maps, two external DLLs"
# Compile test hooks into a separate test executable, never into the replacement DLL.
Invoke-FieldCompiler /platform:x86 "/out:$bin\Check.exe" @build "$PSScriptRoot\Field\Check.cs"
& "$bin\Check.exe" $out
if ($LASTEXITCODE -ne 0) { throw 'Field checks failed.' }
Write-Output "Verified output: $out"
