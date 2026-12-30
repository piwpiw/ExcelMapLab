# Developer command. Reads an approved, local NuGet cache. No downloads.
param([Parameter(Mandatory=$true)][string]$PackageRoot)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$root=(Resolve-Path -LiteralPath $PackageRoot).Path
$lib=Join-Path (Split-Path $PSScriptRoot -Parent) 'lib'
[IO.Directory]::CreateDirectory($lib) | Out-Null
foreach ($row in (Import-Csv (Join-Path $PSScriptRoot 'libraries.csv'))) {
    $id=$row.Package
    $v=$row.Version
    if ($id -notmatch '^[a-z0-9.]+$' -or $v -notmatch '^\d+\.\d+\.\d+$') {throw 'Unexpected dependency'}
    $name="$id.$v.nupkg"
    $path=Join-Path $root $name
    if (!(Test-Path -LiteralPath $path)){ $path=Join-Path $root "$id\$v\$name" }
    if ((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -ne $row.PackageSHA256){ throw "Package checksum mismatch $name" }
    $target=Join-Path $lib ([IO.Path]::GetFileName($row.Entry))
    if (!(Test-Path -LiteralPath $target)) {
        $z=[IO.Compression.ZipFile]::OpenRead($path)
        try {
            $entry=$z.GetEntry($row.Entry)
            if ($null -eq $entry){throw "Missing entry in $name"}
            $stream=$entry.Open()
            try {
                $sha=[Security.Cryptography.SHA256]::Create()
                try{$digest=[BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-','')}finally{$sha.Dispose()}
                if($digest -ne $row.DLLSHA256){throw "DLL mismatch $name"}
            } finally {$stream.Dispose()}
            [IO.Compression.ZipFileExtensions]::ExtractToFile($entry,$target,$false)
        } finally {$z.Dispose()}
    }
    if ((Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $row.DLLSHA256){throw "Unexpected DLL. Preserved $target"}
    Write-Output "OK $name"
}
