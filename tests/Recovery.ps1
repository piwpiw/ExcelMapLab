$ErrorActionPreference='Stop'
# Windows PowerShell 5.1은 예상한 실패의 표준 오류도 예외로 처리한다. 해당 호출에서만 허용하고 종료 코드와 파일을 검사한다.
$exe=(Resolve-Path (Join-Path $PSScriptRoot '..\examples\ExistingHost\bin\Release\ExistingHost.exe')).Path
$test=Join-Path ([IO.Path]::GetTempPath()) ("MapLab-qa-"+[guid]::NewGuid().ToString('N'))
$null=New-Item -ItemType Directory -Path $test
function Assert-MapLabCheck([bool]$Pass,[string]$Label) {
    if(!$Pass){throw "FAIL $Label"}
    Write-Output "PASS $Label"
}
foreach ($mode in 2,3){
    $case=Join-Path $test "case $mode"
    $null=New-Item -ItemType Directory -Path $case
    $target=Join-Path $case 'absent\report.xlsx'
    $ErrorActionPreference='Continue'
    $out=& $exe $mode $case $target 2> (Join-Path $case 'expected-target-error.txt')
    $ErrorActionPreference='Stop'
    $rc=$LASTEXITCODE
    $match=[regex]::Match(($out -join [Environment]::NewLine),'LOCAL_VERIFIED (.+) ([0-9A-F]{64})')
    $source=$match.Groups[1].Value
    $hash=$match.Groups[2].Value
    Assert-MapLabCheck ($rc -eq 2 -and $match.Success -and (Test-Path -LiteralPath $source) -and !(Test-Path -LiteralPath $target)) "$mode recoverable after missing destination"
    $null=New-Item -ItemType Directory -Path (Split-Path $target)
    $out=& $exe resume $source $hash $target
    Assert-MapLabCheck ($LASTEXITCODE -eq 0 -and $out -eq 'DELIVERED' -and (Get-FileHash $target).Hash -eq $hash) "$mode new process resumes and matches hash"
    $out=& $exe resume $source $hash $target
    Assert-MapLabCheck ($LASTEXITCODE -eq 0 -and $out -eq 'ALREADY_VERIFIED') "$mode identical target accepted without writing"
    $conflict=Join-Path $case 'different.xlsx'
    [IO.File]::WriteAllText($conflict,'preserve')
    $ErrorActionPreference='Continue'
    $out=& $exe resume $source $hash $conflict 2> (Join-Path $case 'expected-conflict.txt')
    $ErrorActionPreference='Stop'
    Assert-MapLabCheck ($LASTEXITCODE -ne 0 -and [IO.File]::ReadAllText($conflict) -eq 'preserve') "$mode conflicting target preserved"
    $lock=[IO.File]::Open($target,[IO.FileMode]::Open,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None)
    try {
        $ErrorActionPreference='Continue'
        $out=& $exe resume $source $hash $target 2> (Join-Path $case 'expected-lock.txt')
        $ErrorActionPreference='Stop'
        $rc=$LASTEXITCODE
    } finally {$lock.Dispose()}
    Assert-MapLabCheck ($rc -ne 0 -and (Get-FileHash $target).Hash -eq $hash) "$mode locked target not overwritten"
    [IO.File]::AppendAllText($source,'changed')
    $alt=Join-Path $case 'unexpected.xlsx'
    $ErrorActionPreference='Continue'
    $out=& $exe resume $source $hash $alt 2> (Join-Path $case 'expected-integrity.txt')
    $ErrorActionPreference='Stop'
    Assert-MapLabCheck ($LASTEXITCODE -ne 0 -and !(Test-Path $alt)) "$mode altered source rejected"
    Assert-MapLabCheck (@(Get-ChildItem $case -Recurse -Filter '*.pending').Count -eq 0) "$mode no pending copies"
}
Write-Output "Synthetic test records: $test"
