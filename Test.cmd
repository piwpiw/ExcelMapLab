@echo off
setlocal
pushd "%~dp0" || exit /b 1
set "APP=src\MapLab.Console\bin\Release\MapLab.exe"
set "CHECK=tests\bin\Release\MapLab.Tests.exe"
if not exist "%APP%" call Build.cmd || goto fail
if not exist "%CHECK%" call Build.cmd || goto fail
if not exist "%CHECK%" goto fail
set "OUT=%CD%\artifacts\run-%RANDOM%-%RANDOM%"
mkdir "%OUT%" || goto fail
"%APP%" test472 || goto fail
for %%N in (2 3) do (
  "%APP%" %%N 3 "%OUT%" || goto fail
  "%APP%" %%N 6 "%OUT%" || goto fail
)
"%CHECK%" "%OUT%\2-ClosedXml-3.xlsx" "%OUT%\3-OpenXml-3.xlsx" || goto fail
echo PASS - Excel-free checks. Results: "%OUT%"
popd
exit /b 0
:fail
echo FAILED. Check the first error and the log location.
popd
exit /b 1
