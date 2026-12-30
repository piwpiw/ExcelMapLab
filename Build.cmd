@echo off
setlocal
pushd "%~dp0" || exit /b 1
set "MSB="
for %%I in (BuildTools Community Professional Enterprise) do if exist "%ProgramFiles(x86)%\Microsoft Visual Studio\2017\%%I\MSBuild\15.0\Bin\MSBuild.exe" set "MSB=%ProgramFiles(x86)%\Microsoft Visual Studio\2017\%%I\MSBuild\15.0\Bin\MSBuild.exe"
if not defined MSB set "MSB=MSBuild.exe"
if not exist "lib\ClosedXML.dll" (
  echo Missing DLLs. Extract all project files, including lib.
  goto failed
)
echo Building ExcelMapLab with "%MSB%"
"%MSB%" ExcelMapLab.sln /t:Rebuild /p:Configuration=Release /p:Platform="Any CPU" /v:minimal /nologo /warnaserror || goto failed
echo PASS. Run Test.cmd for offline checks or Run.cmd for the menu.
popd
exit /b 0
:failed
echo FAILED. Check VS2017 15.9 and the .NET Framework 4.8 Developer Pack.
popd
exit /b 1
