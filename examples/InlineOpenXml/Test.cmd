@echo off
setlocal
pushd "%~dp0" || exit /b 1
set "MSB=MSBuild.exe"
set "CSC=csc.exe"
for %%I in (BuildTools Community Professional Enterprise) do if exist "%ProgramFiles(x86)%\Microsoft Visual Studio\2017\%%I\MSBuild\15.0\Bin\MSBuild.exe" (
  set "MSB=%ProgramFiles(x86)%\Microsoft Visual Studio\2017\%%I\MSBuild\15.0\Bin\MSBuild.exe"
  set "CSC=%ProgramFiles(x86)%\Microsoft Visual Studio\2017\%%I\MSBuild\15.0\Bin\Roslyn\csc.exe"
)
set "OUT=%CD%\artifacts\swap-%RANDOM%-%RANDOM%"
mkdir "%OUT%\Before" || goto fail
mkdir "%OUT%\Run" || goto fail
echo [1] Compile a caller against the original example API. No Excel process runs.
"%CSC%" /nologo /langversion:7.3 /target:library /reference:Microsoft.CSharp.dll /reference:System.Drawing.dll /out:"%OUT%\Before\MassExcel.dll" Before\MassExcel.cs || goto fail
"%CSC%" /nologo /langversion:7.3 /platform:x86 /reference:System.Drawing.dll /reference:"%OUT%\Before\MassExcel.dll" /out:"%OUT%\Before\MapHost.exe" Caller\DrawMap.cs || goto fail
copy /b "%OUT%\Before\MapHost.exe" "%OUT%\Run\MapHost.exe" >nul || goto fail
echo [2] Build replacement with the two Open XML references.
"%MSB%" Inline.sln /t:Rebuild /p:Configuration=Release /p:Platform="Any CPU" /v:minimal /nologo /warnaserror || goto fail
for %%I in (MassExcel.dll DocumentFormat.OpenXml.dll DocumentFormat.OpenXml.Framework.dll) do (
  copy /b "After\bin\Release\%%I" "%OUT%\Run\%%I" >nul || goto fail
)
echo [3] Run the unchanged caller in a new folder with the replacement library.
"%OUT%\Run\MapHost.exe" 6 "%OUT%\six.xlsx" || goto fail
if not exist "%OUT%\six.xlsx" goto fail
fc /b "%OUT%\Before\MapHost.exe" "%OUT%\Run\MapHost.exe" >nul || goto fail
echo PASS - unchanged caller, replacement DLL and two external DLLs.
echo Result: "%OUT%\six.xlsx"
popd
exit /b 0
:fail
echo FAIL - check VS2017 15.9, Framework 4.8 Developer Pack and the first error above.
popd
exit /b 1
