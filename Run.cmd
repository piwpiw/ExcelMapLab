@echo off
setlocal
chcp 65001 >nul
set "release=0"
for /f "tokens=3" %%V in ('reg query "HKLM\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full" /v Release 2^>nul') do set /a "release=%%V" >nul
if %release% LSS 528040 (
  echo [FAIL] .NET Framework 4.8 이상이 없거나 레지스트리를 읽을 수 없습니다.
  echo Release=%release%
  pause
  exit /b 2
)
set "app=%~dp0MapLab.exe"
if not exist "%app%" set "app=%~dp0src\MapLab.Console\bin\Release\MapLab.exe"
if not exist "%app%" (
  echo [FAIL] MapLab.exe 파일 누락. 압축을 풀고 Build.cmd를 먼저 실행하세요.
  pause
  exit /b 3
)
echo 웨이퍼 맵 공통 시험  /  기본값 없음
echo 1 Excel COM    2 ClosedXML    3 Open XML SDK    4 모두 비교    5 모의 472 진단
choice /C 12345 /N /M "출력 방식 선택 [1-5] "
set "mode=%errorlevel%"
if "%mode%"=="5" goto sim
if "%mode%"=="4" set "mode=all"
if "%mode%"=="0" exit /b 4
if "%mode%"=="255" exit /b 4
echo 1 한 개    2 세 개    3 여섯 개    4 백 개    5 삼백 개    6 구백 개
choice /C 123456 /N /M "맵 수 선택 [1-6] "
set "pick=%errorlevel%"
set "maps="
if "%pick%"=="1" set "maps=1"
if "%pick%"=="2" set "maps=3"
if "%pick%"=="3" set "maps=6"
if "%pick%"=="4" set "maps=100"
if "%pick%"=="5" set "maps=300"
if "%pick%"=="6" set "maps=900"
if not defined maps exit /b 4
echo 선택 %mode% / 맵 %maps%개
if "%~1"=="" (
  "%app%" %mode% %maps%
) else (
  "%app%" %mode% %maps% "%~f1"
)
goto done
:sim
"%app%" test472
:done
set "rc=%errorlevel%"
if not "%rc%"=="0" echo [FAIL] 일부 또는 전체 실패. 위 로그에서 방식별 결과를 확인하세요.
pause
exit /b %rc%
