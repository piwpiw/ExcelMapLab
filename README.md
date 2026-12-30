# ExcelMapLab

VS2017 C#에서 다이아몬드 형태의 검사 맵을 한 줄에 3개씩 그리고 .xlsx로 저장하는 공개 예제입니다. 같은 합성 데이터를 세 방식으로 출력합니다. 각 파일을 임시 경로에 쓰고 값·좌표·서식·병합을 다시 읽어 대조한 후에만 최종 이름을 붙입니다. 기존 파일은 덮어쓰지 않습니다.

## 최신 버전 · Inline3 1.1

**[3번 직접 통합용 ZIP](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.1.0-inline.1/ExcelMapLab-Inline3.zip)** · [완성된 XLSX 예제 ZIP](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.1.0-inline.1/Inline3-Examples.zip) · [한글 코드 예제](examples/InlineOpenXml/GUIDE.md) · [검증 기록](examples/InlineOpenXml/VERIFICATION.md)

기존 중간 라이브러리에 C# 파일 하나와 Open XML DLL 두 개만 추가하는 방식입니다. 저장 재시도, 서식·외곽선, 시트 관리, 상태·취소, 맵과 범례, 인쇄·수식, 템플릿과 차트 등 7단계를 포함합니다. 압축을 풀고 Inline.sln 또는 Test.cmd부터 실행합니다. 전체 검사는 해당 폴더의 PowerShell에서 ./Test-All.ps1 -Full로 진행합니다. 기존 세 방식 비교 솔루션과 빌드 진입점이 다릅니다.

## 기존 RC2 · 세 가지 생성 방식 비교

[소스 ZIP](https://github.com/piwpiw/ExcelMapLab/archive/refs/heads/main.zip) · [전체 실행 키트](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.0.0-rc.2/ExcelMapLab-Full.zip) · [1번 COM 시험용](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.0.0-rc.2/ExcelMapLab-1-COM.zip) · [2번 통합용](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.0.0-rc.2/ExcelMapLab-2-ClosedXML.zip) · [3번 통합용](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.0.0-rc.2/ExcelMapLab-3-OpenXML.zip) · [SHA256](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.0.0-rc.2/SHA256SUMS.txt)

[폐쇄망 반입 안내](docs/OFFLINE.txt) · [DLL·EXE·XLSX 제외 소스](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.0.0-rc.2/ExcelMapLab-SourceOnly.zip) · [방식별 외부 DLL과 SHA256](docs/Dependencies.csv)

**2번 연동 주의** 외부 DLL 12개를 복사해도 호스트 EXE.config의 버전 연결이 빠지면 0x80131040이 발생할 수 있습니다. [설정과 진단 방법](docs/INTEGRATION.md)을 확인하세요. 3번은 이 예제의 독립 실행 시험에서 설정 파일 없이 통과했습니다.

## 처음 실행하기

- **실행만 할 때** Windows + .NET Framework 4.8 이상에서 전체 키트를 풀고 `Run\Run.cmd`를 실행합니다. 방식 **3** → 수량 **3**을 누르면 맵 6개가 두 줄에 저장됩니다. 기본 결과와 로그는 `%LOCALAPPDATA%\MapLab`에 있습니다.
- **개발할 때** 소스 ZIP을 쓰기 가능한 짧은 경로에 전부 풀거나 전체 키트의 Source 폴더를 엽니다. VS2017 15.9, .NET 데스크톱 개발 도구와 [.NET Framework 4.8 Developer Pack](https://learn.microsoft.com/en-us/dotnet/framework/install/guide-for-developers)이 필요합니다. 일반 소스 ZIP은 외부 DLL 12개를 lib에 동봉해 NuGet 다운로드 없이 빌드합니다.
- **기존 프로그램에 연결할 때** [DLL 복사와 호출 예제](docs/INTEGRATION.md)를 먼저 확인합니다. 세 통합용 ZIP은 별도 호스트 예제와 해당 엔진의 DLL을 담았습니다. 솔루션 전체는 소스 ZIP에 있습니다.

**SourceOnly** 압축에는 DLL과 샘플 파일이 없습니다. 내부에서 승인된 원본 패키지 12개를 준비한 뒤 [오프라인 복원 절차](docs/OFFLINE.txt)를 따르세요.

### VS2017과 명령 프롬프트

`ExcelMapLab.sln`을 열고 MapLab을 시작 프로젝트로 지정합니다. Release / Any CPU로 솔루션을 다시 빌드한 후 Ctrl+F5를 누릅니다. 콘솔에서는 방식 3, 맵 개수 6을 **직접 입력**합니다. 명령 프롬프트에서는 소스 루트에서 아래 순서대로 실행합니다.

```bat
Build.cmd
Test.cmd
Run.cmd
```

Test.cmd는 Excel 없이 472 모의 시험, 2·3번의 3개와 6개 출력, 입력·문서 구조 검사를 실행합니다. 마지막 PASS와 `artifacts\run-...` 경로를 확인하세요. 비표준 설치 경로에서는 VS2017 개발자 명령 프롬프트를 사용합니다. 다운로드한 프로그램은 서명되지 않았습니다. 조직의 반입·실행 정책을 따르세요.

## 방식 고르기

|번호|방식|Excel 설치 및 활성화|확인한 범위|
|---|---|---|---|
|1|Excel COM|편집 가능한 Excel, STA 필요|시험 PC에서 라이선스 만료 메시지와 0x800A03EC로 실패. 끝까지 저장 미확인|
|2|[ClosedXML 0.105.0](https://www.nuget.org/packages/ClosedXML/0.105.0)|생성 시 불필요|공통 DLL 1개와 외부 DLL 12개. 900개 저장·재검증 통과|
|3|[Open XML SDK 3.3.0](https://www.nuget.org/packages/DocumentFormat.OpenXml/3.3.0)|생성 시 불필요|공통 DLL 1개와 외부 DLL 2개. 900개 저장·재검증 통과|
|4|세 방식 비교|1번에 필요|2 → 3 → 1 순으로 독립 실행. 한 방식이라도 실패하면 실패 반환|
|5|COM 예외 모의 시험|불필요|일시·지속 거부 등 6가지. 실제 0x800AC472 발생은 미재현|

처음에는 3번으로 샘플을 만든 뒤 2번과 비교하세요. 2·3번은 생성 중 Excel을 호출하지 않습니다. 나중에 Excel에서 열고 편집할 때는 해당 PC의 Office 상태가 영향을 줍니다. 0x800AC472는 단독으로 인증 만료를 뜻하지 않습니다. 실제 업무 양식, 계정 권한, 글꼴, 기존 호스트 DLL 조합과 최대량은 현장에서 확인해야 합니다.

## 소스와 사용 설명서

|경로|내용|
|---|---|
|[src/MapLab.Core](src/MapLab.Core)|MapBook 셀 API, 3개 엔진, 예외 분류, 저장 검증과 재전달|
|[src/MapLab.Console](src/MapLab.Console)|맵 배치와 기준 데이터, 메뉴, 오류 모의 시험|
|[examples/ExistingHost](examples/ExistingHost)|CellText·CellBackColor 등 기존 함수 연결과 복구 예제|
|[samples](samples)|2번과 3번으로 저장한 맵 6개 예시|
|[tests](tests) · [tools](tools)|입력·오류·복구·Excel 읽기 검사와 배포 도구|
|[적용 및 원복](docs/START.md) · [기능 사양](docs/FEATURES.md)|최소 변경, 행·열, 소수점, 서식, 병합, 수식, 지원 한계|
|[시험 기록과 재실행](docs/TESTS.md) · [현장 점검표](docs/FIELD-CHECK.csv)|실제 결과, 실패와 미확인 항목|
|[패키지 출처](docs/Packages.csv) · [DLL 버전](docs/DLL.csv) · [원본 해시](tools/libraries.csv)|외부 패키지와 재구성 정보|

원본 예제 코드와 문서는 [MIT](LICENSE)로 제공합니다. 외부 라이브러리에는 [각 배포 조건과 고지](Notices)가 적용됩니다. 배포 시 해당 고지를 유지하세요. Excel 자체는 포함하지 않습니다.
