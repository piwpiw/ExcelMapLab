# Inline3 1.1 · 기존 Excel 중간 라이브러리에 직접 넣기

**기존 MassExcel을 수정하려면** [함수 9개 변경 전·후 비교 및 복사 코드](MIGRATION.md)를 먼저 확인하세요. [필드형 ZIP](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.1.0-inline.1/MassExcel-Field-1.1.zip)을 풀고 `.\Test-Field.ps1`로 시험합니다. 기존 상속 관계를 유지하며 [Field/MassExcel.cs](Field/MassExcel.cs)의 함수 본문을 옮기는 방법입니다. 아래의 기본 ZIP과 `Inline.sln`은 상속형을 시험합니다. 두 클래스를 한 프로젝트에 함께 넣지 않습니다.

외부 참조는 **Open XML SDK 3.3.0 DLL 2개**다. 프로젝트에는 [After/ExcelMapWriter.cs](After/ExcelMapWriter.cs) 한 파일을 추가한다. 기존 EXE와 중간 라이브러리의 이름 및 공개 메서드를 유지하는 방식을 시험한다. 생성 과정에서는 Excel COM을 사용하지 않는다.

[전용 ZIP](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.1.0-inline.1/ExcelMapLab-Inline3.zip) · [완성된 예제 파일](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.1.0-inline.1/Inline3-Examples.zip) · [사용법 및 제약](GUIDE.md) · [시험 결과](VERIFICATION.md)

## 1. 먼저 빌드와 호환성 검사

Windows에서 ZIP을 쓰기 가능한 짧은 경로에 전부 푼다. 개발은 VS2017 15.9, C# 7.3, .NET Framework 4.8 Developer Pack을 기준으로 한다. 개발자 명령 프롬프트에서 `Test.cmd`를 실행하거나 Inline.sln을 열어 MapHost를 시작 프로젝트로 지정한다. 전용 ZIP에는 필요한 외부 DLL과 소스가 모두 들어 있어 NuGet 다운로드가 필요 없다.

|실행|내용|
|---|---|
|`Test.cmd`|기존 COM 라이브러리 예제에 맞춰 컴파일한 EXE를 새 DLL과 함께 실행한다. 교체 전후 EXE 바이트를 비교하고 맵 6개를 저장한다.|
|`.\Test-All.ps1`|PowerShell에서 실행한다. 위 시험과 함께 7단계 기능 및 Office 2016 문서 구조 검사를 실행한다.|
|`.\Test-All.ps1 -Full`|900개 맵을 추가로 만든다. Excel 설치가 필요 없다.|
|`.\Test-All.ps1 -ExcelReadOnly`|전체 시험 후 전용 Excel 프로세스에서 생성한 12개 파일을 읽기 전용으로 확인한다. 설치된 Excel과 대화형 세션이 필요하다.|

마지막 줄의 `Verified output` 폴더에서 **Diamond.xlsx**를 먼저 연다. Map 탭은 가로 3개씩 두 줄, 등급 요약 탭은 범례와 차트다. 900.xlsx는 이전 호출 코드를 그대로 사용하는 대용량 검사용이다. 소스 저장소에서는 examples/InlineOpenXml 안에서 실행한다. PowerShell 실행 정책을 준수한다. Python은 배포본 빌드와 기본·전체 검사에 필요 없다.

## 2. 실제 프로젝트 수정 지점

|위치|변경|
|---|---|
|기존 중간 라이브러리 프로젝트|`After\ExcelMapWriter.cs`를 기존 항목으로 추가한다. 라이브러리 전체를 새로 만들 필요는 없다.|
|외부 참조|`lib\DocumentFormat.OpenXml.dll`, `lib\DocumentFormat.OpenXml.Framework.dll`을 참조하고 로컬 복사를 켠다. 호스트 EXE 옆에 실제로 두 파일이 복사됐는지 확인한다.|
|기존 클래스|[변경 전](Before/MassExcel.cs)과 [변경 후](After/MassExcel.cs)를 비교한다. 기존 이름·시그니처를 유지한다. 예제의 AssemblyVersion을 운영 소스에 중복 추가하지 않는다.|
|기존 그리기 루프|[DrawMap.cs](Caller/DrawMap.cs)를 참고한다. 중간 함수만 쓰면 반복문을 유지할 수 있다. 직접 사용하는 Range, Cells, 워크시트 객체, 실시간 수식 조회는 연결 방식을 검토한다.|
|저장·표시|원본 건수 검사 → 임시 파일 생성 → 저장 결과 재검사 → 최종 경로 확정 → 사용자 요청 시 열기 순서다. 기존 파일은 덮어쓰지 않는다.|

기본 프레임워크 참조는 System, System.Core, System.Drawing, System.Xml, System.Xml.Linq, System.IO.Compression, System.IO.Compression.FileSystem, WindowsBase다. 대화상자를 사용하는 예제에는 System.Windows.Forms도 있다. [csproj](After/MassExcel.csproj)와 비교한다. 운영 PC의 .NET Framework 4.8 이상, 폴더 쓰기 권한 및 DLL 버전 호환성을 확인한다. 기존 참조를 무조건 덮어쓰지 않는다.

## 3. 최소 변경 예시

예제 MassExcel은 ExcelMapWriter를 상속하면서 기존 이름과 반환형을 유지한다. 이미 다른 클래스를 상속 중이라면 아래처럼 중간 라이브러리에 필드 하나를 두고 필요한 함수만 연결해도 된다.

```csharp
using System;
using System.Drawing;
using ExcelMapInline;

// 기존 클래스 안에 아래 멤버를 둔다.
private ExcelMapWriter map;

public void Begin(int expectedCells)
{
    map = new ExcelMapWriter(message => System.Diagnostics.Trace.WriteLine(message));
    map.ExpectCells(expectedCells, true);
}
public void CellText(int r, int c, string text) => map.CellText(r, c, text);
public void CellText(int r, int c, decimal value) => map.CellNumber(r, c, value);
public void CellBackColor(int r, int c, Color color) => map.CellBackColor(r, c, color);
public void SaveAs(string path) => map.SaveAs(path);
```

실제 Begin에 매개변수가 없으면 기존 시그니처를 유지하고 원본에서 예상 건수를 얻은 시점에 ExpectCells를 호출한다. `Begin(건수)`는 배경색을 필수로 설정한다. 값이 없는 서식 셀은 건수에 포함하지 않는다. 제목과 병합 기준 셀에 값이 있으면 각각 한 개로 센다. 원본 문제를 드러내기 위해 같은 위치에 다른 값을 다시 쓰면 거부한다. 의도적인 수정은 SetValue를 사용한다.

## 4. 배포 전 확인

- 실제 소스가 있으면 그 프로젝트에서 빌드한다. EXE가 요구하는 네임스페이스, 공개 함수, 버전, 서명과 설정을 대조한다. 예제 DLL은 가상의 서명 없는 라이브러리여서 운영 DLL을 그대로 대체할 수 있다고 보장하지 않는다.
- 기존 출력과 좌표, 누락, 소수점, 합계, 색상, 병합 및 인쇄 결과를 대조한다. 운영 EXE·DLL·설정을 세트로 보존하고 불일치 시 원복한다.
- 이 예제와 소스는 MIT다. 재배포할 때 LICENSE 및 Notices를 보관한다. 폐쇄망은 승인된 절차를 통해 전용 ZIP과 Inline3-SHA256.txt를 반입한다.
- 생성 원본은 저장소 src/Inline3와 src/MapLab.Core/CheckedFile.cs에 있다. 저장소 루트에서 `python tools/pack_inline.py --check`로 합본을 비교하고, 수정했다면 `python tools/pack_inline.py --zip`으로 다시 생성한다. 합본만 직접 편집하면 재생성 시 변경 사항이 사라진다.
