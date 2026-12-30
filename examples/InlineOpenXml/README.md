# 3번을 기존 중간 라이브러리에 직접 넣기

**실제 이식할 파일은 After/ExcelMapWriter.cs 하나와 lib의 외부 DLL 두 개다.** 예제의 MassExcel.cs는 실제 중간 라이브러리에서 바꿀 위치를 보여 준다. 운영 파일과 이름이 같더라도 예제 DLL로 바로 덮어쓰지 않는다.

|파일|목적|
|---|---|
|[Before/MassExcel.cs](Before/MassExcel.cs)|가정한 기존 COM 인터페이스. 교체 시험용으로 컴파일만 한다. 운영 COM 코드로 사용하지 않는다.|
|[After/MassExcel.cs](After/MassExcel.cs)|공개 메서드와 인수는 유지하고 내부 구현을 교체한 예제|
|[After/ExcelMapWriter.cs](After/ExcelMapWriter.cs)|MapBook, Sheet, Open XML 출력, 런타임·DLL·파일 재검사를 한 파일로 통합|
|[Caller/DrawMap.cs](Caller/DrawMap.cs)|기존 EXE 역할. 가로 3개, 한 맵에 제목 1개와 측정값 481개|
|[After/MassExcel.csproj](After/MassExcel.csproj)|참조와 VS2017 빌드 설정|

## 먼저 시험하기

Windows, VS2017 15.9, C# 7.3, .NET Framework 4.8 Developer Pack에서 압축을 모두 풀고 명령 프롬프트에서 Test.cmd를 실행한다. 저장소에서 받았다면 examples\InlineOpenXml\Test.cmd이다. 소스 ZIP에는 lib가 저장소 루트에 있고 전용 ZIP에는 Inline.sln 옆에 있다.

1. Before의 가상 DLL을 참조해서 MapHost.exe를 만든다. 기존 Excel을 실행하지 않는다.
2. 별도 폴더에서 After의 MassExcel.dll을 빌드한다. 원본 예제와 동일한 어셈블리 이름·버전·네임스페이스·메서드를 사용한다.
3. 새 Run 폴더에 **1단계에서 컴파일한 EXE**, 교체 DLL, 외부 DLL 두 개만 넣는다. EXE를 다시 컴파일하지 않고 6개 맵을 저장한다. 원래 EXE와 실행한 EXE를 바이트 단위로 비교한다.
4. PASS와 함께 표시되는 six.xlsx 경로를 확인한다. 추가 시험은 방금 생성된 Run 폴더에서 `MapHost.exe 900 "%CD%\large.xlsx"`로 실행한다. 기존 파일을 덮어쓰지 않으므로 매번 새 이름을 사용한다.

VS에서 직접 수정하려면 Inline.sln을 열고 MapHost를 시작 프로젝트로 지정한다. F5/Ctrl+F5 실행은 After를 참조하는 일반 빌드다. 예전 DLL에 대해 빌드한 EXE의 교체 시험은 Test.cmd로 한다.

## 실제 코드에서 바꿀 부분

### 1. 참조

기존 중간 라이브러리 프로젝트에서 기존 항목 추가로 After\ExcelMapWriter.cs만 추가한다. 예제의 Before/After 폴더를 동시에 추가하지 않는다. 외부 참조 추가에서 아래 두 파일을 선택하고 로컬 복사를 True로 둔다.

- DocumentFormat.OpenXml.dll 3.3.0.0
- DocumentFormat.OpenXml.Framework.dll 3.3.0.0

호스트 EXE 옆에 해당 파일이 실제로 복사됐는지 확인한다. 기존 버전과 충돌하면 일괄 교체를 멈추고 테스트 사본에서 검토한다. 고정 버전 SHA256을 검사하므로 다른 빌드의 DLL은 거부한다. Microsoft 패키지의 라이선스와 고지는 Notices 안에 있다. 예제 코드는 MIT다.

프레임워크 참조는 System, System.Core, System.Drawing, System.Xml, System.Xml.Linq, System.IO.Compression, System.IO.Compression.FileSystem, WindowsBase다. 예제의 저장 대화상자에만 System.Windows.Forms가 추가된다. 호스트 자체의 경로 선택기를 쓴다면 예제 대화상자를 가져올 필요가 없다. 이 참조들은 별도 NuGet DLL 배포 목록에 포함되지 않는다.

### 2. 작업 시작과 셀 함수

기존 클래스 상단에 `using ExcelMapInline;`을 추가한다. Excel을 생성하던 곳에서 작업마다 새 버퍼를 만든다. 기존 메서드의 접근 지정자, 이름, 매개변수, 반환형과 오버로드는 원본과 일치시킨다. 아래는 기존 메서드 내부를 바꾸는 최소 예다.

```csharp
private ExcelMapWriter map;

public void Begin(int expectedCells)
{
    map = new ExcelMapWriter(message => System.Diagnostics.Trace.WriteLine(message));
    map.Sheet.ExpectCells(expectedCells, true);
}

public void CellText(int row, int col, string text)
{
    map.Sheet.CellText(row, col, text);
}

public void CellText(int row, int col, decimal value)
{
    map.Sheet.CellNumber(row, col, value);
}

public void CellBackColor(int row, int col, System.Drawing.Color color)
{
    map.Sheet.CellBackColor(row, col, color, System.Drawing.Color.White);
}
```

실제 Begin에 인수가 없다면 기존 시그니처를 유지한다. 원본에서 계산한 건수를 시작 또는 저장 직전 ExpectCells에 전달한다. 건수 검사를 생략하면 전체 누락을 검출하지 못할 수 있다. 색 없는 셀을 허용해야 한다면 두 번째 인수를 false로 바꾼다. 행과 열은 1부터 시작한다. 색깔이 OLE 정수이면 ColorTranslator.FromOle로 먼저 변환한다. 문자열 식별자와 측정값은 서로 다른 형식으로 저장한다. 빈 문자열, 다른 값으로 다시 쓰기, 병합 내부 쓰기 및 정밀도 손실 우려가 있는 수치는 예외를 발생시킨다.

### 3. 작업 종료

기존에 `app.Visible = true`만 있었다면 저장할 경로가 필요하다. 직접 경로를 받는 경우는 아래 한 줄로 저장한다.

```csharp
string savedPath = map.SaveAs(fullPath);
```

기존에 호출자가 ShowExcel()을 사용한다면 [After/MassExcel.cs](After/MassExcel.cs)처럼 같은 메서드 안에서 경로 선택 → 임시 저장 → 재검증 → 최종 파일 확정 → 기본 앱 열기 순서로 바꿀 수 있다. 대화상자는 대화형 STA UI 스레드에서만 실행하고 백그라운드에서는 미리 정한 경로로 SaveAs만 호출한다. 취소와 저장 실패, 저장 후 열기 실패는 각각 구분한다. 기존의 미저장 Excel 창을 바로 보여주는 동작과는 저장 순서가 달라진다.

### 4. 교체 가능한지 판단

- 실제 DLL 소스가 있으면 원래 프로젝트에서 수정한다. EXE가 참조하는 어셈블리 이름과 버전, 공개 타입 및 시그니처, 강력한 이름 서명, 기존 설정, 배포 위치를 확인한다.
- 중간 DLL이 이미 다른 기능도 제공한다면 그 기능은 유지한다. 1번 기능을 병행할 때는 기존 Office 참조가 남을 수 있다. 다른 사용처가 없음을 확인한 후 제거한다.
- 기존 EXE가 app, work, Range, Cells 등에 직접 접근하거나 Excel 객체를 인수로 받는다면 해당 경계도 바꿔야 한다. DLL만 있고 소스가 없으면 동일 인터페이스의 새 라이브러리와 호스트 재참조 가능성을 검토한다. 서명 키가 필요한 경우 원래 공급자의 빌드 절차가 필요하다.
- 예제의 호출자 호환 시험은 가상의 서명 없는 DLL에 한정된다. 실제 업무 EXE 호환성은 원본 API와 정상 출력물로 확인한다. 파일 하나라도 불일치하면 이전 EXE·DLL·설정으로 원복한다.

## 시험 결과와 재생성

예제 EXE의 해시가 교체 전후 일치했다. 6개와 900개 맵에서 각각 2,892셀과 433,800셀을 출력했다. 저장소의 tests/InlineCheck.py로 좌표와 값, 색상, 소수 표시, 테두리, 병합을 별도 대조했다. 파일명 충돌과 외부 DLL 누락 시 저장 중단도 확인했다. 대화상자와 사용자 PC의 Excel 편집 가능 여부는 별도 시험 대상이다.

저장소 루트에서 `python tools/pack_inline.py --check`로 생성 파일과 공통 구현의 일치 여부를 검사한다. 공통 소스를 변경했다면 `python tools/pack_inline.py --zip`으로 통합 파일 및 배포 ZIP을 다시 만든다. 배포본을 사용하거나 VS2017에서 빌드할 때는 Python이 필요 없다.
