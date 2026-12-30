# GridMap462 · VS2017에서 엑셀 맵 저장하기

기존 WinForms 화면에서 데이터와 색을 읽고, 한 줄에 세 개씩 다이아몬드 맵을 배치하는 예제입니다. **3번은 Excel을 실행하지 않고 새 `.xlsx`를 저장·검증합니다.** 사용자가 열기를 요청하면 마지막에 한 번만 연결 프로그램을 호출합니다.

[3번 소스 ZIP](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.2.0-grid462-src/GridMap462-3-Source.zip) · [세 방식 전체 소스 ZIP](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.2.0-grid462-src/GridMap462-All-Source.zip) · [릴리스와 SHA-256](https://github.com/piwpiw/ExcelMapLab/releases/tag/v1.2.0-grid462-src)

두 파일에는 C# 원문, 프로젝트·설정 파일, 문서만 있습니다. EXE, DLL, 패키지, 실행 스크립트는 포함하지 않았습니다. 자동 생성된 저장소 전체 압축 파일에는 예전 버전도 들어 있습니다.

| 방식 | 솔루션 | 파일 생성에 필요한 환경 |
|---|---|---|
| 1번 COM | `1-COM/GridMap.sln` | 편집 가능한 데스크톱 Excel, STA, 대화형 세션. 숨긴 새 인스턴스에서 작업 |
| 2번 ClosedXML | `2-ClosedXML/GridMap.sln` | 12개 패키지 복원, 호환 어셈블리와 실행 프로젝트의 App.config 확인 |
| **3번 Open XML SDK** | [3-OpenXML/GridMap.sln](3-OpenXML/GridMap.sln) | **SDK 3.3.0 두 DLL 직접 참조**. Excel 설치 없이 작성 |

세 솔루션의 화면 프로젝트는 공통 [GridMapPanel.cs](GridMapPanel.cs)와 [GridTest.cs](GridTest.cs)를 링크합니다. 압축을 푼 뒤 상위 폴더 구조를 유지하세요. 1번과 2번은 `Common12`도 함께 사용합니다. 각 솔루션의 동일한 이름의 클래스는 따로 빌드합니다.

## 3번 적용 SOP

### 1. 예제 열기

Windows에서 VS2017 15.9, .NET 데스크톱 개발 도구, **.NET Framework 4.6.2 대상 지정 팩**을 확인하고 `3-OpenXML/GridMap.sln`을 엽니다. C# 7.3, 솔루션 Release / Any CPU, 화면 실행 프로젝트 x86, 중간 라이브러리 AnyCPU 구성입니다.

### 2. 외부 DLL 두 개 참조하기

[packages.config](3-OpenXML/MassExcell/packages.config)에 고정된 두 패키지를 승인된 NuGet 원본에서 복원합니다. VS의 솔루션 메뉴에서 NuGet 패키지 복원을 선택하거나, `3-OpenXML` 폴더에서 NuGet CLI를 사용합니다.

```powershell
nuget.exe restore MassExcell\packages.config -PackagesDirectory packages
```

| 패키지 | 버전 | 패키지 안의 참조 대상 |
|---|---|---|
| [DocumentFormat.OpenXml](https://www.nuget.org/packages/DocumentFormat.OpenXml/3.3.0) | 3.3.0 | `lib/net46/DocumentFormat.OpenXml.dll` |
| [DocumentFormat.OpenXml.Framework](https://www.nuget.org/packages/DocumentFormat.OpenXml.Framework/3.3.0) | 3.3.0 | `lib/net46/DocumentFormat.OpenXml.Framework.dll` |

오프라인 환경이라면 승인된 내부 패키지 저장소를 사용하거나 사전 검토된 두 DLL을 `3-OpenXML/lib`에 함께 둡니다. 예제 프로젝트는 이 폴더를 우선합니다. [DEPENDENCIES.csv](3-OpenXML/DEPENDENCIES.csv)의 SHA-256과 대조하세요. 기존 프로젝트에서는 **참조 추가 → 찾아보기**로 두 파일을 선택한 뒤 **로컬 복사 = True**로 설정합니다. [참조 구성 예시](3-OpenXML/MassExcell/MassExcell.csproj)에서 WindowsBase, System.IO.Compression 등 프레임워크 참조도 확인하세요.

### 3. 중간 라이브러리와 화면 연결하기

| 위치 | 적용할 내용 |
|---|---|
| 기존 중간 라이브러리 | [ExcelMapWriter.cs](3-OpenXML/MassExcell/ExcelMapWriter.cs)를 프로젝트에 추가합니다. 별도 MapLab.Core.dll이나 Assembly.Load 호출은 필요 없습니다. |
| 기존 MassExcell 클래스 | [MassExcell.cs](3-OpenXML/MassExcell/MassExcell.cs)의 필드와 메서드 구현을 옮깁니다. 기존 네임스페이스와 공개 시그니처를 유지하고 동일 클래스의 중복 추가를 피합니다. |
| 기존 GridMapPanel.cs | [Export와 Draw](GridMapPanel.cs)를 참고합니다. 화면은 중간 프로젝트를 참조합니다. UI 스레드에서 그리드를 읽고 저장과 열기는 반복문 밖에 둡니다. |
| 배포 폴더 | 기존 앱과 중간 라이브러리 옆에 위 SDK 두 DLL을 둡니다. 예제의 GridTest.cs는 독립 시험용 진입점입니다. 운영 앱에 추가할 필요가 없습니다. |

`dv`는 DataGridView, `groupMaps`는 값이 List&lt;int&gt;인 그룹 목록, `rectangles`는 번호별 Rectangle, `outliers`는 HashSet&lt;Point&gt;입니다. 화면에 예제의 Export와 Draw를 옮긴 경우 아래처럼 호출합니다.

```csharp
string savedPath = GridMapPanel.Export(
    dv, groupMaps,
    id => rectangles[id],
    point => outliers.Contains(point),
    key => System.IO.Path.Combine(System.IO.Path.GetTempPath(), "ExcelMapLab", key),
    iStartY: 1, skipFirstColor: true);
```

**기존 그리기 반복문을 유지할 때**는 아래 순서를 사용하세요. 각 셀의 값·배경·테두리를 지정하는 기존 코드를 주석 위치에 둡니다. 값이 없는 문서는 저장을 거부합니다.

```csharp
using (var mass = new MassExcell())
{
    mass.excelopen();
    mass.setexcelvisible(false);
    mass.setfontall(0);
    mass.setallwidthheight(2, 14);

    // 예시 한 셀. 실제로는 이 자리에 기존 반복문을 둡니다.
    mass.setcellText(3, 1, "00001");
    mass.SetCellBackColor(3, 1, System.Drawing.Color.LightBlue.ToArgb());
    mass.SetCellBorder(3, 1, System.Drawing.Color.DarkRed, 4);

    mass.SetAutoFitColumn();
    mass.SetCellSeclt(1, 1);
    mass.setexcelvisible(true);
    string savedPath = mass.SavedPath;
}
```

영구 보관이 필요하면 마지막 `setexcelvisible(true)` 전에 `mass.SaveAs(fullXlsxPath)`를 호출해 쓰기 가능한 새 경로를 지정하세요. 파일만 생성할 때는 SaveAs 후 열기 호출을 생략합니다. 기본 폴더는 `%TEMP%\ExcelMapLab\temp`입니다. 임시 폴더는 장기 보관에 적합하지 않습니다.

### 4. 동작 차이 확인하기

- 좌표는 1부터 시작하는 (열 X, 행 Y)입니다. 첫 사각형의 왼쪽 위는 C1입니다. 그룹별 최대 높이에 한 행을 더해 다음 줄이 겹치지 않게 합니다.
- 첫 열의 색 제외는 예제에서 선택한 조건입니다. 모든 열을 칠하려면 `skipFirstColor: false`를 지정합니다. 앞자리 0은 문자열로 보존합니다.
- `setfontall(0)`은 기본 글꼴, `SetCellBorder(..., 4)`는 굵은 선입니다. 열 너비는 문자 수로 추정하므로 Excel AutoFit과 다를 수 있습니다.
- `getexcelvisible()`은 열기 요청 성공 여부를 반환합니다. 실제 창이나 라이선스 상태는 확인하지 않습니다. 열기 실패 시 예외 메시지의 저장 경로부터 확인하세요.
- 이 예제는 새 XLSX 생성용입니다. XLS·XLSM·VBA 보존, 실시간 수식 계산, 기존 운영 DLL과의 바이너리 호환성은 보장하지 않습니다.

### 5. 시험과 복구

1. 각 솔루션을 따로 다시 빌드합니다. 2번도 해당 솔루션 폴더에서 위 복원 명령을 사용합니다. 1번에는 추가 NuGet 패키지가 없습니다.
2. 조직의 검토를 마친 테스트 환경에서 [GridTest.cs](GridTest.cs)의 합성 데이터로 확인합니다. 디버그 명령줄 인수에 쓰기 가능한 테스트 폴더 경로 하나를 지정하면 최종 파일 열기 대신 경로와 호출 횟수를 검사합니다. 1번은 생성 과정에 Excel이 필요합니다.
3. 기준값은 **한 줄 3개 × 2줄, 값 686개, 굵은 테두리 34개**입니다. 앞자리 0, 배경색, A1 선택, 높이가 다른 행의 간격도 대조합니다. 복원·빌드 성공과 실제 파일 검증 결과를 구분하세요.
4. 실패 시 최초 오류 코드와 메시지, 저장 경로, 대상 폴더 쓰기 권한을 기록합니다. SDK 파일 누락·해시 오류 시 승인된 패키지 버전과 출력 위치를 대조합니다. 경고가 표시된 파일은 실행을 보류하고 보안 담당자에게 탐지명과 해시를 전달합니다.
5. 실제 연동 전 기존 중간 라이브러리와 참조 구성을 보관합니다. 운영 샘플의 값과 좌표가 다르면 이전 구성으로 되돌립니다. x86 대량 처리와 네트워크 저장은 현장 데이터로 별도 측정하세요.
