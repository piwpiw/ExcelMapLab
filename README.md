# ExcelMapLab

VS2017 C#에서 검사 데이터를 다이아몬드 맵으로 배치하고 **값·좌표·서식을 다시 확인한 뒤 XLSX로 저장**하는 공개 예제입니다.

## VS2017 · .NET Framework 4.6.2

**[3번 적용 순서와 전체 소스](examples/GridMap462/README.md)** · [화면 코드](examples/GridMap462/GridMapPanel.cs) · [MassExcell.cs](examples/GridMap462/3-OpenXML/MassExcell/MassExcell.cs) · [ExcelMapWriter.cs](examples/GridMap462/3-OpenXML/MassExcell/ExcelMapWriter.cs)

| 필요한 자료 | 소스 전용 다운로드 | 구성 |
|---|---|---|
| 기존 WinForms 화면에 적용 | **[3번 Open XML SDK](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.2.0-grid462-src/GridMap462-3-Source.zip)** | 기존 중간 프로젝트에 C# 소스 추가, SDK 3.3.0 두 파일 직접 참조 |
| 같은 입력으로 비교 | [1·2·3번 전체](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.2.0-grid462-src/GridMap462-All-Source.zip) | COM, ClosedXML, Open XML SDK 솔루션과 공통 합성 데이터 |

두 ZIP에는 EXE, DLL, 실행 스크립트가 없습니다. 필요한 패키지는 승인된 경로에서 별도로 복원합니다. [릴리스와 SHA-256](https://github.com/piwpiw/ExcelMapLab/releases/tag/v1.2.0-grid462-src)에서 위 파일명을 확인하세요. 저장소 전체 ZIP에는 이전 버전 파일도 들어 있습니다.

## 기존 .NET Framework 4.8 자료 · Inline3 1.1 및 RC2

**[MassExcel 함수별 변경 전·후][migration]** · [필드형 ZIP][field] · [엑셀 예제 12개][samples] · [한글 사용 예제][guide] · [전체 함수 목록][api] · [시험 결과][tests]

![Diamond.xlsx의 맵 6개, 첫 번째 맵 중심부 25셀과 등급별 측정값 합계](docs/images/diamond.svg)

[Diamond.xlsx 열기](samples/Inline3-Diamond.xlsx) · 합성 데이터 2,886개의 실제 값과 배경색을 시각화했습니다. 파일의 `Map` 탭에서 전체 배치를, `등급 요약` 탭에서 개수와 차트를 확인할 수 있습니다.

## 1·2·3번 비교 · 기존 4.8 시험 결과

| 선택 기준 | 1번 · Excel COM | 2번 · ClosedXML | 3번 · Open XML SDK |
|---|---|---|---|
| 권장 용도 | 기존 Excel 동작 비교 | 고수준 셀 API로 작성 | 대량 맵 저장과 최소 배포 |
| 생성 방식 | 설치된 Excel 제어 | ClosedXML로 파일 생성 | Open XML로 파일 생성 |
| Excel 설치·활성화 | 편집 가능한 Excel 필요 | 생성 시 불필요 | 생성 시 불필요 |
| 외부 DLL 수·합계 | 0개 · Office 제외 | 12개 · 9.79 MiB | **2개 · 6.51 MiB** |
| 주요 조건 | 대화형 세션과 STA | EXE.config 버전 연결 확인 | SDK 3.3.0 두 파일 배포 |
| 900개 저장·검증 시간 | 미측정¹ | 21.72초 | **6.91초** |
| 900개 XLSX 크기 | 미실행 | 1.98 MiB | 2.00 MiB |
| 최대 작업 메모리 | 미측정 | 151 MiB | 115 MiB |
| Excel 16.0 읽기 | 미확인 | 측정값 432,900개 일치 | 측정값 432,900개 일치 |
| 비교용 RC2 다운로드 | [1번 COM][com] | [2번 ClosedXML][closed] | [3번 Open XML][open] |

**DLL 수를 셀 때** 위 표는 외부 라이브러리만 집계했습니다. RC2 비교 예제에는 각 방식에 `MapLab.Core.dll`이 1개씩 추가됩니다. 최신 3번 Inline3는 공통 코드를 기존 중간 라이브러리에 직접 넣으므로 추가로 배포할 외부 DLL은 2개입니다. 2번의 12개에는 3번의 2개가 포함됩니다.

¹ [RC2 재시험과 기능별 호환성][compat] · [이전 측정 기록](docs/TESTS.md). 1번은 6개 시험 중 `0x800A03EC`와 라이선스 만료 메시지가 발생해 900개는 실행하지 않았습니다. 2·3번은 같은 PC에서 입력 구성과 Excel 열기를 제외하고 측정했습니다. PC와 데이터에 따라 시간과 용량은 달라집니다.

**기존 MassExcel에 적용할 때** [공개 함수 9개와 추가 COM 사용처를 비교][migration]하세요. [필드형 3번][field]은 기존 상속 관계를 유지합니다. 이 예제의 900개 파일은 요약 시트가 없는 1.87 MiB이며, 저장 후 Excel에서 측정값 432,900개를 대조했습니다.

## 기존 4.8 예제 실행하기

| 하려는 작업 | 받을 파일 | 실행 방법 |
|---|---|---|
| 완성된 결과만 보기 | [엑셀 예제 ZIP][samples] | `Diamond.xlsx` → `900.xlsx` → `Template.xlsx`와 `Updated.xlsx` 비교 |
| 기존 클래스에 함수별로 적용 | [필드형 ZIP][field] · [SHA256][fieldhash] | 전체 압축 해제 → PowerShell에서 `.\Test-Field.ps1` |
| 상속형 중간 DLL 교체 시험 | [Inline3 1.1 ZIP][kit] | 전체 압축 해제 → `Test.cmd` 또는 `Inline.sln` |
| 1·2·3번을 한 PC에서 비교 | [RC2 전체 키트][rc2] | `Run\Run.cmd` → 방식 **4** → 수량 **3**을 눌러 6개씩 생성 |

개발 환경은 Windows, VS2017 15.9, .NET 데스크톱 개발 도구, [.NET Framework 4.8 Developer Pack](https://learn.microsoft.com/en-us/dotnet/framework/install/guide-for-developers)입니다. 실행은 .NET Framework 4.8 이상에서 시험했습니다. 전용 ZIP에는 필요한 외부 DLL이 있어 빌드 중 NuGet 다운로드가 필요 없습니다.

### Inline3 시험 명령

전용 ZIP을 푼 폴더에서 PowerShell을 엽니다. 저장소 전체를 받았다면 `examples\InlineOpenXml`로 이동하세요. 원하는 시험 하나를 선택합니다.

```powershell
# 필드형 ZIP에서 기존 EXE와 교체한 함수 9개 확인
.\Test-Field.ps1 -Maps 900

# 상속형 예제 DLL 교체 확인
.\Test.cmd

# Excel 없이 7단계 기능과 900개 맵 저장 검사
.\Test-All.ps1 -Full

# 설치된 Excel에서 결과 파일 12개까지 읽기 전용으로 확인
.\Test-All.ps1 -ExcelReadOnly
```

마지막에 표시되는 `Result` 또는 `Verified output` 경로에서 파일을 확인합니다. [검증 기록과 미확인 항목][tests]을 참고하세요.

## 기존 프로젝트에 넣는 구조

![기존 업무 EXE에서 기존 중간 DLL로 전달하고 임시 XLSX를 검증한 뒤 최종 파일을 확정하는 흐름](docs/images/inline3.svg)

1. **중간 라이브러리**에 [ExcelMapWriter.cs](examples/InlineOpenXml/After/ExcelMapWriter.cs) 한 파일을 추가합니다.
2. **참조**에 `DocumentFormat.OpenXml.dll`과 `DocumentFormat.OpenXml.Framework.dll`을 추가합니다. 로컬 복사를 켜고 호스트 EXE 옆에 두 파일이 배포됐는지 확인합니다.
3. **기존 함수**는 [1:1 교체 가이드][migration]에서 변경 후 본문을 복사하세요. [필드형](examples/InlineOpenXml/Field/MassExcel.cs)과 [상속형](examples/InlineOpenXml/After/MassExcel.cs) 중 하나만 선택합니다. [맵 그리기 루프](examples/InlineOpenXml/Caller/DrawMap.cs)는 동일하게 유지한 예제입니다.

실제 DLL의 공개 메서드, 서명과 버전은 원본에 맞춰야 합니다. 호출자가 `Range`, `Cells` 등에 직접 접근하는 곳은 따로 변경합니다. 기존 클래스에 필드로 추가하는 방법은 [최소 변경 가이드](examples/InlineOpenXml/README.md)에 있습니다.

### 복사해서 첫 파일 만들기

아래 코드는 필드형과 상속형 양쪽에서 사용합니다. `Begin(2)`는 값이 있는 셀 두 개에 모두 배경색이 있어야 한다는 뜻입니다.

```csharp
var excel = new LegacyReport.MassExcel();
excel.Begin(2);

excel.CellText(1, 1, "00017");
excel.CellBackColor(1, 1, System.Drawing.Color.LightBlue);
excel.CellText(2, 1, -0.125m);
excel.SetFormat(2, 1, "0.000");
excel.CellBackColor(2, 1, System.Drawing.Color.LightGreen);

string path = System.IO.Path.GetFullPath("inspection.xlsx");
excel.SaveAs(path);
System.Console.WriteLine(path);
```

같은 이름의 파일은 보존합니다. 경로 오류가 발생하면 `Begin`을 다시 호출하지 않고 새 경로로 `SaveAs`를 재시도할 수 있습니다. 저장이 끝나면 필요할 때 `ShowExcel()`로 엽니다.

## 주요 함수

아래 목록은 Inline3 작성기 기준입니다. 필드형 예제는 기존 9개 메서드를 공개합니다. 그 밖의 기능은 [기존 함수 안에서 `map`으로 호출][migration]합니다.

| 목적 | 대표 함수·속성 |
|---|---|
| 값 입력·수정 | `CellText`, `CellNumber`, `SetValue`, `GetValue`, `CellBlank`, `CellClear` |
| 글꼴·색상·정렬 | `CellFont`, `FontSize`, `CellBackColor`, `CellRichText`, `CellAlign` |
| 외곽선·병합 | `CellEdge`, `RangeBorder`, `RangeInsideBorder`, `CellMerge`, `MergedBorder` |
| 크기·범위 편집 | `RowHeight`, `ColumnWidth`, `SetMapCellSize`, `CopyRange`, `SortRows` |
| 시트 관리 | `SheetList`, `SheetCount`, `SheetSelect`, `SheetCopy`, `SheetActivate` |
| 맵 검사·등급 | `CheckMap`, `VerifyMeasurements`, `DiamondBorder`, `GradeMap`, `Legend` |
| 수식·보기·인쇄 | `CellFormula`, `CountIf`, `Freeze`, `Zoom`, `PageSetup`, `SetPrintArea` |
| 기존 파일·차트 | `TemplateSheets`, `ReadTemplate`, `UpdateTemplate`, `AddImage`, `AddChart` |
| 상태·복구 | `ProgressChanged`, `Cancel`, `LastErrorCell`, `SaveAs`, `SavedPath` |

[전체 함수의 매개변수와 반환형][api] · [기능별 한글 예제와 지원 범위][guide]

## 검증 범위와 문제 해결

- **Inline3 1.1**은 900개 맵의 측정값 432,900개와 제목 900개를 확인했습니다. [통합 시험][tests]은 기존 예제 EXE, 문서 구조 검사 11개, 실제 Excel 읽기 12개를 포함합니다. 실제 업무용 DLL과 양식, RDP 권한, 프린터 출력은 현장에서 대조하세요.
- **1번**에서 `0x800AC472`만으로 라이선스 만료를 판단할 수 없습니다. RC2 메뉴 5번은 모의 시험입니다. [COM 오류와 재시도 범위](docs/FEATURES.md)를 확인하세요.
- **2번**에서 `0x80131040`이 나오면 [호스트 EXE.config 설정](docs/INTEGRATION.md)을 확인하세요. 기존 DLL이나 설정을 통째로 덮어쓰지 마세요.
- **3번**은 저장할 때 Excel을 실행하지 않습니다. 수식 계산 결과는 Excel에서 열 때 갱신됩니다. 템플릿 수정은 신뢰한 일반 XLSX의 지정 셀을 새 파일에 반영합니다.

<details>
<summary><strong>세 방식 비교용 RC2 빌드, 폐쇄망 반입 자료와 소스 폴더</strong></summary>

[RC2 전체 키트][rc2]의 `Source` 또는 [저장소 ZIP](https://github.com/piwpiw/ExcelMapLab/archive/refs/heads/main.zip) 루트에서 `Build.cmd` → `Test.cmd` → `Run.cmd` 순으로 실행합니다. 루트 솔루션은 `ExcelMapLab.sln`입니다. 비교 메뉴 4번은 2 → 3 → 1 순으로 독립 저장하며, 하나라도 실패하면 실패로 반환합니다. 기본 결과와 로그는 `%LOCALAPPDATA%\MapLab`에 기록합니다.

| 경로 | 용도 |
|---|---|
| [examples/InlineOpenXml](examples/InlineOpenXml) · [src/Inline3](src/Inline3) | 직접 통합용 솔루션과 모듈별 원본 |
| [src/MapLab.Core](src/MapLab.Core) · [src/MapLab.Console](src/MapLab.Console) | 공통 DLL과 세 가지 출력 방식 비교 |
| [examples/ExistingHost](examples/ExistingHost) | 공통 DLL 연동과 파일 재전달 |
| [tests](tests) · [tools](tools) | 시험 및 패키지 생성 도구 |
| [현장 점검표](docs/FIELD-CHECK.csv) · [적용과 원복](docs/START.md) | 업무 파일 검증과 기존 버전 복구 |

**Inline3 1.1** · [전용 ZIP][kit] · [엑셀 예제 ZIP][samples] · [SHA256 목록](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.1.0-inline.1/Inline3-SHA256.txt)

**기존 RC2** · [1번][com] · [2번][closed] · [3번 공통 DLL 방식](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.0.0-rc.2/ExcelMapLab-3-OpenXML.zip) · [SHA256 목록](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.0.0-rc.2/SHA256SUMS.txt)

[RC2 소스 전용 ZIP](https://github.com/piwpiw/ExcelMapLab/releases/download/v1.0.0-rc.2/ExcelMapLab-SourceOnly.zip)은 DLL·EXE·XLSX를 제외한 이전 비교판입니다. [반입 및 오프라인 복원 안내](docs/OFFLINE.txt)에 따라 내부에서 승인된 패키지를 사용하세요. 실행 파일은 코드 서명하지 않았습니다.

</details>

## 라이선스

예제 코드와 문서는 [MIT](LICENSE)입니다. 외부 DLL의 [패키지 출처](docs/Packages.csv), [버전·해시](docs/Dependencies.csv), [배포 조건과 고지](Notices)를 확인하고 재배포 시 고지를 유지하세요.

[kit]: https://github.com/piwpiw/ExcelMapLab/releases/download/v1.1.0-inline.1/ExcelMapLab-Inline3.zip
[samples]: https://github.com/piwpiw/ExcelMapLab/releases/download/v1.1.0-inline.1/Inline3-Examples.zip
[guide]: examples/InlineOpenXml/GUIDE.md
[api]: docs/INLINE3-API.md
[tests]: examples/InlineOpenXml/VERIFICATION.md
[rc2]: https://github.com/piwpiw/ExcelMapLab/releases/download/v1.0.0-rc.2/ExcelMapLab-Full.zip
[com]: https://github.com/piwpiw/ExcelMapLab/releases/download/v1.0.0-rc.2/ExcelMapLab-1-COM.zip
[closed]: https://github.com/piwpiw/ExcelMapLab/releases/download/v1.0.0-rc.2/ExcelMapLab-2-ClosedXML.zip
[open]: https://github.com/piwpiw/ExcelMapLab/releases/download/v1.0.0-rc.2/ExcelMapLab-3-OpenXML.zip
[field]: https://github.com/piwpiw/ExcelMapLab/releases/download/v1.1.0-inline.1/MassExcel-Field-1.1.zip
[fieldhash]: https://github.com/piwpiw/ExcelMapLab/releases/download/v1.1.0-inline.1/MassExcel-Field-1.1-SHA256.txt
[migration]: examples/InlineOpenXml/MIGRATION.md
[compat]: examples/InlineOpenXml/COMPATIBILITY.md
