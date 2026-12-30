# 기존 C# 프로그램에 연결하기

[전체 소스와 빌드 안내](https://github.com/piwpiw/ExcelMapLab) · [기능 범위](https://github.com/piwpiw/ExcelMapLab/blob/main/docs/FEATURES.md)

## 1. 호스트 예제부터 실행

Windows + .NET Framework 4.8 이상에서 쓰기 가능한 폴더에 압축을 전부 푼다. 통합용 ZIP 또는 전체 키트의 Integration 하위 폴더에서 **명령 프롬프트**를 연다. 아래는 3번 예제다. 2번 폴더에서는 숫자를 2로, 1번 폴더에서는 1로 바꾼다. 1번은 편집 가능한 Excel과 STA가 필요하며 시험 PC의 Office 라이선스 만료 메시지로 저장까지 확인하지 못했다. 3번 폴더에는 ClosedXML이 없다.

```bat
mkdir Hold
ExistingHost.exe 3 "%CD%\Hold" "%CD%\sample.xlsx"
echo %ERRORLEVEL%
```

`LOCAL_VERIFIED` 뒤에 나오는 검증본 절대 경로와 SHA256을 확인한다. `DELIVERED` 및 종료 코드 0이면 sample.xlsx와 Hold 안의 검증본이 모두 남는다. 재실행은 새 대상 이름을 쓴다. 검증본을 추가 저장할 수 없는 곳에서는 아래 단일 저장 API를 사용한다.

## 2. 참조와 배포

| 사용 방식 | EXE와 같은 폴더에 놓을 파일 | 외부 의존성 |
|---|---|---|
| 1 Excel COM 전용 | MapLab.Core.dll. 대화형 Excel을 별도 설치하고 활성화한다. | 이 예제는 동적 COM 호출을 사용한다. |
| 3 Open XML 전용 | MapLab.Core.dll + DocumentFormat.OpenXml.dll + DocumentFormat.OpenXml.Framework.dll | 2개 |
| 2 ClosedXML | MapLab.Core.dll + 2번 폴더에 있는 외부 DLL 전체 | 12개. 위의 2개 포함 |

1. 기존 EXE·설정·참조를 별도 폴더로 백업한다. VS2017 15.9의 .NET Framework 4.8 테스트 프로젝트에서 **참조 추가 → 찾아보기 → MapLab.Core.dll**을 지정하고 로컬 복사를 켠다. Color를 쓰는 예제는 System.Drawing을 참조한다.
2. 선택한 외부 DLL을 EXE 옆으로 복사한다. 빌드 때 자동 복사하려면 프로젝트에 해당 DLL을 링크로 추가하고 빌드 작업 Content, 출력 디렉터리에 복사 '변경된 내용만 복사'로 설정한다. LICENSE와 Notices도 유지한다. 실제 프로그램에 ExistingHost.exe나 그 설정을 복사할 필요는 없다. 소스 빌드 시에는 전체 lib가 필요하다.
3. 호스트의 대상 버전, x86/x64, 설정 및 기존 DLL을 확인한다. MapLab.Core는 AnyCPU, 예제 실행 파일은 x86이다. 예제 EXE.config로 호스트 설정을 덮어쓰지 않는다. 자동 바인딩 리디렉션과 실제 로드된 경로를 점검한다. `Export.Preflight(Engine.OpenXml, Console.WriteLine)`으로 사전 점검할 수 있다. SaveChecked도 사전 점검을 수행한다.
4. 같은 이름의 다른 버전 DLL이 있다면 덮어쓰기를 중단한다. 해시가 다르면 이 예제는 의도적으로 실패한다. 별도 실행 폴더와 프로세스로 분리하거나 참조·해시 목록·테스트를 함께 갱신한다. DLL 등록, GAC 설치, Office Interop 참조는 2·3번 생성에 필요 없다. 조직의 실행 정책과 반입 규정은 별도다.

### 2번의 EXE.config 확인

ClosedXML 0.105.0은 Open XML 3.1.1.0을 요청하고 이 배포본은 3.3.0.0을 제공한다. **참조 추가와 DLL 복사만 한 새 EXE에서 0x80131040을 재현했다.** 설정은 MapLab.Core.dll.config가 아니라 실제로 실행하는 호스트의 설정에 적용한다.

1. 기존 EXE 프로젝트의 .csproj 내 PropertyGroup에 `<AutoGenerateBindingRedirects>true</AutoGenerateBindingRedirects>` 설정이 있는지 확인한다. 외부 DLL도 참조한 상태로 다시 빌드한다.
2. 출력된 프로그램이 MyApp.exe이면 MyApp.exe.config의 runtime 아래를 살핀다. 2번 폴더의 ExistingHost.exe.config 또는 소스의 docs/ClosedXML.config.example과 비교한다. DocumentFormat.OpenXml과 DocumentFormat.OpenXml.Framework의 newVersion은 3.3.0.0이다. 예제 안의 나머지 4개 리디렉션도 호스트가 사용하는 DLL과 대조한다.
3. 자동 생성이 되지 않을 때는 필요한 dependentAssembly 항목을 **기존** App.config의 runtime/assemblyBinding에 병합하고 다시 빌드한다. 다른 구성요소가 원래 버전을 요구하면 통합 전에 별도 프로세스에서 동작을 분리한다.
4. Export.Preflight(Engine.ClosedXml, Console.WriteLine)을 호출한다. BINDING OK에는 실제 연결된 버전이 기록된다. BINDING_FAIL이면 첫 오류와 표시된 설정 경로를 확인한다. 모든 종속성이나 현장 기능 충돌을 이 검사 하나로 검출할 수는 없다.

외부 DLL별 출처, NuGet 버전, 어셈블리 버전, SHA256은 Dependencies.csv에서 확인한다. 버전 번호는 두 기준이 다를 수 있다.

## 3. 저장 호출 바꾸기

기존 루프가 행과 열을 계산하고 셀 함수만 호출한다면 ExistingHost.cs의 MapAdapter처럼 변환한다. Excel 객체 직접 접근, 수식 결과 즉시 조회, AutoFit, 템플릿을 쓰는 곳은 개별 검토한다. 좌표는 1부터 시작한다. 아래는 `using MapLab; using System;`을 추가한 메서드 본문 예다.

```csharp
var book = new MapBook();
var sheet = book.AddSheet("Map");
sheet.ExpectCells(2, true); // 원본에서 계산한 셀 수, 모든 셀의 배경색 필수
sheet.CellText(1, 1, "00017");
sheet.CellBackColor(1, 1, "CAEFDD");
sheet.CellNumber(2, 1, -0.125m);
sheet.NumberFormat(2, 1, "0.000");
sheet.CellBackColor(2, 1, "FFE696");
sheet.CellBorder(2, 1, Line.Thin, "183049");
Export.SaveChecked(book, Engine.OpenXml, outputPath, Console.WriteLine);
```

outputPath에는 새 .xlsx 파일 경로를 전달한다. 2번은 Engine.ClosedXml을 선택한다. 작업마다 객체를 새로 만들고 한 작업을 여러 스레드에서 동시에 변경하지 않는다. 성공 후에만 사용자가 열도록 경로를 표시한다. UI에서는 저장 성공과 Excel 열기 실패를 별도 상태로 표시한다.

## 4. 예외와 복구

|상태|처리|
|---|---|
|입력 오류·누락·병합 충돌|그리기와 저장을 중단한다. 원본 건수와 좌표를 수정한 후 새 작업을 시작한다.|
|파일 잠금·동명 파일·권한·공간 부족|기존 파일을 유지한다. 경로와 용량을 확인하고 새 대상에서 다시 시도한다.|
|호스트 예제 종료 코드 2|로컬 검증 완료, 최종 전달 미확인. 보관본과 **최초 기록한** 해시로 아래 명령을 실행한다.|
|종료 코드 1|첫 오류의 단계·HRESULT·메시지를 확인한다. 손상된 검증본은 원본 데이터에서 다시 만든다.|
|COM 호출 거부·세션 단절|첫 실패를 남기고 중단한다. 0x800AC472만으로 Office 인증 만료를 판단할 수 없다.|

```bat
ExistingHost.exe resume "검증본 절대 경로" "최초 SHA256" "%CD%\retry.xlsx"
```

원래 파일과 해시가 일치하는 대상은 ALREADY_VERIFIED로 확인한다. 다르면 보존하고 실패한다. 보관본의 접근 권한, 보존 기간과 삭제는 호스트가 관리한다. 작업 기록에는 검증 완료와 최종 전달 완료를 구분한다. 운영 오류 로그에는 실제 경로와 데이터가 포함될 수 있으므로 공개 이슈에 그대로 올리지 않는다.
