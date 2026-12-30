# 웨이퍼 맵 저장 적용 안내 · RC1

**로컬 통합 시험용이다.** 실제 업무용 소스와 정상 파일을 받지 않았으므로 운영 적용은 미확정이다. 파일은 Excel 창을 열기 전에 먼저 저장하고, 실패하면 완성된 것처럼 표시하지 않는다.

## 1. 준비와 실행

| 가진 자료 | 처음 할 일 |
|---|---|
| 오프라인 키트 | 전체 압축 해제 후 Run 폴더의 Run.cmd 실행. 개발은 Source 폴더에서 Build.cmd |
| GitHub 소스 ZIP | lib 포함. 전체 압축 해제 후 루트에서 Build.cmd → Test.cmd → Run.cmd |
| 문서만 허용 | 문서가 허용되는 범위에서 이 안내와 현장 요약의 중단·검증 규칙만 참고 |
| 반입 불가 | 현장 관리자와 허용 경로를 확인. 공개 저장소도 반입 승인과 별개 |

- 개발은 Windows, VS2017 15.9 및 .NET Framework 4.8 대상 팩이 필요하다. 실행은 .NET Framework 4.8 이상에서 시험한다. VS2017 MSBuild로 빌드하며 패키지 자동 다운로드를 하지 않는다. VS 설치 경로가 다르면 해당 버전 개발자 명령 프롬프트에서 실행한다.
- lib 폴더가 별도로 제거된 경우에만 Packages.csv의 지정 버전 12개를 승인된 공급처에서 확보한다. Windows PowerShell에서 `tools\Import-Libraries.ps1 -PackageRoot "D:\ApprovedNuGet"`을 실행한다. 이 예시 경로는 실제 원본 .nupkg 폴더나 NuGet 전역 캐시로 바꾼다. tools/libraries.csv에 있는 패키지와 DLL의 SHA256이 일치해야 한다. 원본 파일을 자동으로 교체하지 않는다. 정책상 스크립트가 허용되지 않으면 목록의 Entry 경로에서 DLL을 추출해 lib에 넣고 확인한다.
- Build.cmd가 예제 프로그램, MapLab.Core.dll, 별도 호스트 예제를 빌드한다. 루트의 Run.cmd에서 5번 모의 시험, 4번 모두 비교 → 수량 3번(6개) 순서로 시험한다. 필요한 엔진별로 현장 최대량까지 테스트한다. 모두 비교는 한 엔진이 실패해도 다른 엔진의 결과를 기록한다. 반환 코드 1은 적어도 한 엔진에서 실패했다는 뜻이다.
- 1번은 편집 가능한 정품 Excel과 STA가 필요하다. 2번과 3번은 생성 중 Excel을 호출하지 않는다. 테스트 버전의 1번은 라이선스 만료로 끝까지 검증하지 못했다. 예제 코드는 MIT, 외부 DLL은 Notices의 개별 조건을 적용한다.

## 2. 기존 프로그램을 변경하기 전

1. 기존 EXE, DLL, 설정, 정상 엑셀 파일을 보존한다. 복구 가능한 별도 개발 브랜치 또는 테스트 사본에서 시작한다.
2. 저장 관련 호출을 검색한다. `get_Range`, `Cells`, `Interior`, `ColorTranslator.ToOle`, `Value2`, `Select`, `AutoFit`, `Visible`, `SaveAs`, `Close`, `Quit`, `catch`가 대상이다. 중간 라이브러리 밖에서 Excel을 직접 읽거나 쓰면 그 지점도 변경해야 한다.
3. 같은 원본으로 정상 출력과 대조할 기준을 만든다. 작업 ID, 원점과 방향, 행·열 오프셋, 빈 좌표, 등급 경계값, RGB, 반올림, 맵별 개수와 합계를 기록한다. 예상 셀 수는 출력 버퍼가 아닌 원본에서 계산한다. 헤더와 병합 앵커는 각각 한 셀로 센다.
4. 1번부터 3번까지 동시에 적용하지 않는다. 시험 시 선택한 한 방식만 실제 파일을 생성한다. 원본이 정상인지 판단하는 코드와 엔진 선택을 분리한다.

## 3. 원본 수정이 작아야 할 때

**현재 COM을 유지한다면** 우선 범위 취득과 상위 반복문의 오류 처리를 고친다. RangeGuard.cs와 ComDiagnosis.cs를 함께 참고한다. 아래 코드는 기존 Interop 변수명을 가정한 연결 예다.

```csharp
var guard = new MapLab.RangeGuard(log);   // 작업 시작 시 한 번
try
{
    foreach (var item in data)
    {
        var address = item.Address;
        var range = guard.GetRange(address,
            () => _ws.get_Range(address, Type.Missing));
        // 기존 값·색·서식 적용. 쓰기 예외를 무시하거나 다음 셀로 넘어가지 않는다.
        WriteCell(range, item);
    }
    guard.EnsureActive();
    // 원본 건수 확인 → 임시 저장 → 파일 재검증 → 최종 경로 확정
}
catch (Exception ex)
{
    log("FAILED 0x" + ex.HResult.ToString("X8") + " " + ex.Message);
    throw;
}
```

내부 catch에서 실패를 무시하지 않는다. 이 흐름만으로 COM이 정상화되지는 않는다. 동일 작업에서 계속 거부되면 전체 루프와 후처리·저장을 중지한다. 생성 실패 시 사용자가 이미 열어 둔 다른 Excel 인스턴스는 건드리지 않는다. 예외가 반환되지 않고 멈춘 경우 별도 프로세스 감시 설계가 필요하다.

## 4. 기존 그리기 코드를 유지하는 통합 경로

1. 예제의 examples/ExistingHost/ExistingHost.cs를 연다. 기존 좌표 계산은 유지하고 시험 프로젝트에서 MapLab.Core.csproj를 참조하거나 src/MapLab.Core/bin/Release/MapLab.Core.dll을 참조한다. 샘플은 12개 DLL을 사용하는 통합 빌드다. 호스트에 필요한 .NET 기본 참조와 버전은 CoreReferences.props를 기준으로 확인한다. 기존 파일을 덮어쓰지 않고 구성 전체를 별도 폴더에서 먼저 테스트한다. 기존 App.config를 예제 설정으로 통째로 덮지 않는다. 호스트의 AutoGenerateBindingRedirects 설정과 실제 로드 파일을 확인한다.
2. 작업마다 MapBook과 Sheet를 새로 생성한다. 원본 좌표와 셀 자료형을 먼저 대조한다. 실제 코드의 인수와 반환형에 맞도록 MapAdapter를 수정한다. 명시적인 숫자형은 CellNumber, 0으로 시작하거나 15자리 초과인 식별자는 CellText를 사용한다. 입력 중 다른 값으로 덮어쓰는 로직, 빈 문자열, 열 번호 0부터 시작하는 코드, 기존 수식을 즉시 읽는 코드에는 별도 처리가 필요하다.
3. 단일 파일만 허용하면 `Export.SaveChecked(book, selectedEngine, outputPath, log)` 한 번으로 저장한다. 기존 파일을 교체하지 않는다. 생성 중 문제가 생기면 다시 생성해야 한다.
4. **추가 보관이 승인되면** 별도 기존 보관 폴더를 지정하고 아래 두 단계로 나눈다. 로컬 검증본과 최종 파일이 모두 남는다. 충분한 디스크 공간과 보관·삭제 정책이 필요하다.

```csharp
var local = Delivery.Prepare(book, selectedEngine, approvedFolder, log);
// 기존 작업 기록에 local.LocalFile과 local.SHA256Hex를 영속 저장한 후 진행
bool firstCopy = Delivery.CopyChecked(local, finalPath);
// true는 신규 전달, false는 동일 내용이 이미 존재. 예외가 없어야 전달 확인.
```

5. 최종 전달 중 예외가 나면 사용자에게 검증본 보관과 목적지 미확정을 알린다. 보관본을 열어 편집하지 않는다. 경로 문제가 해결된 후 기존 기록을 이용해 `Delivery.Resume(savedLocalPath, savedSHA256)`로 복구하고 `Delivery.CopyChecked`를 호출한다. 복구본이 바뀌었으면 중단한다. 대상 이름이 충돌하면 다른 새 경로를 선택한다. 동일 파일 해시는 내용이 같다는 뜻이며 업무 ID의 일치는 호출자가 확인한다. 체크섬은 서명이 아니다.
6. 파일 전달 성공 후에만 최종 결과를 열 수 있게 한다. 파일 생성 오류와 Excel을 여는 오류를 서로 다른 상태로 보관한다. 단순 열기 실패로 재생성하지 않는다.

### 재시작 시험 예시

승인된 빈 경로로 아래 경로를 바꾼다. 첫 시험은 대상 폴더가 없는 상태에서 수행하고, 검증본 경로와 해시를 기록한 후 폴더를 만들어 두 번째 명령을 실행한다. 복구본의 영구 저장과 삭제는 예제에서 자동화하지 않는다.

```bat
examples\ExistingHost\bin\Release\ExistingHost.exe 3 "D:\Approved\Hold" "D:\Approved\Output\sample.xlsx"
examples\ExistingHost\bin\Release\ExistingHost.exe resume "보관본 절대 경로" "기록한 SHA256" "D:\Approved\Output\sample.xlsx"
```

기존 호스트 예제 종료 코드 0은 최종 파일 확인, 2는 첫 전달 시 보관본만 확인, 1은 그 밖의 실패다. 출력 파일의 상태를 따로 기록하고 사용자에게 전달할 때는 최종 성공한 위치만 사용한다. 정전, 원본 데이터 손실, 복구 폴더 손상, 프로세스 강제 종료, 저장소 영구 장애는 이 코드가 보장하지 않는다.

## 5. 적용과 원복

- 1개, 가로 3개, 줄바꿈 6개, 실제 최대량 순서로 비교한다. 한 셀 오류, 누락, 좌표 이동, 중복, 대상 잠금, 대상 미접근과 복구, 실행 계정별 경로 권한, Excel에서 복구 경고 없이 열리는지 확인한다.
- 결과가 하나라도 어긋나면 배포를 보류한다. 작업 중인 경우 해당 작업을 실패로 남긴다. 이전 실행 파일·참조 DLL·설정 세트를 함께 복원하고 신규 결과·로그는 별도 보존한다. 자동으로 다른 엔진을 사용해 실패를 숨기지 않는다.
- 실제 통합 후 검증표는 FIELD-CHECK.csv를 사용한다. 합성 샘플 PASS는 정상 업무 파일과 일치한다는 의미가 아니다. 현장 원본을 공개 저장소로 반출하지 않는다.
