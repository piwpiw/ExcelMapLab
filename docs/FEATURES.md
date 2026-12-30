# MapLab · 웨이퍼 맵 XLSX 3방식 비교

[시작부터 복구까지 적용 순서](START.md) · [시험 기록](TESTS.md) · [현장 점검표](FIELD-CHECK.csv)

공개 라이브러리와 합성 데이터로 만든 Windows 예제다. 실측 검사 데이터, 실제 업무 시스템 코드, 개인 대화, 자격증명은 포함하지 않는다. 방식 채택을 결정하는 시험이며 현장 인증을 받은 제품은 아니다.

## 사용

소스는 압축 해제 후 Build.cmd → Run.cmd 순으로 실행한다. 완성 키트는 Run 폴더에서 Run.cmd를 실행한다. 압축 안에서 실행하지 않는다. 1번 Excel COM, 2번 ClosedXML, 3번 Open XML SDK, 4번 모두 비교, 5번 472 모의 진단이다. 4번은 같은 입력으로 2 → 3 → 1 순서로 각각 독립 저장한다. 한 방식의 성공을 다른 방식의 성공으로 대체하지 않는다. 5번은 Excel을 실행하지 않는다.

맵 수는 1, 3, 6, 100, 300, 900개 중 고른다. 첫 시험은 4번에 6개를 추천한다. 두 번째 줄의 첫 셀과 좌표 방향을 확인할 수 있다. 1번은 편집 가능한 Excel과 STA가 필요하며 매 실행마다 전용 Excel을 만들고 저장 시도 후 닫는다. 기존 Excel 프로세스를 종료하는 기능은 없다.

결과는 %LOCALAPPDATA%\MapLab 아래의 실행별 폴더, 로그는 같은 상위 폴더에 기록한다. 다른 경로를 검사하려면 빈 폴더를 Run.cmd로 끌어 놓는다. 로그에는 경로와 예외가 있어 외부 공유 전에 확인한다. 생성 중에는 저장 폴더에 무작위 이름의 임시 XLSX를 쓴다. 검증 실패 시 정리하고 같은 이름의 정상 결과는 덮어쓰지 않는다. 전원 차단과 프로세스 비정상 종료 시 임시 파일이 남을 수 있다.

예제 코드는 별도 네트워크 요청, 인증 정보 조회, 자동 업데이트, 예약 작업, 레지스트리 변경을 하지 않는다. Windows 런타임 버전을 읽는다. Excel 자체의 기본 동작이나 서버 정책은 별개다. 실행 파일은 코드 서명하지 않았다. 반입 전 조직의 승인 절차를 따른다. 배포본의 Notices 폴더를 유지한다.

## 구현 범위

- 좌표는 1부터 시작한다. MapBook.AddSheet로 시트를 나누고 행 순서와 관계없이 셀을 기록한다. 원본이 없어 함수명과 인수를 예제로 정했다.
- CellText로 정수, decimal 또는 문자열을 입력한다. 선행 0, 19자리 식별자, 한글, 공백, 특수문자, 등호로 시작하는 일반 문자열을 시험한다. 비어 있는 문자열 및 32,767자 초과는 거부한다.
- CellNumber는 decimal을 받는다. 정밀도 손실 가능성이 있는 15자리 초과 값은 문자열로 별도 저장한다. CellDate는 1900-03-01 이후 시각 없는 날짜, CellBoolean은 참과 거짓을 지원한다. NumberFormat은 소수점, 백분율, 천 단위, 날짜 예제를 포함한다.
- CellAggregate는 미리 입력한 숫자 범위에 대해 SUM, AVERAGE, MIN, MAX, COUNT를 사용한다. 일반 텍스트를 수식으로 해석하지 않는다. 2번과 3번은 Excel에서 열 때 수식을 계산하므로 캐시 값만 읽는 도구는 결과가 비어 있을 수 있다.
- CellBackColor는 RGB 또는 알파와 불투명 배경을 합성한 RGB를 사용한다. CellFont는 글꼴, 크기, 색상, 굵게, 기울임, 밑줄을 지원한다. CellBorder는 네 변 동일한 실선 3종과 파선, 이중선을 설정한다.
- CellAlign, WrapText, RotateText, CellMerge, RowHeight, ColumnWidth, GridLines, Freeze를 지원한다. FitTextColumn은 문자열 길이로 폭을 추정한다. Excel AutoFit과 픽셀 단위로 같다고 보장하지 않는다.
- 중복된 값 또는 색이 서로 다르면 거부한다. 병합 시 좌상단 외 값이 있거나 이미 병합된 영역과 겹치면 중단한다. 셀 수와 배경색 필수 조건은 ExpectCells로 지정한다. 전체 영역은 메모리에 유지하므로 x86의 실제 최대 크기를 확인한다.

## 공통 저장 검사

Export.SaveChecked가 DLL, 입력 개수, 주소, 중복 및 출력 경로를 점검한다. 저장한 압축 파일을 .NET XML 판독기로 다시 열어 시트 순서, 셀 주소·자료형·값, 수식 문자열, 스타일과 병합, 틀 고정, 열 너비와 행 높이를 입력과 대조한다. 열 너비와 행 높이는 Excel 반올림을 고려해 허용 오차를 적용한다. 이 검사는 예제 출력 전용이다. 조건부 서식, 수식 결과의 전수 검산, 인쇄, 픽셀 외관, 외부 템플릿, VBA, .xls, 실측 데이터 자체의 정답 여부는 범위 밖이다.

## 최초 COM 오류

1번은 워크북별로 RangeGuard를 하나 만든다. 읽기 전용 Range 취득 시 0x800AC472 또는 0x8001010A가 발생한 경우에만 작업 전체에서 추가 두 번까지 200ms, 500ms 대기 후 시도한다. 첫 실패부터 로그에 남긴다. 0x80010001, 연결 단절, 명시적인 만료 메시지, 그 밖의 오류는 그대로 중단한다. 쓰기·저장·병합은 자동 반복하지 않는다. 실패한 작업은 새 셀, 후처리, 저장으로 계속 진행하지 않는다. 작업 자체가 반환하지 않으면 이 한도로 시간을 제한할 수 없다.

ComDiagnosis는 HRESULT와 Excel이 반환한 메시지를 분류한다. Office 라이선스를 별도로 판독하지 않는다. 0x800A03EC만으로 만료라고 분류하지 않는다. 5번은 37번째 Range 취득에서 모의 COMException을 발생시켜 같은 RangeGuard를 검사한다. 실제 Excel 내부 상태나 실제 파일 저장을 재현하는 메뉴는 아니다.

## 빌드 및 실행

개발 환경은 VS2017 15.9, C# 7.3, .NET Framework 4.8 대상 팩, x86이다. 공개 소스는 lib에 12개 DLL을 포함한다. 실행 환경은 Windows .NET Framework 4.8 이상을 전제로 한다. 세 방식 공통 배포 시 EXE, EXE.config, 전체 DLL과 Notices를 유지한다. 3번만 별도 실행하는 시험에는 공통 MapLab.Core.dll과 Open XML DLL 두 개를 사용했다.

```bat
Build.cmd
src\MapLab.Console\bin\Release\MapLab.exe all 6
src\MapLab.Console\bin\Release\MapLab.exe 3 900
src\MapLab.Console\bin\Release\MapLab.exe test472
src\MapLab.Console\bin\Release\MapLab.exe verify 6 "경로\3-OpenXml-6.xlsx"
```

첫 숫자는 엔진, 다음 숫자는 맵 개수다. 새 빈 출력 폴더를 세 번째 인수로 지정할 수 있다. 종료 코드 0은 선택 시험 통과, 1은 엔진 실패, 2는 입력 오류 또는 재검증 실패다. Run.cmd는 실행 전 환경 오류도 검사한다. verify는 개수와 입력 정의가 같은 예제 전용이다.

기존 시스템에 통합할 때는 Fixture.Make의 합성 데이터 생성을 기존 좌표 계산과 셀 호출로 교체한다. 소스 참조 예시는 아래와 같다.

```csharp
var book = new MapBook();
var sheet = book.AddSheet("Map");
sheet.ExpectCells(2, true);
sheet.CellText(1, 1, "00017");
sheet.CellBackColor(1, 1, "CAEFDD");
sheet.CellNumber(2, 1, -0.125m);
sheet.NumberFormat(2, 1, "0.000");
sheet.CellBackColor(2, 1, "FFE696");
sheet.CellBorder(2, 1, Line.Thin, "183049");
Export.SaveChecked(book, selectedEngine, fullPath, log);
```

상위 코드는 예외가 나면 해당 작업의 후속 출력과 저장을 중단한다. 선택 엔진을 임의로 바꾸지 않는다. 로그 콜백에서는 추가 Excel 호출을 하지 않는다.

tests 폴더는 개발 검증용이다. Contract.cs는 입력과 OOXML 문서 구조 검사, Negative.py는 오류 주입, ExcelProbe.cs는 직접 생성한 샘플을 Excel에서 읽기 전용으로 여는 별도 검사다. 운영 실행에는 Python이 필요 없다. LiveRange.cs는 개발 전용으로 별도 비공개 Excel 세션에서 읽기 호출과 Interactive 설정을 확인한다. 기본 배포 프로그램은 이 코드를 실행하지 않는다.
