# ExcelMapLab 전체 키트 사용 순서

ZIP 내부에서 직접 실행하면 필요한 파일을 찾지 못할 수 있습니다. Windows에서 쓰기 가능한 폴더에 전부 풀어 주세요.

|목적|전체 키트 기준 경로|순서|
|---|---|---|
|Excel 없이 시작|`Run\Run.cmd`|방식 3 → 수량 3을 선택하면 6개 맵이 생성됩니다. 2번도 같은 수량으로 비교하세요.|
|이미 만들어진 예시 확인|`Source\samples`|두 .xlsx의 Map과 검사 요약 시트를 확인하세요.|
|VS2017에서 빌드|`Source\ExcelMapLab.sln`|VS2017 15.9, .NET Framework 4.8 Developer Pack이 필요합니다.|
|오프라인 자동 검사|`Source`|명령 프롬프트에서 Build.cmd → Test.cmd 순서로 실행합니다.|
|1번 COM 시험|Integration/1-COM|Excel 설치와 활성화가 필요합니다. 라이선스 오류로 저장 미확인입니다.|
|2번 도입|`Integration\2-ClosedXML`|INTEGRATION.md와 ExistingHost.cs를 확인하세요. 공통 포함 DLL 13개입니다.|
|3번 도입|`Integration\3-OpenXML`|같은 방법으로 시험합니다. 공통 포함 DLL 3개입니다.|
|적용과 복구|`Source\docs`|START.md, TESTS.md, FIELD-CHECK.csv를 확인하세요.|

실행 환경은 Windows .NET Framework 4.8 이상입니다. 실행 결과와 진단 로그는 기본적으로 `%LOCALAPPDATA%\MapLab`에 남습니다. 1번 및 4번은 설치된 Excel을 호출합니다. 1번은 시험 PC의 라이선스 만료 메시지로 저장까지 확인하지 못했습니다. 5번은 COM 예외를 모의 시험합니다.

자세한 안내는 Source 폴더의 README.md와 [공개 저장소](https://github.com/piwpiw/ExcelMapLab)에 있습니다. 재배포 시 LICENSE와 Notices를 유지하세요.
