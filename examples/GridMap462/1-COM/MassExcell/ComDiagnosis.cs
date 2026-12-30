using System;
namespace MapLab
{
    // 첫 예외 코드와 메시지만 분류한다. 오류 후에 Excel을 다시 호출하지 않는다.
    // Office 라이선스를 조회하거나 변경하는 기능은 없다.
    public static class ComDiagnosis
    {
        public static string Explain(int hresult, string message)
        {
            string msg = (message ?? "").ToLowerInvariant();
            if ((msg.Contains("라이선스") || msg.Contains("라이센스")) && msg.Contains("만료")
                || msg.Contains("license has expired") || msg.Contains("licence has expired") ||
                msg.Contains("license to use this application has expired"))
                return "LICENSE_MESSAGE / Excel이 라이선스 만료를 명시함. Office 활성화 상태 확인";
            switch (unchecked((uint)hresult))
            {
                case 0x800AC472:
                    return "VBA_E_IGNORE / Excel 개체 모델 호출 거부. 라이선스 원인 미확정";
                case 0x800A03EC:
                    return "EXCEL_1004 / Excel 일반 오류. 코드만으로 원인 미확정";
                case 0x80010001:
                    return "RPC_E_CALL_REJECTED / 상대가 호출 거부";
                case 0x8001010A:
                    return "RPC_E_SERVERCALL_RETRYLATER / 응용 프로그램이 사용 중";
                case 0x80010108:
                    return "RPC_E_DISCONNECTED / 객체 연결 끊김";
                case 0x8001010E:
                    return "RPC_E_WRONG_THREAD / 다른 스레드의 객체 접근";
                case 0x800706BA:
                    return "RPC_S_SERVER_UNAVAILABLE / 서버 사용 불가";
                case 0x800706BE:
                    return "RPC_S_CALL_FAILED / 호출 실패";
                default:
                    return "원인 미확정. 첫 예외 메시지와 실패 단계를 확인하세요.";
            }
        }
    }
}
