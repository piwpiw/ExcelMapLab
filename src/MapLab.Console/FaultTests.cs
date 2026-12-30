using System;
using System.Runtime.InteropServices;
namespace MapLab
{
    internal static class FaultTests
    {
        // 실제 Excel을 띄우지 않고 예외 처리와 후속 저장 차단만 검사한다.
        internal static void Run(Action<string> log)
        {
            log("SIMULATION / 인위적 COMException. Excel을 사용하지 않는 시험");
            Case(log, "transient", 0x800AC472, 1, 1001, 1000, 1);
            Case(log, "persistent", 0x800AC472, int.MaxValue, 39, 36, 0);
            Case(log, "busy", 0x8001010A, 2, 1002, 1000, 1);
            Case(log, "disconnect", 0x80010108, int.MaxValue, 37, 36, 0);
            Case(log, "generic", 0x800A03EC, int.MaxValue, 37, 36, 0);
            Case(log, "rejected", 0x80010001, int.MaxValue, 37, 36, 0);
            log("PASS / 모의 예외 6가지. 실제 Excel 장애 재현과 별개");
        }
        static void Case(Action<string> log, string name, uint code, int failCount, int expectedCalls, int expectedWrites, int expectedSaves)
        {
            log("SIM " + name);
            int calls = 0, writes = 0, saves = 0, post = 0;
            var guard = new RangeGuard(log);
            try
            {
                for (int row = 1; row <= 1000; row++)
                {
                    guard.GetRange("P" + row, () =>
                    {
                        ++calls;
                        if (row == 37 && failCount-- > 0)
                            throw new COMException("SIM", unchecked((int)code));
                        return row;
                    });
                    writes++;
                }
                guard.EnsureActive();
                post++;
                saves++;
            }
            catch (COMException e)
            {
                if (unchecked((uint)e.HResult) != code || !guard.Stopped)
                    throw;
                // 상위 호출자가 예외를 잡더라도 중단된 작업을 다시 실행할 수 없어야 한다.
                try
                {
                    guard.GetRange("P38", () => ++calls);
                }
                catch (InvalidOperationException) { }
                try
                {
                    guard.EnsureActive();
                    saves++;
                }
                catch (InvalidOperationException) { }
            }
            if (calls != expectedCalls || writes != expectedWrites || saves != expectedSaves || post != expectedSaves)
                throw new Exception("모의 예외 동작 불일치 " + name);
            log("PASS SIM " + name + " calls=" + calls + " writes=" + writes + " post=" + post + " saves=" + saves);
        }
    }
}
