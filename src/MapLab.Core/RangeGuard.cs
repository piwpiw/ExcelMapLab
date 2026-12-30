using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;

namespace MapLab
{
    // 작업마다 하나만 생성한다. 읽기 전용 범위 취득만 제한적으로 재시도한다.
    public sealed class RangeGuard
    {
        readonly Action<string> log;
        readonly int owner = Thread.CurrentThread.ManagedThreadId;
        int remaining = 2;
        public bool Stopped
        {
            get; private set;
        }
        public RangeGuard(Action<string> record)
        {
            log = record ?? throw new ArgumentNullException("record");
        }
        public T GetRange<T>(string address, Func<T> get)
        {
            EnsureActive();
            int attempt = 0;
            var watch = Stopwatch.StartNew();
            for (; ; )
            {
                attempt++;
                try
                {
                    T range = get();
                    if (attempt > 1)
                        log("RECOVERED get_Range " + address + " attempt=" + attempt + " elapsed=" + watch.ElapsedMilliseconds + "ms");
                    return range;
                }
                catch (COMException ex)
                {
                    ex.Data["Range"] = address;
                    uint code = unchecked((uint)ex.HResult);
                    string reason = ComDiagnosis.Explain(ex.HResult, ex.Message);
                    bool retry = (code == 0x800AC472 || code == 0x8001010A) && remaining > 0 && !reason.StartsWith("LICENSE_MESSAGE");
                    Stopped = !retry;
                    log((retry ? "RETRY" : "STOP") + " get_Range " + address + " 0x" + code.ToString("X8") +
                        " attempt=" + attempt + " elapsed=" + watch.ElapsedMilliseconds + "ms thread=" + owner +
                        " " + reason + " / " + ex.Message);
                    if (!retry)
                        throw;
                    // 재시도는 작업 전체에서 최대 두 번이다. 정상 호출에서는 대기하지 않는다.
                    Thread.Sleep(remaining-- == 2 ? 200 : 500);
                }
                catch { Stopped = true; throw; }
            }
        }
        public void EnsureActive()
        {
            if (Thread.CurrentThread.ManagedThreadId != owner)
                throw new InvalidOperationException("COM 작업 스레드 변경");
            if (Stopped)
                throw new InvalidOperationException("실패한 작업의 후속 호출 및 저장 차단");
        }
    }

}
