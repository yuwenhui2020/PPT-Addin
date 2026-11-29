using System;
using System.Runtime.InteropServices;
using System.Threading;

namespace PowerPointAddIn
{
    /// <summary>
    /// Retry Office COM calls rejected while PowerPoint is busy.
    /// RPC_E_CALL_REJECTED (0x80010001) and RPC_E_SERVERCALL_RETRYLATER (0x8001010A)
    /// are transient: the same call usually succeeds a moment later. All placeholders
    /// write Shape.Tags through this helper so a busy Office process no longer makes
    /// "add web placeholder" fail immediately.
    /// </summary>
    internal static class OfficeComRetry
    {
        private const int RpcCallRejected = unchecked((int)0x80010001);
        private const int RpcServerCallRetryLater = unchecked((int)0x8001010A);
        private const int MaxAttempts = 100;
        private const int DelayMs = 100;

        private static bool IsBusy(Exception ex)
        {
            var com = ex as COMException;
            if (com == null) return false;
            int hr = com.ErrorCode;
            return hr == RpcCallRejected || hr == RpcServerCallRetryLater;
        }

        private static void Log(string text)
        {
            try { ThisAddIn.WriteTrace("[COM retry] " + text); }
            catch { }
        }

        public static void Run(Action action, string what = null)
        {
            if (action == null) return;
            Run(() => { action(); return true; }, what);
        }

        public static T Run<T>(Func<T> action, string what = null)
        {
            if (action == null) return default(T);
            for (int attempt = 1; ; attempt++)
            {
                try
                {
                    return action();
                }
                catch (Exception ex)
                {
                    if (!IsBusy(ex) || attempt >= MaxAttempts) throw;
                    if (attempt == 1 || attempt % 10 == 0)
                        Log("busy on " + (what ?? "COM call") + ", attempt=" + attempt + ": " + ex.Message);
                    Thread.Sleep(DelayMs);
                }
            }
        }
    }
}
