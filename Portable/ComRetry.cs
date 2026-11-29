using System;
using System.Runtime.InteropServices;
using System.Threading;

namespace PPTAddinPortable
{
    /// <summary>
    /// Retry Office COM calls rejected while PowerPoint is busy.
    /// RPC_E_CALL_REJECTED (0x80010001) and RPC_E_SERVERCALL_RETRYLATER (0x8001010A)
    /// are transient. The portable edition is a separate process, so this retry is
    /// especially important when PowerPoint is showing a modal dialog or switching
    /// slides while a placeholder is being inserted.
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
            try { PortableTrace.WriteLine("[COM retry] " + text); }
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
