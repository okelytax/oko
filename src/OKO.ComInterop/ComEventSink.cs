using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Threading;

namespace OKO.ComInterop
{
    /// <summary>
    /// Zero-PIA COM IConnectionPoint subscription wrapper.
    /// Allows add-ins to hook Office dispinterface events (Excel AppEvents, Outlook Explorers/Explorer events)
    /// without Office PIAs while guaranteeing deterministic Unadvise and RCW cleanup on disconnect.
    /// </summary>
    public sealed class ComEventSubscription : IDisposable
    {
        private IConnectionPoint _connectionPoint;
        private int _cookie;
        private int _disposed;

        private ComEventSubscription(IConnectionPoint connectionPoint, int cookie)
        {
            _connectionPoint = connectionPoint;
            _cookie = cookie;
        }

        public static ComEventSubscription TryAdvise(object comSource, Guid eventInterfaceGuid, object sink)
        {
            if (comSource == null || sink == null) return null;
            IConnectionPoint cp = null;
            try
            {
                var container = comSource as IConnectionPointContainer;
                if (container == null) return null;

                Guid iid = eventInterfaceGuid;
                container.FindConnectionPoint(ref iid, out cp);
                if (cp == null) return null;

                cp.Advise(sink, out int cookie);
                if (cookie == 0)
                {
                    ComHelper.SafeRelease(cp);
                    return null;
                }
                return new ComEventSubscription(cp, cookie);
            }
            catch
            {
                ComHelper.SafeRelease(cp);
                return null;
            }
        }

        public void Dispose()
        {
            DisposeCore();
        }

        private void DisposeCore()
        {
            if (Interlocked.Exchange(ref _disposed, 1) != 0) return;
            IConnectionPoint cp = _connectionPoint;
            int cookie = _cookie;
            _cookie = 0;
            _connectionPoint = null;
            try
            {
                if (cp != null && cookie != 0)
                {
                    cp.Unadvise(cookie);
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease(cp);
            }
        }
    }
}
