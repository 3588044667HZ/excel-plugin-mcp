using System;
using System.Runtime.ExceptionServices;
using System.Threading;
using System.Windows.Forms;
using ExcelMcpServer.Logging;

namespace ExcelMcpServer.Mcp.Threading
{
    /// <summary>
    /// Marshals calls from Kestrel thread-pool threads onto the Excel STA UI thread.
    ///
    /// VSTO does not install a SynchronizationContext, so Install() (called from
    /// ThisAddIn_Startup on the UI thread) creates a WindowsFormsSynchronizationContext
    /// plus a hidden Control anchor. Excel's own message pump dispatches the posted
    /// callbacks, so Send() works even though there is no Application.Run loop.
    /// </summary>
    public sealed class OfficeThreadMarshaller : IDisposable
    {
        private readonly SynchronizationContext _uiContext;
        private readonly Control _anchor;
        private readonly IMcpLogger _logger;

        private OfficeThreadMarshaller(SynchronizationContext uiContext, Control anchor, IMcpLogger logger)
        {
            _uiContext = uiContext;
            _anchor = anchor;
            _logger = logger;
        }

        public static OfficeThreadMarshaller Install(IMcpLogger logger)
        {
            if (SynchronizationContext.Current == null)
            {
                SynchronizationContext.SetSynchronizationContext(new WindowsFormsSynchronizationContext());
            }

            var anchor = new Control { Visible = false };
            anchor.CreateControl();

            return new OfficeThreadMarshaller(SynchronizationContext.Current, anchor, logger);
        }

        public bool IsOnUiThread => SynchronizationContext.Current == _uiContext;

        public void Invoke(Action action) => Invoke<object>(() => { action(); return null; });

        public TResult Invoke<TResult>(Func<TResult> func)
        {
            if (IsOnUiThread)
            {
                return func();
            }

            TResult result = default;
            ExceptionDispatchInfo captured = null;
            try
            {
                _uiContext.Send(_ =>
                {
                    try
                    {
                        result = func();
                    }
                    catch (Exception ex)
                    {
                        captured = ExceptionDispatchInfo.Capture(ex);
                    }
                }, null);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException("无法封送到 Excel 主线程：UI 线程可能已退出。", ex);
            }

            if (captured != null)
            {
                captured.Throw();
            }

            return result;
        }

        public void Dispose()
        {
            try
            {
                _anchor?.Dispose();
            }
            catch
            {
                // Ignore cleanup failures during shutdown.
            }
        }
    }
}
