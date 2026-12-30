using System;
using System.Runtime.InteropServices;
using System.Threading;

namespace LabelTool
{
    /// <summary>
    /// Watches the Windows print spooler for a new job on one printer. This is
    /// independent of BarTender's own return value, which is not reliable for
    /// determining whether a print job was actually created.
    /// </summary>
    public class PrintJobWatcher : IDisposable
    {
        private const int PRINTER_CHANGE_ADD_JOB = 0x00000040;
        private const uint WAIT_OBJECT_0 = 0x00000000;
        private static readonly IntPtr INVALID_HANDLE_VALUE = new IntPtr(-1);

        private IntPtr _hPrinter = IntPtr.Zero;
        private IntPtr _hChange = INVALID_HANDLE_VALUE;
        private Thread _thread;
        private IntPtr _notifyOptions = IntPtr.Zero;
        private IntPtr _notifyType = IntPtr.Zero;
        private IntPtr _notifyFields = IntPtr.Zero;
        private volatile bool _stop;
        private volatile bool _observed;
        private bool _available;
        private bool _disposed;

        public bool Available { get { return _available; } }
        public bool JobObserved { get { return _observed; } }

        public static PrintJobWatcher TryStart(string printerName)
        {
            PrintJobWatcher watcher = new PrintJobWatcher();
            if (!watcher.Start(printerName))
            {
                watcher.Dispose();
                return null;
            }
            return watcher;
        }

        private bool Start(string printerName)
        {
            if (string.IsNullOrEmpty(printerName)) return false;
            try
            {
                if (!OpenPrinter(printerName, out _hPrinter, IntPtr.Zero))
                {
                    AppPaths.Log("Print job watcher: OpenPrinter failed, win32=" + Marshal.GetLastWin32Error());
                    _hPrinter = IntPtr.Zero;
                    return false;
                }
                // A non-NULL PRINTER_NOTIFY_OPTIONS pointer is required by the
                // spooler even when only the change-event handle is used.
                const int JOB_NOTIFY_TYPE = 1;
                const int JOB_NOTIFY_FIELD_STATUS = 10;
                _notifyFields = Marshal.AllocHGlobal(2);
                Marshal.WriteInt16(_notifyFields, (short)JOB_NOTIFY_FIELD_STATUS);
                PRINTER_NOTIFY_OPTIONS_TYPE type = new PRINTER_NOTIFY_OPTIONS_TYPE();
                type.Type = JOB_NOTIFY_TYPE;
                type.Reserved0 = 0;
                type.Reserved1 = 0;
                type.Reserved2 = 0;
                type.Count = 1;
                type.pFields = _notifyFields;
                _notifyType = Marshal.AllocHGlobal(Marshal.SizeOf(typeof(PRINTER_NOTIFY_OPTIONS_TYPE)));
                Marshal.StructureToPtr(type, _notifyType, false);
                PRINTER_NOTIFY_OPTIONS options = new PRINTER_NOTIFY_OPTIONS();
                options.Version = 2;
                options.Flags = 0;
                options.Count = 1;
                options.pTypes = _notifyType;
                _notifyOptions = Marshal.AllocHGlobal(Marshal.SizeOf(typeof(PRINTER_NOTIFY_OPTIONS)));
                Marshal.StructureToPtr(options, _notifyOptions, false);
                _hChange = FindFirstPrinterChangeNotification(_hPrinter, PRINTER_CHANGE_ADD_JOB, 0, _notifyOptions);
                if (_hChange == IntPtr.Zero || _hChange == INVALID_HANDLE_VALUE)
                {
                    AppPaths.Log("Print job watcher: FindFirstPrinterChangeNotification failed, win32=" + Marshal.GetLastWin32Error());
                    _hChange = INVALID_HANDLE_VALUE;
                    ClosePrinter(_hPrinter);
                    _hPrinter = IntPtr.Zero;
                    return false;
                }
                _thread = new Thread(WaitLoop);
                _thread.IsBackground = true;
                _thread.Name = "LabelToolPrintJobWatcher";
                _thread.Start();
                _available = true;
                return true;
            }
            catch (Exception ex)
            {
                AppPaths.Log("Print job watcher start error: " + ex.Message);
                return false;
            }
        }

        private void WaitLoop()
        {
            while (!_stop)
            {
                try
                {
                    uint wait = WaitForSingleObject(_hChange, 50);
                    if (wait == WAIT_OBJECT_0)
                    {
                        _observed = true;
                        return;
                    }
                }
                catch { return; }
            }
        }

        public bool WaitForObservation(int milliseconds)
        {
            if (!_available) return false;
            if (_observed) return true;
            DateTime deadline = DateTime.UtcNow.AddMilliseconds(Math.Max(0, milliseconds));
            while (!_observed && DateTime.UtcNow < deadline)
            {
                Thread.Sleep(10);
            }
            return _observed;
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            _stop = true;
            if (_thread != null)
            {
                try { _thread.Join(500); } catch { }
                _thread = null;
            }
            if (_hChange != IntPtr.Zero && _hChange != INVALID_HANDLE_VALUE)
            {
                try { FindClosePrinterChangeNotification(_hChange); } catch { }
                _hChange = INVALID_HANDLE_VALUE;
            }
            if (_hPrinter != IntPtr.Zero)
            {
                try { ClosePrinter(_hPrinter); } catch { }
                _hPrinter = IntPtr.Zero;
            }
            if (_notifyOptions != IntPtr.Zero)
            {
                try { Marshal.FreeHGlobal(_notifyOptions); } catch { }
                _notifyOptions = IntPtr.Zero;
            }
            if (_notifyType != IntPtr.Zero)
            {
                try { Marshal.FreeHGlobal(_notifyType); } catch { }
                _notifyType = IntPtr.Zero;
            }
            if (_notifyFields != IntPtr.Zero)
            {
                try { Marshal.FreeHGlobal(_notifyFields); } catch { }
                _notifyFields = IntPtr.Zero;
            }
            _available = false;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct PRINTER_NOTIFY_OPTIONS
        {
            public int Version;
            public int Flags;
            public int Count;
            public IntPtr pTypes;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct PRINTER_NOTIFY_OPTIONS_TYPE
        {
            public ushort Type;
            public ushort Reserved0;
            public uint Reserved1;
            public uint Reserved2;
            public uint Count;
            public IntPtr pFields;
        }

        [DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool OpenPrinter(string pPrinterName, out IntPtr phPrinter, IntPtr pDefault);

        [DllImport("winspool.drv", SetLastError = true)]
        private static extern IntPtr FindFirstPrinterChangeNotification(IntPtr hPrinter, int fdwFilter, int fdwOptions, IntPtr pPrinterNotifyOptions);

        [DllImport("winspool.drv", SetLastError = true)]
        private static extern bool FindClosePrinterChangeNotification(IntPtr hChange);

        [DllImport("winspool.drv", SetLastError = true)]
        private static extern bool ClosePrinter(IntPtr hPrinter);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern uint WaitForSingleObject(IntPtr hHandle, uint dwMilliseconds);
    }
}
