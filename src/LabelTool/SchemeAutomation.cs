using System;
using System.Collections.Generic;

namespace LabelTool
{
    /// <summary>
    /// One warm BarTender automation bridge for manager validation, thumbnail
    /// rendering and preview.  Starting/stopping a hidden BarTender instance
    /// for every call was the main reason saving a scheme took several seconds.
    /// The bridge is explicitly shut down before the standalone template
    /// designer is opened and when the manager window closes.
    /// </summary>
    public static class SchemeAutomation
    {
        private static readonly object Sync = new object();
        private static BarTenderBridge _bridge;

        public static List<TemplateField> Open(string template, string printer)
        {
            lock (Sync)
            {
                BarTenderBridge bridge = EnsureBridge();
                try
                {
                    List<TemplateField> fields = bridge.Open(template, printer);
                    return fields ?? new List<TemplateField>();
                }
                catch
                {
                    ResetBridgeLocked();
                    throw;
                }
            }
        }

        public static void Preview(string template, string printer, List<TemplateField> fields, string outputPath)
        {
            lock (Sync)
            {
                BarTenderBridge bridge = EnsureBridge();
                try
                {
                    bridge.Preview(template, printer, fields, outputPath);
                }
                catch
                {
                    ResetBridgeLocked();
                    throw;
                }
            }
        }

        public static void Shutdown()
        {
            lock (Sync)
            {
                ResetBridgeLocked();
            }
        }

        private static BarTenderBridge EnsureBridge()
        {
            if (_bridge == null) _bridge = new BarTenderBridge();
            return _bridge;
        }

        private static void ResetBridgeLocked()
        {
            BarTenderBridge bridge = _bridge;
            _bridge = null;
            if (bridge == null) return;
            try { bridge.Dispose(); } catch { }
        }
    }
}
