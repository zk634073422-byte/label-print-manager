using System;
using System.Drawing;
using System.Management;

namespace LabelTool
{
    public enum PrinterHealth
    {
        Ready,
        Warning,
        Offline,
        Paused,
        PaperOut,
        PaperJam,
        Error,
        Unknown
    }

    public class PrinterStatusInfo
    {
        public string PrinterName = "";
        public bool Found;
        public bool QueryFailed;
        public string QueryError = "";
        public PrinterHealth Health = PrinterHealth.Unknown;
        public string Display = "状态未知";
        public string Detail = "";

        public bool IsBlocking
        {
            get
            {
                if (QueryFailed || !Found) return true;
                return Health == PrinterHealth.Offline || Health == PrinterHealth.Paused ||
                       Health == PrinterHealth.PaperOut || Health == PrinterHealth.PaperJam ||
                       Health == PrinterHealth.Error;
            }
        }

        public Color DisplayColor
        {
            get
            {
                if (QueryFailed || !Found) return Color.FromArgb(190, 55, 45);
                if (Health == PrinterHealth.Ready) return Color.FromArgb(0, 125, 65);
                if (Health == PrinterHealth.Warning) return Color.FromArgb(196, 112, 0);
                if (Health == PrinterHealth.Unknown) return Color.FromArgb(110, 118, 128);
                return Color.FromArgb(190, 55, 45);
            }
        }

        public string BlockingMessage
        {
            get
            {
                if (!Found) return string.IsNullOrEmpty(QueryError) ? "未找到所选打印机。" : QueryError;
                if (QueryFailed) return "无法读取打印机状态：" + (string.IsNullOrEmpty(QueryError) ? "未知错误" : QueryError);
                switch (Health)
                {
                    case PrinterHealth.Offline:
                        return "打印机当前状态：脱机。请检查打印机电源、数据线/网络以及打印队列，处理后再打印。";
                    case PrinterHealth.Paused:
                        return "打印机当前状态：暂停。请在打印机队列中恢复打印后再试。";
                    case PrinterHealth.PaperOut:
                        return "打印机当前状态：缺纸。请安装标签纸/纸张并确认纸张设置后再打印。";
                    case PrinterHealth.PaperJam:
                        return "打印机当前状态：卡纸。请清除卡纸后再打印。";
                    case PrinterHealth.Error:
                        return "打印机当前状态：" + Display + "。请先处理打印机异常再打印。";
                    default:
                        return "打印机当前状态异常：" + Display + "。";
                }
            }
        }
    }

    public static class PrinterStatusService
    {
        public static PrinterStatusInfo Query(string printerName)
        {
            PrinterStatusInfo info = new PrinterStatusInfo();
            info.PrinterName = (printerName ?? "").Trim();
            if (info.PrinterName.Length == 0)
            {
                info.QueryFailed = true;
                info.QueryError = "未选择打印机";
                info.Display = "未选择";
                return info;
            }

            try
            {
                using (ManagementObjectSearcher searcher = new ManagementObjectSearcher(
                    "SELECT Name, PrinterStatus, WorkOffline, DetectedErrorState, PrinterState, ExtendedPrinterStatus FROM Win32_Printer"))
                using (ManagementObjectCollection results = searcher.Get())
                {
                    foreach (ManagementObject mo in results)
                    {
                        string name = Convert.ToString(mo["Name"]);
                        if (!string.Equals(name, info.PrinterName, StringComparison.OrdinalIgnoreCase)) continue;

                        info.Found = true;
                        int printerStatus = ToInt(mo["PrinterStatus"]);
                        bool workOffline = ToBool(mo["WorkOffline"]);
                        int errorState = ToInt(mo["DetectedErrorState"]);
                        uint state = ToUInt(mo["PrinterState"]);
                        int extended = ToInt(mo["ExtendedPrinterStatus"]);
                        info.Detail = "PrinterStatus=" + printerStatus + "; DetectedErrorState=" + errorState +
                                      "; PrinterState=" + state.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                                      "; WorkOffline=" + workOffline + "; ExtendedPrinterStatus=" + extended;
                        Apply(info, printerStatus, workOffline, errorState, state, extended);
                        return info;
                    }
                }
                info.Found = false;
                info.QueryFailed = true;
                info.QueryError = "未找到打印机队列：" + info.PrinterName;
                info.Display = "未找到";
                return info;
            }
            catch (Exception ex)
            {
                info.Found = false;
                info.QueryFailed = true;
                info.QueryError = ex.Message;
                info.Display = "无法读取";
                return info;
            }
        }

        private static void Apply(PrinterStatusInfo info, int printerStatus, bool workOffline,
                                  int errorState, uint state, int extended)
        {
            // Priority: explicit offline/paused/paper/jam conditions, then other error states,
            // then the general printer status.
            if (workOffline || printerStatus == 7 || errorState == 9 || (state & 0x80u) != 0 || extended == 7)
            {
                info.Health = PrinterHealth.Offline;
                info.Display = "脱机";
                return;
            }
            if (errorState == 20 || (state & 0x1u) != 0 || extended == 8)
            {
                info.Health = PrinterHealth.Paused;
                info.Display = "暂停";
                return;
            }
            if (errorState == 4 || (state & 0x10u) != 0)
            {
                info.Health = PrinterHealth.PaperOut;
                info.Display = "缺纸";
                return;
            }
            if (errorState == 8 || (state & 0x8u) != 0)
            {
                info.Health = PrinterHealth.PaperJam;
                info.Display = "卡纸";
                return;
            }
            if (errorState == 3)
            {
                info.Health = PrinterHealth.Warning;
                info.Display = "纸张不足";
                return;
            }
            if (errorState == 5)
            {
                info.Health = PrinterHealth.Warning;
                info.Display = "碳粉不足";
                return;
            }
            if (errorState == 6)
            {
                info.Health = PrinterHealth.Error;
                info.Display = "无碳粉";
                return;
            }
            if (errorState != 0 && errorState != 2)
            {
                info.Health = PrinterHealth.Error;
                info.Display = DescribeError(errorState);
                return;
            }
            if ((state & 0x2u) != 0 || (state & 0x4u) != 0 || (state & 0x40u) != 0 ||
                (state & 0x800u) != 0 || (state & 0x1000u) != 0)
            {
                info.Health = PrinterHealth.Error;
                info.Display = "打印机错误";
                return;
            }
            if (printerStatus == 6)
            {
                info.Health = PrinterHealth.Error;
                info.Display = "已停止打印";
                return;
            }
            if (printerStatus == 1)
            {
                info.Health = PrinterHealth.Unknown;
                info.Display = "状态未知";
                return;
            }
            if (printerStatus == 2 || printerStatus == 0)
            {
                info.Health = PrinterHealth.Unknown;
                info.Display = "状态未知";
                return;
            }

            info.Health = PrinterHealth.Ready;
            if (printerStatus == 4) info.Display = "打印中";
            else if (printerStatus == 5) info.Display = "预热中";
            else info.Display = "就绪";
        }

        private static string DescribeError(int code)
        {
            switch (code)
            {
                case 1: return "其他错误";
                case 7: return "机盖打开";
                case 10: return "需要维修";
                case 11: return "输出槽已满";
                case 12: return "纸张问题";
                case 13: return "无法打印页面";
                case 14: return "需要人工干预";
                case 15: return "内存不足";
                case 16: return "服务器未知";
                case 17: return "需要更新打印机驱动";
                case 18: return "纸张来源无效";
                case 19: return "没有打印队列";
                case 21: return "打印机错误";
                default: return "打印机错误 (" + code + ")";
            }
        }

        private static int ToInt(object value)
        {
            try
            {
                if (value == null) return 0;
                return Convert.ToInt32(value);
            }
            catch { return 0; }
        }

        private static uint ToUInt(object value)
        {
            try
            {
                if (value == null) return 0;
                return Convert.ToUInt32(value);
            }
            catch { return 0; }
        }

        private static bool ToBool(object value)
        {
            try
            {
                if (value == null) return false;
                return Convert.ToBoolean(value);
            }
            catch { return false; }
        }
    }
}
