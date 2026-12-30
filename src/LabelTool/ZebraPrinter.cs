using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Management;
using System.Net;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

namespace LabelTool
{
    public class ZebraReadResult
    {
        public bool IsZebra;
        public int? Speed;
        public int? Density;
        public string Error = "";
    }

    /// <summary>
    /// Zebra 105SL Plus (ZPL) support. The print speed and darkness are printer
    /// configuration values. They are read with SGD getvar over the printer's
    /// network port and written with ZPL ^PR/~SD before a batch is printed.
    /// </summary>
    public static class ZebraPrinter
    {
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct DOC_INFO_1
        {
            public string pDocName;
            public string pOutputFile;
            public string pDatatype;
        }

        [DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool OpenPrinter(string printerName, out IntPtr hPrinter, IntPtr pDefault);

        [DllImport("winspool.drv", SetLastError = true)]
        private static extern bool ClosePrinter(IntPtr hPrinter);

        [DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool StartDocPrinter(IntPtr hPrinter, int level, ref DOC_INFO_1 docInfo);

        [DllImport("winspool.drv", SetLastError = true)]
        private static extern bool EndDocPrinter(IntPtr hPrinter);

        [DllImport("winspool.drv", SetLastError = true)]
        private static extern bool StartPagePrinter(IntPtr hPrinter);

        [DllImport("winspool.drv", SetLastError = true)]
        private static extern bool EndPagePrinter(IntPtr hPrinter);

        [DllImport("winspool.drv", SetLastError = true)]
        private static extern bool WritePrinter(IntPtr hPrinter, IntPtr pBytes, int dwCount, out int dwWritten);

        private class PrinterInfo
        {
            public string Name;
            public string DriverName;
            public string PortName;
        }

        private class PortInfo
        {
            public string Name;
            public string HostAddress;
            public int PortNumber;
        }

        private static bool IsZebraText(string name, string driver)
        {
            string s = ((name ?? "") + " " + (driver ?? "")).ToLowerInvariant();
            return s.Contains("zebra") || s.Contains("zdesigner") || s.Contains("105sl");
        }

        public static string GetPrinterDriverName(string printerName)
        {
            try
            {
                foreach (PrinterInfo p in LoadPrinters())
                {
                    if (string.Equals(p.Name, printerName, StringComparison.OrdinalIgnoreCase)) return p.DriverName ?? "";
                }
            }
            catch { }
            return "";
        }

        public static bool IsZebraPrinter(string printerName)
        {
            if (string.IsNullOrEmpty(printerName)) return false;
            if (IsZebraText(printerName, "")) return true;
            return IsZebraText(printerName, GetPrinterDriverName(printerName));
        }

        private static List<PrinterInfo> LoadPrinters()
        {
            List<PrinterInfo> list = new List<PrinterInfo>();
            using (ManagementObjectSearcher searcher = new ManagementObjectSearcher("SELECT Name, DriverName, PortName FROM Win32_Printer"))
            using (ManagementObjectCollection rows = searcher.Get())
            {
                foreach (ManagementObject o in rows)
                {
                    try
                    {
                        PrinterInfo p = new PrinterInfo();
                        p.Name = Convert.ToString(o["Name"]);
                        p.DriverName = Convert.ToString(o["DriverName"]);
                        p.PortName = Convert.ToString(o["PortName"]);
                        list.Add(p);
                    }
                    catch { }
                }
            }
            return list;
        }

        private static List<PortInfo> LoadTcpPorts()
        {
            List<PortInfo> list = new List<PortInfo>();
            using (ManagementObjectSearcher searcher = new ManagementObjectSearcher("SELECT Name, HostAddress, PortNumber FROM Win32_TcpIpPrinterPort"))
            using (ManagementObjectCollection rows = searcher.Get())
            {
                foreach (ManagementObject o in rows)
                {
                    try
                    {
                        PortInfo p = new PortInfo();
                        p.Name = Convert.ToString(o["Name"]);
                        p.HostAddress = Convert.ToString(o["HostAddress"]);
                        object pn = o["PortNumber"];
                        int port = 9100;
                        if (pn != null)
                        {
                            try { port = Convert.ToInt32(pn, CultureInfo.InvariantCulture); } catch { port = 9100; }
                        }
                        if (port <= 0 || port > 65535) port = 9100;
                        p.PortNumber = port;
                        list.Add(p);
                    }
                    catch { }
                }
            }
            return list;
        }

        private static bool LooksLikeHost(string portName)
        {
            if (string.IsNullOrEmpty(portName)) return false;
            string s = portName.Trim();
            if (s.IndexOf('\\') >= 0 || s.IndexOf('/') >= 0) return false;
            string upper = s.ToUpperInvariant();
            if (upper.StartsWith("USB") || upper.StartsWith("COM") || upper.StartsWith("LPT") ||
                upper.StartsWith("NUL") || upper.StartsWith("FILE:") || upper.StartsWith("PORTPROMPT") ||
                upper.StartsWith("SHRFAX") || upper.StartsWith("WSD")) return false;
            return Regex.IsMatch(s, @"^[A-Za-z0-9][A-Za-z0-9\.\-_]*$");
        }

        private static bool TryGetNetworkEndpoint(string printerName, out string host, out int port, out string error)
        {
            host = "";
            port = 9100;
            error = "";
            string driver = "";
            string portName = "";
            foreach (PrinterInfo p in LoadPrinters())
            {
                if (string.Equals(p.Name, printerName, StringComparison.OrdinalIgnoreCase))
                {
                    driver = p.DriverName;
                    portName = p.PortName;
                    break;
                }
            }
            if (string.IsNullOrEmpty(portName))
            {
                error = "无法取得打印机端口";
                return false;
            }
            foreach (PortInfo p in LoadTcpPorts())
            {
                if (string.Equals(p.Name, portName, StringComparison.OrdinalIgnoreCase))
                {
                    host = p.HostAddress;
                    port = p.PortNumber;
                    break;
                }
            }
            if (string.IsNullOrEmpty(host))
            {
                if (LooksLikeHost(portName))
                {
                    host = portName;
                    port = 9100;
                }
                else
                {
                    error = "打印机不是 TCP/IP 网络端口，无法自动读取默认速度/浓度";
                    return false;
                }
            }
            return true;
        }

        private static Socket ConnectHost(string host, int port, int timeoutMs)
        {
            IPAddress[] addresses = Dns.GetHostAddresses(host);
            Exception last = null;
            if (addresses != null)
            {
                for (int i = 0; i < addresses.Length; i++)
                {
                    IPAddress addr = addresses[i];
                    Socket socket = null;
                    try
                    {
                        socket = new Socket(addr.AddressFamily, SocketType.Stream, ProtocolType.Tcp);
                        IAsyncResult ar = socket.BeginConnect(addr, port, null, null);
                        if (!ar.AsyncWaitHandle.WaitOne(timeoutMs))
                        {
                            socket.Close();
                            last = new TimeoutException("连接超时");
                            continue;
                        }
                        socket.EndConnect(ar);
                        socket.ReceiveTimeout = 1800;
                        socket.SendTimeout = 1800;
                        return socket;
                    }
                    catch (Exception ex)
                    {
                        last = ex;
                        if (socket != null) { try { socket.Close(); } catch { } }
                    }
                }
            }
            throw new Exception("无法连接打印机网络端口" + (last != null ? "：" + last.Message : ""));
        }

        private static bool TryReadQuotedNumber(string raw, string variable, out double value)
        {
            value = 0;
            if (string.IsNullOrEmpty(raw)) return false;
            MatchCollection matches = Regex.Matches(raw, "\"([^\"]*)\"");
            for (int i = matches.Count - 1; i >= 0; i--)
            {
                string token = matches[i].Groups[1].Value;
                if (string.Equals(token, variable, StringComparison.OrdinalIgnoreCase)) continue;
                double d;
                if (double.TryParse(token.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                {
                    value = d;
                    return true;
                }
            }
            Match m = Regex.Match(raw, @"-?\d+(?:\.\d+)?");
            if (m.Success && double.TryParse(m.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out value)) return true;
            return false;
        }

        private static bool QuerySgd(string host, int port, string variable, out int value, out string error)
        {
            value = 0;
            error = "";
            try
            {
                using (Socket socket = ConnectHost(host, port, 2200))
                {
                    byte[] command = Encoding.ASCII.GetBytes("! U1 getvar \"" + variable + "\"\r\n");
                    socket.Send(command);
                    byte[] buffer = new byte[1024];
                    StringBuilder response = new StringBuilder();
                    DateTime deadline = DateTime.UtcNow.AddMilliseconds(1600);
                    while (DateTime.UtcNow < deadline)
                    {
                        try
                        {
                            int read = socket.Receive(buffer);
                            if (read <= 0) break;
                            response.Append(Encoding.ASCII.GetString(buffer, 0, read));
                            double parsed;
                            if (TryReadQuotedNumber(response.ToString(), variable, out parsed))
                            {
                                value = (int)Math.Round(parsed);
                                return true;
                            }
                        }
                        catch (SocketException ex)
                        {
                            if (ex.SocketErrorCode == SocketError.TimedOut) break;
                            throw;
                        }
                    }
                    double finalValue;
                    if (TryReadQuotedNumber(response.ToString(), variable, out finalValue))
                    {
                        value = (int)Math.Round(finalValue);
                        return true;
                    }
                    error = "打印机没有返回 " + variable + " 的值";
                    return false;
                }
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        public static ZebraReadResult ReadDefaults(string printerName)
        {
            ZebraReadResult result = new ZebraReadResult();
            result.IsZebra = IsZebraPrinter(printerName);
            if (!result.IsZebra)
            {
                result.Error = "所选打印机不是 Zebra 打印机";
                return result;
            }
            string host;
            int port;
            string endpointError;
            if (!TryGetNetworkEndpoint(printerName, out host, out port, out endpointError))
            {
                result.Error = endpointError;
                return result;
            }
            string speedError;
            int speed;
            if (QuerySgd(host, port, "media.speed", out speed, out speedError) && speed > 0)
            {
                result.Speed = speed;
            }
            string densityError;
            int density;
            if (QuerySgd(host, port, "print.tone", out density, out densityError) && density >= 0)
            {
                result.Density = density;
            }
            if (!result.Speed.HasValue && !result.Density.HasValue)
            {
                result.Error = "自动读取失败：" + (string.IsNullOrEmpty(speedError) ? densityError : speedError);
            }
            else if (!result.Speed.HasValue)
            {
                result.Error = "速度读取失败：" + speedError;
            }
            else if (!result.Density.HasValue)
            {
                result.Error = "浓度读取失败：" + densityError;
            }
            return result;
        }

        public static string BuildSetupData(int? speed, int? density)
        {
            StringBuilder sb = new StringBuilder();
            if (speed.HasValue)
            {
                sb.Append("! U1 setvar \"media.speed\" \"").Append(speed.Value.ToString(CultureInfo.InvariantCulture)).Append("\"\r\n");
            }
            if (density.HasValue)
            {
                sb.Append("! U1 setvar \"print.tone\" \"").Append(density.Value.ToString(CultureInfo.InvariantCulture)).Append("\"\r\n");
            }
            return sb.ToString();
        }

        public static void ApplyDefaults(string printerName, int? speed, int? density)
        {
            if (!speed.HasValue && !density.HasValue) return;
            if (!IsZebraPrinter(printerName))
            {
                throw new Exception("所选打印机不是 Zebra 打印机，不能下发速度和浓度设置。");
            }
            string data = BuildSetupData(speed, density);
            SendRaw(printerName, data);
        }

        private static void SendRaw(string printerName, string data)
        {
            IntPtr hPrinter = IntPtr.Zero;
            try
            {
                if (!OpenPrinter(printerName, out hPrinter, IntPtr.Zero))
                {
                    throw new Win32Exception(Marshal.GetLastWin32Error(), "无法打开打印机：" + printerName);
                }
                DOC_INFO_1 doc = new DOC_INFO_1();
                doc.pDocName = "LabelTool Zebra Setup";
                doc.pDatatype = "RAW";
                if (!StartDocPrinter(hPrinter, 1, ref doc))
                {
                    throw new Win32Exception(Marshal.GetLastWin32Error(), "无法创建 Zebra 设置打印任务。");
                }
                try
                {
                    if (!StartPagePrinter(hPrinter))
                    {
                        throw new Win32Exception(Marshal.GetLastWin32Error(), "无法开始 Zebra 设置打印任务。");
                    }
                    byte[] bytes = Encoding.ASCII.GetBytes(data);
                    IntPtr ptr = Marshal.AllocHGlobal(bytes.Length);
                    try
                    {
                        Marshal.Copy(bytes, 0, ptr, bytes.Length);
                        int written;
                        if (!WritePrinter(hPrinter, ptr, bytes.Length, out written) || written != bytes.Length)
                        {
                            throw new Win32Exception(Marshal.GetLastWin32Error(), "无法向 Zebra 打印机发送速度和浓度设置。");
                        }
                    }
                    finally
                    {
                        Marshal.FreeHGlobal(ptr);
                        EndPagePrinter(hPrinter);
                    }
                }
                finally
                {
                    EndDocPrinter(hPrinter);
                }
            }
            finally
            {
                if (hPrinter != IntPtr.Zero) ClosePrinter(hPrinter);
            }
        }
    }
}
