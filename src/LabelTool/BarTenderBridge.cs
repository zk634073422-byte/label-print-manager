using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Xml;

namespace LabelTool
{
    public class BridgeException : Exception
    {
        public BridgeException(string message) : base(message) { }
    }

    public class PrintAttempt
    {
        public int PrintOutCode;
        public bool WatcherAvailable;
        public bool JobObserved;
    }

    /// <summary>
    /// Talks to BarTender through a persistent cscript bridge. The bridge holds one
    /// BarTender.Application COM instance so opening a template and exporting a
    /// preview stays fast. All methods are serialized.
    /// </summary>
    public class BarTenderBridge : IDisposable
    {
        private readonly object _sync = new object();
        private Process _proc;
        private BlockingCollection<string> _lines;
        private StringBuilder _err;
        private readonly string _requestPath;
        private readonly string _responsePath;
        private readonly string _instanceDir;
        private readonly string _scriptFile;
        private bool _disposed;
        private readonly List<int> _ownedBarTenderPids = new List<int>();
        private readonly List<string> _recentOutput = new List<string>();
        private readonly object _outputLock = new object();
        private static readonly UTF8Encoding Utf8NoBom = new UTF8Encoding(false);

        public BarTenderBridge()
        {
            AppPaths.EnsureDirectories();
            // Each bridge gets its own request/response/script directory.
            // A warm manager bridge and the workspace bridge (or a background
            // shutdown) must never overwrite each other's request files.
            string root = AppPaths.BridgeDir;
            _instanceDir = Path.Combine(root, "i" + Guid.NewGuid().ToString("N").Substring(0, 12));
            Directory.CreateDirectory(_instanceDir);
            _scriptFile = Path.Combine(_instanceDir, "BarTenderBridge.vbs");
            _requestPath = Path.Combine(_instanceDir, "bt_request.xml");
            _responsePath = Path.Combine(_instanceDir, "bt_response.xml");
        }

        public bool IsRunning
        {
            get { return _proc != null && !_proc.HasExited; }
        }

        /// <summary>
        /// Stops the hidden BarTender automation process so the template file is
        /// released before it is opened in the BarTender Designer for editing.
        /// The bridge starts again automatically on the next operation.
        /// </summary>
        public void Shutdown()
        {
            lock (_sync)
            {
                if (_disposed) return;
                StopProcess(false);
                AppPaths.Log("BarTender bridge stopped.");
            }
        }

        public List<TemplateField> Open(string template, string printer)
        {
            lock (_sync)
            {
                string xml = BuildRequest("open", template, printer, null, 1, null);
                XmlDocument resp = Send(xml, 30000);
                return ReadFields(resp);
            }
        }

        public void Preview(string template, string printer, List<TemplateField> fields, string outputPath)
        {
            lock (_sync)
            {
                string xml = BuildRequest("preview", template, printer, outputPath, 1, fields);
                Send(xml, 60000);
            }
        }

        public PrintAttempt Print(string template, string printer, List<TemplateField> fields, int copies)
        {
            return Print(template, printer, fields, copies, 1);
        }

        public PrintAttempt Print(string template, string printer, List<TemplateField> fields, int copies, int serialCount)
        {
            lock (_sync)
            {
                PrintJobWatcher watcher = PrintJobWatcher.TryStart(printer);
                try
                {
                    string xml = BuildRequest("print", template, printer, null, copies, serialCount, fields);
                    XmlDocument resp = Send(xml, 300000);
                    PrintAttempt attempt = new PrintAttempt();
                    attempt.WatcherAvailable = watcher != null && watcher.Available;
                    int code;
                    string codeText = ReadRootAttr(resp, "printOut");
                    if (int.TryParse(codeText, out code)) attempt.PrintOutCode = code;
                    if (attempt.WatcherAvailable)
                    {
                        attempt.JobObserved = watcher.WaitForObservation(600);
                    }
                    return attempt;
                }
                finally
                {
                    if (watcher != null) watcher.Dispose();
                }
            }
        }

        private XmlDocument Send(string requestXml, int timeoutMs)
        {
            EnsureStarted();
            try
            {
                try { if (File.Exists(_responsePath)) File.Delete(_responsePath); } catch { }
                File.WriteAllText(_requestPath, requestXml, Utf8NoBom);
                _proc.StandardInput.WriteLine("RUN");
                _proc.StandardInput.Flush();
            }
            catch (Exception ex)
            {
                StopProcess(true);
                throw new BridgeException("无法与 BarTender 桥接脚本通信：" + ex.Message);
            }

            DateTime deadline = DateTime.UtcNow.AddMilliseconds(timeoutMs);
            string status = null;
            while (DateTime.UtcNow < deadline)
            {
                string line = TakeLine(deadline);
                if (line == "OK") { status = "OK"; break; }
                if (line == "ERR") { status = "ERR"; break; }
                if (line.StartsWith("FATAL:"))
                {
                    StopProcess(true);
                    throw new BridgeException("BarTender 桥接启动失败：" + line.Substring(6));
                }
                if (line.Length > 0) AppPaths.Log("Bridge output: " + line);
            }
            if (status == null)
            {
                StopProcess(true);
                throw new BridgeException("BarTender 操作超时。");
            }

            XmlDocument resp = new XmlDocument();
            try
            {
                DateTime waitUntil = DateTime.UtcNow.AddMilliseconds(1500);
                while (!File.Exists(_responsePath) && DateTime.UtcNow < waitUntil)
                {
                    System.Threading.Thread.Sleep(30);
                }
                if (!File.Exists(_responsePath))
                {
                    AppPaths.Log("Bridge response missing: " + _responsePath + " status=" + status);
                    string extra = GetRecentOutputText();
                    string errText = "";
                    try { if (_err != null) errText = _err.ToString(); } catch { }
                    StopProcess(true);
                    throw new BridgeException("BarTender 未返回结果文件（status=" + status + "）。" +
                                              (extra.Length > 0 ? "\r\n最近桥接输出：\r\n" + extra : "") +
                                              (errText.Length > 0 ? "\r\n桥接错误输出：\r\n" + errText : ""));
                }
                resp.Load(_responsePath);
            }
            catch (BridgeException)
            {
                throw;
            }
            catch (Exception ex)
            {
                StopProcess(true);
                throw new BridgeException("无法读取 BarTender 返回结果：" + ex.Message);
            }

            string rm = ReadRootAttr(resp, "ok");
            string err = ReadRootAttr(resp, "error");
            if (status != "OK" || rm != "1")
            {
                if (string.IsNullOrEmpty(err)) err = "BarTender 操作失败。";
                AppPaths.Log("Bridge error: " + err);
                throw new BridgeException(err);
            }
            return resp;
        }

        private string TakeLine(DateTime deadline)
        {
            while (DateTime.UtcNow < deadline)
            {
                string line;
                int wait = (int)Math.Max(0, Math.Min(150, (deadline - DateTime.UtcNow).TotalMilliseconds));
                if (_lines.TryTake(out line, wait))
                {
                    return (line ?? "").Trim();
                }
                if (_proc != null && _proc.HasExited)
                {
                    if (_lines.TryTake(out line, 200)) return (line ?? "").Trim();
                    string err = "";
                    try { if (_err != null) err = _err.ToString(); } catch { }
                    string recent = GetRecentOutputText();
                    StopProcess(false);
                    throw new BridgeException("BarTender 桥接脚本已退出。" +
                                              (recent.Length > 0 ? "\r\n最近输出：\r\n" + recent : "") +
                                              (err.Length > 0 ? "\r\n" + err : ""));
                }
            }
            throw new BridgeException("BarTender 操作超时。");
        }

        private void EnsureStarted()
        {
            if (_proc != null && !_proc.HasExited) return;
            StopProcess(false);
            StartProcess();
        }

        private void StartProcess()
        {
            if (!File.Exists(AppPaths.BridgeScript))
            {
                throw new BridgeException("找不到 BarTender 桥接脚本：" + AppPaths.BridgeScript);
            }
            List<int> beforePids = null;
            try
            {
                beforePids = GetBarTenderProcessIds();
                lock (_outputLock) { _recentOutput.Clear(); }
                string cscript = FindCscript();
                Directory.CreateDirectory(_instanceDir);
                File.Copy(AppPaths.BridgeScript, _scriptFile, true);
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = cscript;
                psi.Arguments = "//nologo //B \"" + _scriptFile + "\" \"" + _requestPath + "\" \"" + _responsePath + "\"";
                psi.WorkingDirectory = _instanceDir;
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.RedirectStandardInput = true;
                psi.RedirectStandardOutput = true;
                psi.RedirectStandardError = true;
                psi.WindowStyle = ProcessWindowStyle.Hidden;

                _lines = new BlockingCollection<string>();
                _err = new StringBuilder();
                Process p = new Process();
                p.StartInfo = psi;
                p.OutputDataReceived += delegate(object s, DataReceivedEventArgs e)
                {
                    if (e.Data != null)
                    {
                        RememberOutput(e.Data);
                        try { _lines.Add(e.Data); } catch { }
                    }
                };
                p.ErrorDataReceived += delegate(object s, DataReceivedEventArgs e)
                {
                    if (e.Data != null) { try { _err.AppendLine(e.Data); } catch { } }
                };
                p.Start();
                _proc = p;
                p.BeginOutputReadLine();
                p.BeginErrorReadLine();
                AppPaths.Log("Bridge dir=" + _instanceDir + " script=" + _scriptFile + " request=" + _requestPath);

                DateTime deadline = DateTime.UtcNow.AddMilliseconds(20000);
                while (DateTime.UtcNow < deadline)
                {
                    string line = TakeLine(deadline);
                    if (line == "READY")
                    {
                        CaptureNewBarTenderProcesses(beforePids);
                        AppPaths.Log("BarTender bridge started.");
                        return;
                    }
                    if (line.StartsWith("FATAL:"))
                    {
                        CaptureNewBarTenderProcesses(beforePids);
                        string err = line.Substring(6);
                        StopProcess(true);
                        throw new BridgeException("BarTender 启动失败：" + err);
                    }
                }
                StopProcess(true);
                throw new BridgeException("BarTender 启动超时。");
            }
            catch (BridgeException)
            {
                throw;
            }
            catch (Exception ex)
            {
                try { if (beforePids != null) CaptureNewBarTenderProcesses(beforePids); } catch { }
                StopProcess(true);
                throw new BridgeException("无法启动 BarTender 桥接：" + ex.Message);
            }
        }

        private static string FindCscript()
        {
            string win = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
            string wow = Path.Combine(win, @"SysWOW64\cscript.exe");
            if (File.Exists(wow)) return wow;
            return Path.Combine(win, @"System32\cscript.exe");
        }

        private void StopProcess(bool force)
        {
            try
            {
                if (_proc != null)
                {
                    if (!_proc.HasExited)
                    {
                        if (!force)
                        {
                            try
                            {
                                _proc.StandardInput.WriteLine("QUIT");
                                _proc.StandardInput.Flush();
                                _proc.StandardInput.Close();
                            }
                            catch { }
                            try { _proc.WaitForExit(4000); } catch { }
                        }
                        if (!_proc.HasExited)
                        {
                            try { _proc.Kill(); } catch { }
                            try { _proc.WaitForExit(2000); } catch { }
                        }
                    }
                    try { _proc.Dispose(); } catch { }
                }
            }
            catch { }
            _proc = null;
            _lines = null;
            _err = null;
            EnsureOwnedBarTenderStopped(force);
            try { if (Directory.Exists(_instanceDir)) Directory.Delete(_instanceDir, true); } catch { }
        }

        private static List<int> GetBarTenderProcessIds()
        {
            List<int> ids = new List<int>();
            try
            {
                Process[] procs = Process.GetProcessesByName("BarTend");
                for (int i = 0; i < procs.Length; i++)
                {
                    try
                    {
                        if (procs[i].MainWindowHandle == IntPtr.Zero) ids.Add(procs[i].Id);
                    }
                    catch { }
                    finally
                    {
                        try { procs[i].Dispose(); } catch { }
                    }
                }
            }
            catch { }
            return ids;
        }

        private void CaptureNewBarTenderProcesses(List<int> beforePids)
        {
            List<int> now = GetBarTenderProcessIds();
            for (int i = 0; i < now.Count; i++)
            {
                int id = now[i];
                if (!beforePids.Contains(id) && !_ownedBarTenderPids.Contains(id))
                {
                    _ownedBarTenderPids.Add(id);
                }
            }
        }

        private static bool IsProcessAlive(int pid)
        {
            try
            {
                using (Process p = Process.GetProcessById(pid))
                {
                    if (p.HasExited) return false;
                    return string.Equals(p.ProcessName, "BarTend", StringComparison.OrdinalIgnoreCase);
                }
            }
            catch { return false; }
        }

        private void EnsureOwnedBarTenderStopped(bool force)
        {
            if (_ownedBarTenderPids.Count == 0) return;
            List<int> pids = new List<int>(_ownedBarTenderPids);
            _ownedBarTenderPids.Clear();
            DateTime deadline = DateTime.UtcNow.AddMilliseconds(force ? 600 : 1800);
            while (DateTime.UtcNow < deadline)
            {
                bool any = false;
                for (int i = 0; i < pids.Count; i++)
                {
                    if (IsProcessAlive(pids[i])) { any = true; break; }
                }
                if (!any) return;
                System.Threading.Thread.Sleep(80);
            }
            for (int i = 0; i < pids.Count; i++)
            {
                if (!IsProcessAlive(pids[i])) continue;
                try
                {
                    using (Process p = Process.GetProcessById(pids[i]))
                    {
                        if (!p.HasExited)
                        {
                            p.Kill();
                            try { p.WaitForExit(1500); } catch { }
                        }
                    }
                    AppPaths.Log("Cleaned up hidden BarTender process PID=" + pids[i]);
                }
                catch { }
            }
        }

        private void RememberOutput(string line)
        {
            try
            {
                lock (_outputLock)
                {
                    _recentOutput.Add(line ?? "");
                    if (_recentOutput.Count > 30) _recentOutput.RemoveAt(0);
                }
            }
            catch { }
        }

        private string GetRecentOutputText()
        {
            try
            {
                lock (_outputLock)
                {
                    return string.Join("\r\n", _recentOutput.ToArray());
                }
            }
            catch { return ""; }
        }

        public void Dispose()
        {
            lock (_sync)
            {
                if (_disposed) return;
                _disposed = true;
                StopProcess(false);
                AppPaths.Log("BarTender bridge disposed.");
            }
        }

        private static List<TemplateField> ReadFields(XmlDocument resp)
        {
            List<TemplateField> list = new List<TemplateField>();
            XmlNodeList nodes = resp.SelectNodes("/Response/Fields/Field");
            if (nodes == null) return list;
            foreach (XmlNode n in nodes)
            {
                XmlElement e = n as XmlElement;
                if (e == null) continue;
                TemplateField f = new TemplateField();
                f.Name = NormalizeFieldName(e.GetAttribute("name"));
                f.Value = e.GetAttribute("value");
                f.Used = !string.Equals(e.GetAttribute("used"), "0", StringComparison.OrdinalIgnoreCase);
                list.Add(f);
            }
            return list;
        }

        private static string NormalizeFieldName(string name)
        {
            if (name == null) return "";
            return name.Replace("\r\n", "\n").Replace("\r", "\n");
        }

        private static string ReadRootAttr(XmlDocument doc, string name)
        {
            if (doc == null || doc.DocumentElement == null) return "";
            return doc.DocumentElement.GetAttribute(name);
        }

        private static string BuildRequest(string command, string template, string printer, string output, int copies, List<TemplateField> fields)
        {
            return BuildRequest(command, template, printer, output, copies, 1, fields);
        }

        private static string BuildRequest(string command, string template, string printer, string output, int copies, int serialCount, List<TemplateField> fields)
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"utf-8\"?><Request>");
            sb.Append("<Command>").Append(X(command)).Append("</Command>");
            if (template != null) sb.Append("<Template>").Append(X(template)).Append("</Template>");
            if (printer != null) sb.Append("<Printer>").Append(X(printer)).Append("</Printer>");
            if (output != null) sb.Append("<Output>").Append(X(output)).Append("</Output>");
            sb.Append("<Copies>").Append(copies).Append("</Copies>");
            sb.Append("<SerialCount>").Append(Math.Max(1, serialCount)).Append("</SerialCount>");
            if (fields != null)
            {
                sb.Append("<Fields>");
                foreach (TemplateField f in fields)
                {
                    sb.Append("<Field name=\"").Append(XA(f.Name)).Append("\">").Append(X(f.Value)).Append("</Field>");
                }
                sb.Append("</Fields>");
            }
            sb.Append("</Request>");
            return sb.ToString();
        }

        private static string CleanXml(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            StringBuilder sb = new StringBuilder(s.Length);
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                if (c == '\t' || c == '\n' || c == '\r') { sb.Append(c); continue; }
                if (c < 0x20) continue;
                if (char.IsSurrogate(c)) continue;
                sb.Append(c);
            }
            return sb.ToString();
        }

        private static string X(string s)
        {
            s = CleanXml(s);
            return s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");
        }

        private static string XA(string s)
        {
            s = CleanXml(s);
            // XML attribute-value normalization turns literal CR/LF/TAB into
            // spaces. Field names in some templates contain line breaks, so
            // encode them as character references to preserve the exact name.
            return s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;")
                    .Replace("\"", "&quot;").Replace("'", "&apos;")
                    .Replace("\r", "&#13;").Replace("\n", "&#10;").Replace("\t", "&#9;");
        }
    }
}
