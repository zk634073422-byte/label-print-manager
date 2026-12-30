using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace LabelTool
{
    public class PrintLogEntry
    {
        public DateTime Time = DateTime.Now;
        public string Operator = "";
        public string Template = "";
        public string TemplatePath = "";
        public string ExcelPath = "";
        public string Sheet = "";
        public string Printer = "";
        public string SelectedRows = "";
        public string RowCopies = "";
        public int TotalRows;
        public long TotalCopies;
        public int CompletedRows;
        public long CompletedCopies;
        public string Result = "";
        public string Error = "";
        public string Customer = "";
        public string CustomerCode = "";
        public string Scheme = "";
    }

    public static class PrintLog
    {
        private static readonly object Sync = new object();
        public const int MaxEntries = 20;
        private static string Header { get { return Localization.T("log.header"); } }

        public static string LogFilePath
        {
            get { return Path.Combine(AppPaths.LogsDir, "print_log.csv"); }
        }

        public static void Write(PrintLogEntry e)
        {
            if (e == null) return;
            try
            {
                lock (Sync)
                {
                    Directory.CreateDirectory(AppPaths.LogsDir);
                    string path = LogFilePath;
                    List<string> data = ReadDataLines(path);
                    StringBuilder line = new StringBuilder();
                    line.Append(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture)).Append(',');
                    line.Append(Csv(e.Operator)).Append(',');
                    line.Append(Csv(e.Template)).Append(',');
                    line.Append(Csv(e.TemplatePath)).Append(',');
                    line.Append(Csv(e.ExcelPath)).Append(',');
                    line.Append(Csv(e.Sheet)).Append(',');
                    line.Append(Csv(e.Printer)).Append(',');
                    line.Append(Csv(e.SelectedRows)).Append(',');
                    line.Append(Csv(e.RowCopies)).Append(',');
                    line.Append(e.TotalRows.ToString(CultureInfo.InvariantCulture)).Append(',');
                    line.Append(e.TotalCopies.ToString(CultureInfo.InvariantCulture)).Append(',');
                    line.Append(e.CompletedRows.ToString(CultureInfo.InvariantCulture)).Append(',');
                    line.Append(e.CompletedCopies.ToString(CultureInfo.InvariantCulture)).Append(',');
                    line.Append(Csv(e.Result)).Append(',');
                    line.Append(Csv(e.Error));
                    line.Append(',').Append(Csv(e.Customer));
                    line.Append(',').Append(Csv(e.CustomerCode));
                    line.Append(',').Append(Csv(e.Scheme));
                    data.Add(line.ToString());
                    if (data.Count > MaxEntries) data.RemoveRange(0, data.Count - MaxEntries);
                    WriteDataLines(path, data);
                }
            }
            catch (Exception ex)
            {
                AppPaths.Log("写入打印日志失败: " + ex.Message);
            }
        }

        private static List<string> ReadDataLines(string path)
        {
            List<string> data = new List<string>();
            if (!File.Exists(path)) return data;
            string[] lines = File.ReadAllLines(path, Encoding.UTF8);
            for (int i = 0; i < lines.Length; i++)
            {
                if (string.IsNullOrEmpty(lines[i])) continue;
                if (i == 0 && IsHeaderLine(lines[i])) continue;
                data.Add(lines[i]);
            }
            return data;
        }

        private static void WriteDataLines(string path, List<string> data)
        {
            StringBuilder sb = new StringBuilder();
            sb.Append(Header).Append("\r\n");
            for (int i = 0; i < data.Count; i++) sb.Append(data[i]).Append("\r\n");
            File.WriteAllText(path, sb.ToString(), new UTF8Encoding(true));
        }

        private static bool IsHeaderLine(string line)
        {
            if (string.IsNullOrEmpty(line)) return false;
            return line.StartsWith("时间,", StringComparison.Ordinal) ||
                   line.StartsWith("Time,", StringComparison.Ordinal) ||
                   line.IndexOf("Operator", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        /// <summary>Rewrite the CSV header in the current UI language, keeping all data rows.</summary>
        public static void RewriteHeader()
        {
            try
            {
                lock (Sync)
                {
                    string path = LogFilePath;
                    if (!File.Exists(path)) return;
                    List<string> data = ReadDataLines(path);
                    WriteDataLines(path, data);
                }
            }
            catch (Exception ex) { AppPaths.Log("重写打印日志表头失败: " + ex.Message); }
        }

        /// <summary>Trim an existing log to the newest 20 rows at startup.</summary>
        public static void TrimExisting()
        {
            try
            {
                lock (Sync)
                {
                    string path = LogFilePath;
                    if (!File.Exists(path)) return;
                    List<string> data = ReadDataLines(path);
                    if (data.Count <= MaxEntries) return;
                    data.RemoveRange(0, data.Count - MaxEntries);
                    WriteDataLines(path, data);
                }
            }
            catch (Exception ex) { AppPaths.Log("清理旧打印日志失败: " + ex.Message); }
        }

        public static string Csv(string text)
        {
            if (text == null) text = "";
            string s = text.Replace("\r", " ").Replace("\n", " ");
            if (s.IndexOfAny(new char[] { ',', '"' }) >= 0)
            {
                return "\"" + s.Replace("\"", "\"\"") + "\"";
            }
            return s;
        }

        /// <summary>Read all print log rows (used by the manager log page).</summary>
        public static List<PrintLogEntry> ReadAll()
        {
            List<PrintLogEntry> list = new List<PrintLogEntry>();
            try
            {
                string path = LogFilePath;
                if (!File.Exists(path)) return list;
                string[] lines = File.ReadAllLines(path, Encoding.UTF8);
                for (int i = 1; i < lines.Length; i++)
                {
                    if (string.IsNullOrEmpty(lines[i])) continue;
                    List<string> f = ParseCsvLine(lines[i]);
                    if (f.Count < 15) continue;
                    PrintLogEntry e = new PrintLogEntry();
                    DateTime time;
                    if (DateTime.TryParse(f[0], out time)) e.Time = time;
                    e.Operator = f[1];
                    e.Template = f[2];
                    e.TemplatePath = f[3];
                    e.ExcelPath = f[4];
                    e.Sheet = f[5];
                    e.Printer = f[6];
                    e.SelectedRows = f[7];
                    e.RowCopies = f[8];
                    int rows, crows;
                    if (int.TryParse(f[9], out rows)) e.TotalRows = rows;
                    long copies, ccopies;
                    if (long.TryParse(f[10], out copies)) e.TotalCopies = copies;
                    if (int.TryParse(f[11], out crows)) e.CompletedRows = crows;
                    if (long.TryParse(f[12], out ccopies)) e.CompletedCopies = ccopies;
                    e.Result = f[13];
                    e.Error = f[14];
                    if (f.Count >= 18)
                    {
                        e.Customer = f[15];
                        e.CustomerCode = f[16];
                        e.Scheme = f[17];
                    }
                    list.Add(e);
                }
            }
            catch (Exception ex) { AppPaths.Log("读取打印日志失败: " + ex.Message); }
            return list;
        }

        private static List<string> ParseCsvLine(string line)
        {
            List<string> result = new List<string>();
            if (line == null) line = "";
            bool quoted = false;
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < line.Length; i++)
            {
                char c = line[i];
                if (quoted)
                {
                    if (c == '"')
                    {
                        if (i + 1 < line.Length && line[i + 1] == '"') { sb.Append('"'); i++; }
                        else quoted = false;
                    }
                    else sb.Append(c);
                }
                else
                {
                    if (c == '"') quoted = true;
                    else if (c == ',') { result.Add(sb.ToString()); sb.Length = 0; }
                    else sb.Append(c);
                }
            }
            result.Add(sb.ToString());
            return result;
        }
    }
}
