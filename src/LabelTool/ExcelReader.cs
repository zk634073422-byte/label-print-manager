using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;
using NPOI.SS.UserModel;

namespace LabelTool
{
    /// <summary>
    /// Fast, Office/WPS-independent Excel reader.
    /// Reads cached cell values only (never evaluates formulas), so it opens the file
    /// without recalculating the workbook. Simple TODAY()/NOW() formulas are filled
    /// with the current date/time by the application itself.
    /// </summary>
    public static class ExcelReader
    {
        private static readonly Regex TextTodayRegex = new Regex(
            "^TEXT\\s*\\(\\s*(TODAY|NOW)\\s*\\(\\s*\\)\\s*,\\s*\"((?:[^\"]|\"\")*)\"\\s*\\)$",
            RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.Compiled);
        private static readonly Regex BareTodayRegex = new Regex(
            "^(TODAY|NOW)\\s*\\(\\s*\\)$",
            RegexOptions.IgnoreCase);

        public static SheetData Read(string path, string preferredSheet, bool useCurrentDateForFormula)
        {
            Stopwatch sw = Stopwatch.StartNew();
            SheetData data = new SheetData();
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                IWorkbook wb = WorkbookFactory.Create(fs);
                try
                {
                    int sheetCount = wb.NumberOfSheets;
                    for (int i = 0; i < sheetCount; i++)
                    {
                        data.SheetNames.Add(wb.GetSheetName(i));
                    }

                    ISheet sheet = null;
                    if (!string.IsNullOrEmpty(preferredSheet))
                    {
                        sheet = wb.GetSheet(preferredSheet);
                    }
                    if (sheet == null)
                    {
                        sheet = FindFirstDataSheet(wb);
                    }
                    if (sheet == null)
                    {
                        throw new Exception("这个 Excel 文件里没有找到带数据的表格。");
                    }

                    data.SheetName = sheet.SheetName;
                    ReadSheet(sheet, data, useCurrentDateForFormula, DateTime.Now);
                }
                finally
                {
                    try { wb.Close(); } catch { }
                }
            }
            sw.Stop();
            data.ElapsedMs = sw.ElapsedMilliseconds;
            return data;
        }

        private static ISheet FindFirstDataSheet(IWorkbook wb)
        {
            ISheet fallback = null;
            for (int i = 0; i < wb.NumberOfSheets; i++)
            {
                ISheet sh = wb.GetSheetAt(i);
                if (sh == null) continue;
                if (fallback == null) fallback = sh;
                int last = sh.LastRowNum;
                for (int r = 0; r <= last; r++)
                {
                    IRow row = sh.GetRow(r);
                    if (row == null) continue;
                    int count = 0;
                    for (int c = 0; c < row.LastCellNum; c++)
                    {
                        ICell cell = row.GetCell(c);
                        if (IsNonEmpty(cell))
                        {
                            count++;
                            if (count >= 2)
                            {
                                return sh;
                            }
                        }
                    }
                }
            }
            return fallback;
        }

        private static void ReadSheet(ISheet sheet, SheetData data, bool useCurrentDateForFormula, DateTime now)
        {
            int lastRow = sheet.LastRowNum;
            int headerRowIndex = -1;
            for (int r = 0; r <= lastRow; r++)
            {
                IRow row = sheet.GetRow(r);
                if (row == null) continue;
                int count = 0;
                for (int c = 0; c < row.LastCellNum; c++)
                {
                    if (IsNonEmpty(row.GetCell(c)))
                    {
                        count++;
                        if (count >= 2)
                        {
                            headerRowIndex = r;
                            break;
                        }
                    }
                }
                if (headerRowIndex >= 0) break;
            }

            if (headerRowIndex < 0)
            {
                // One-column sheets are unusual, but accept them.
                for (int r = 0; r <= lastRow; r++)
                {
                    IRow row = sheet.GetRow(r);
                    if (row == null) continue;
                    bool hasAny = false;
                    for (int c = 0; c < row.LastCellNum; c++)
                    {
                        if (IsNonEmpty(row.GetCell(c))) { hasAny = true; break; }
                    }
                    if (hasAny) { headerRowIndex = r; break; }
                }
            }
            if (headerRowIndex < 0)
            {
                throw new Exception("这个工作表是空的。");
            }

            IRow headerRow = sheet.GetRow(headerRowIndex);
            List<int> colIndexes = new List<int>();
            List<string> headerNames = new List<string>();
            if (headerRow != null)
            {
                for (int c = 0; c < headerRow.LastCellNum; c++)
                {
                    ICell cell = headerRow.GetCell(c);
                    if (!IsNonEmpty(cell)) continue;
                    string name = CellToString(cell, now, useCurrentDateForFormula).Trim();
                    if (name.Length == 0) continue;
                    colIndexes.Add(c);
                    headerNames.Add(name);
                }
            }
            if (headerNames.Count == 0)
            {
                throw new Exception("没有找到表头行。请确认 Excel 第一行是列名。");
            }

            // Make duplicate column names unique.
            List<string> used = new List<string>();
            for (int i = 0; i < headerNames.Count; i++)
            {
                string baseName = headerNames[i];
                string name = baseName;
                int suffix = 2;
                while (used.Contains(name))
                {
                    name = baseName + "_" + suffix;
                    suffix++;
                }
                used.Add(name);
                headerNames[i] = name;
            }

            data.Columns = headerNames.ToArray();
            data.HeaderRowIndex = headerRowIndex + 1;
            int colCount = colIndexes.Count;

            for (int r = headerRowIndex + 1; r <= lastRow; r++)
            {
                IRow row = sheet.GetRow(r);
                if (row == null) continue;
                string[] values = new string[colCount];
                bool any = false;
                for (int i = 0; i < colCount; i++)
                {
                    ICell cell = row.GetCell(colIndexes[i]);
                    string val = CellToString(cell, now, useCurrentDateForFormula);
                    values[i] = val;
                    if (!string.IsNullOrEmpty(val)) any = true;
                }
                if (!any) continue;
                RowData rd = new RowData();
                rd.Values = values;
                rd.SourceRowIndex = r + 1;
                data.Rows.Add(rd);
            }
            data.SourceRowCount = data.Rows.Count;
        }

        private static bool IsNonEmpty(ICell cell)
        {
            if (cell == null) return false;
            switch (cell.CellType)
            {
                case CellType.Blank:
                    return false;
                case CellType.String:
                    return !string.IsNullOrEmpty(cell.StringCellValue);
                case CellType.Formula:
                    return true;
                case CellType.Boolean:
                    return true;
                case CellType.Numeric:
                    return true;
                case CellType.Error:
                    return false;
                default:
                    return false;
            }
        }

        private static string CellToString(ICell cell, DateTime now, bool useCurrentDateForFormula)
        {
            if (cell == null) return "";
            try
            {
                CellType type = cell.CellType;
                if (type == CellType.Formula)
                {
                    string formula = null;
                    try { formula = cell.CellFormula; } catch { }
                    if (useCurrentDateForFormula && !string.IsNullOrEmpty(formula))
                    {
                        string computed;
                        if (TryEvaluateDateFormula(formula, cell, now, out computed))
                        {
                            return computed;
                        }
                    }

                    CellType cachedType = cell.CachedFormulaResultType;
                    if (cachedType == CellType.Numeric)
                    {
                        double num = cell.NumericCellValue;
                        return FormatNumeric(cell, num);
                    }
                    if (cachedType == CellType.String)
                    {
                        return cell.StringCellValue ?? "";
                    }
                    if (cachedType == CellType.Boolean)
                    {
                        return cell.BooleanCellValue ? "TRUE" : "FALSE";
                    }
                    return "";
                }

                switch (type)
                {
                    case CellType.Numeric:
                        return FormatNumeric(cell, cell.NumericCellValue);
                    case CellType.String:
                        return cell.StringCellValue ?? "";
                    case CellType.Boolean:
                        return cell.BooleanCellValue ? "TRUE" : "FALSE";
                    case CellType.Blank:
                    case CellType.Error:
                    case CellType.Unknown:
                        return "";
                    default:
                        return "";
                }
            }
            catch
            {
                return "";
            }
        }

        private static string FormatNumeric(ICell cell, double value)
        {
            string format = GetFormatString(cell);
            bool isDate = false;
            try { isDate = DateUtil.IsCellDateFormatted(cell); } catch { isDate = false; }
            if (!isDate && LooksLikeDateFormat(format)) isDate = true;

            if (isDate)
            {
                DateTime dt;
                try { dt = DateUtil.GetJavaDate(value); }
                catch { dt = DateTime.FromOADate(value); }
                string net = ExcelDateFormatToNet(format);
                if (string.IsNullOrEmpty(net)) net = "yyyy-MM-dd";
                try { return dt.ToString(net, CultureInfo.InvariantCulture); }
                catch { return dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture); }
            }

            string numericFormat = SanitizeNumericFormat(format);
            if (numericFormat.Length > 0)
            {
                try { return value.ToString(numericFormat, CultureInfo.InvariantCulture); }
                catch { }
            }
            return GeneralNumber(value);
        }

        private static string GeneralNumber(double value)
        {
            if (Math.Abs(value) < 1e15 && value == Math.Truncate(value))
            {
                return value.ToString("0", CultureInfo.InvariantCulture);
            }
            return value.ToString("0.###############", CultureInfo.InvariantCulture);
        }

        private static string GetFormatString(ICell cell)
        {
            try
            {
                if (cell.CellStyle != null)
                {
                    string f = cell.CellStyle.GetDataFormatString();
                    return f ?? "";
                }
            }
            catch { }
            return "";
        }

        private static bool TryEvaluateDateFormula(string formula, ICell cell, DateTime now, out string result)
        {
            result = null;
            string f = formula.Trim();
            if (f.StartsWith("=")) f = f.Substring(1).Trim();

            Match m = TextTodayRegex.Match(f);
            if (m.Success)
            {
                DateTime dt = string.Equals(m.Groups[1].Value, "NOW", StringComparison.OrdinalIgnoreCase) ? now : now.Date;
                string excelFmt = m.Groups[2].Value.Replace("\"\"", "\"");
                string net = ExcelDateFormatToNet(excelFmt);
                if (net.Length == 0) net = "yyyy-MM-dd";
                try { result = dt.ToString(net, CultureInfo.InvariantCulture); }
                catch { result = dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture); }
                return true;
            }

            Match m2 = BareTodayRegex.Match(f);
            if (m2.Success)
            {
                DateTime dt = string.Equals(m2.Groups[1].Value, "NOW", StringComparison.OrdinalIgnoreCase) ? now : now.Date;
                string fmt = GetFormatString(cell);
                string net = ExcelDateFormatToNet(fmt);
                if (string.IsNullOrEmpty(net))
                {
                    net = string.Equals(m2.Groups[1].Value, "NOW", StringComparison.OrdinalIgnoreCase) ? "yyyy-MM-dd HH:mm:ss" : "yyyy-MM-dd";
                }
                try { result = dt.ToString(net, CultureInfo.InvariantCulture); }
                catch { result = dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture); }
                return true;
            }
            return false;
        }

        private static bool LooksLikeDateFormat(string format)
        {
            if (string.IsNullOrEmpty(format)) return false;
            string f = StripQuotedAndBrackets(format.ToLowerInvariant());
            if (f == "general" || f.Length == 0) return false;
            return f.IndexOf('y') >= 0 || f.IndexOf('d') >= 0;
        }

        private static string StripQuotedAndBrackets(string f)
        {
            System.Text.StringBuilder sb = new System.Text.StringBuilder();
            bool inQuote = false;
            for (int i = 0; i < f.Length; i++)
            {
                char c = f[i];
                if (c == '"') { inQuote = !inQuote; continue; }
                if (!inQuote && c == '[')
                {
                    while (i < f.Length && f[i] != ']') i++;
                    continue;
                }
                if (!inQuote && c == '\\' && i + 1 < f.Length)
                {
                    i++;
                    continue;
                }
                if (!inQuote) sb.Append(c);
            }
            return sb.ToString();
        }

        private static string SanitizeNumericFormat(string format)
        {
            if (string.IsNullOrEmpty(format)) return "";
            if (string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase)) return "";
            if (format.Trim() == "@") return "";
            int semi = format.IndexOf(';');
            if (semi >= 0) format = format.Substring(0, semi);

            System.Text.StringBuilder sb = new System.Text.StringBuilder();
            bool inQuote = false;
            for (int i = 0; i < format.Length; i++)
            {
                char c = format[i];
                if (inQuote)
                {
                    if (c == '"') inQuote = false;
                    else sb.Append(c);
                    continue;
                }
                if (c == '"') { inQuote = true; continue; }
                if (c == '[')
                {
                    while (i < format.Length && format[i] != ']') i++;
                    continue;
                }
                if (c == '\\' && i + 1 < format.Length)
                {
                    sb.Append(format[i + 1]);
                    i++;
                    continue;
                }
                if (c == '_' || c == '*')
                {
                    i++;
                    continue;
                }
                sb.Append(c);
            }
            return sb.ToString().Trim();
        }

        private static string ExcelDateFormatToNet(string format)
        {
            if (string.IsNullOrEmpty(format)) return "";
            string f = format;
            if (f.IndexOf(';') >= 0) f = f.Substring(0, f.IndexOf(';'));

            bool hasAmPm = Regex.IsMatch(f, "AM/PM|A/P", RegexOptions.IgnoreCase);
            f = Regex.Replace(f, "AM/PM", "\u0001", RegexOptions.IgnoreCase);
            f = Regex.Replace(f, "A/P", "\u0002", RegexOptions.IgnoreCase);

            List<DateTok> tokens = TokenizeDateFormat(f);
            bool anyDate = false;
            for (int i = 0; i < tokens.Count; i++)
            {
                if (!tokens[i].Literal)
                {
                    anyDate = true;
                    break;
                }
            }
            if (!anyDate) return "";

            System.Text.StringBuilder sb = new System.Text.StringBuilder();
            for (int i = 0; i < tokens.Count; i++)
            {
                DateTok t = tokens[i];
                if (t.Literal)
                {
                    sb.Append(t.Raw);
                    continue;
                }
                bool minutes = false;
                if (t.Kind == 'm')
                {
                    char prev = PreviousKind(tokens, i);
                    char next = NextKind(tokens, i);
                    minutes = (prev == 'h' || next == 's');
                }
                char outChar = t.Kind;
                if (t.Kind == 'h' && !hasAmPm) outChar = 'H';
                if (t.Kind == 'm') outChar = minutes ? 'm' : 'M';
                if (t.Kind == 'a') outChar = 't';
                for (int k = 0; k < t.Count; k++) sb.Append(outChar);
            }
            return sb.ToString();
        }

        private static char PreviousKind(List<DateTok> tokens, int index)
        {
            for (int i = index - 1; i >= 0; i--)
            {
                if (!tokens[i].Literal) return tokens[i].Kind;
            }
            return ' ';
        }

        private static char NextKind(List<DateTok> tokens, int index)
        {
            for (int i = index + 1; i < tokens.Count; i++)
            {
                if (!tokens[i].Literal) return tokens[i].Kind;
            }
            return ' ';
        }

        private static List<DateTok> TokenizeDateFormat(string f)
        {
            List<DateTok> tokens = new List<DateTok>();
            System.Text.StringBuilder literal = new System.Text.StringBuilder();

            Action flushLiteral = delegate()
            {
                if (literal.Length > 0)
                {
                    DateTok lt = new DateTok();
                    lt.Literal = true;
                    lt.Raw = literal.ToString();
                    tokens.Add(lt);
                    literal.Length = 0;
                }
            };

            int i = 0;
            while (i < f.Length)
            {
                char c = f[i];
                if (c == '"')
                {
                    i++;
                    while (i < f.Length)
                    {
                        if (f[i] == '"')
                        {
                            if (i + 1 < f.Length && f[i + 1] == '"') { literal.Append('"'); i += 2; continue; }
                            i++;
                            break;
                        }
                        literal.Append(EscapeDateLiteralChar(f[i]));
                        i++;
                    }
                    continue;
                }
                if (c == '\\')
                {
                    if (i + 1 < f.Length)
                    {
                        literal.Append(EscapeDateLiteralChar(f[i + 1]));
                        i += 2;
                    }
                    else i++;
                    continue;
                }
                if (c == '[')
                {
                    while (i < f.Length && f[i] != ']') i++;
                    if (i < f.Length) i++;
                    continue;
                }
                if (c == '_' || c == '*')
                {
                    i += 2;
                    continue;
                }
                if (c == '\u0001' || c == '\u0002')
                {
                    flushLiteral();
                    DateTok at = new DateTok();
                    at.Kind = 'a';
                    at.Count = 2;
                    tokens.Add(at);
                    i++;
                    continue;
                }
                char lc = char.ToLowerInvariant(c);
                if (lc == 'y' || lc == 'd' || lc == 'h' || lc == 's' || lc == 'm')
                {
                    flushLiteral();
                    int start = i;
                    while (i < f.Length && char.ToLowerInvariant(f[i]) == lc) i++;
                    DateTok dt = new DateTok();
                    dt.Kind = lc;
                    dt.Count = i - start;
                    tokens.Add(dt);
                    continue;
                }
                literal.Append(EscapeDateLiteralChar(c));
                i++;
            }
            flushLiteral();
            return tokens;
        }

        private static string EscapeDateLiteralChar(char c)
        {
            if ((c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z'))
            {
                return "\\" + c;
            }
            if (c == '\\' || c == '"' || c == '%' || c == '\'')
            {
                return "\\" + c;
            }
            return c.ToString();
        }

        private class DateTok
        {
            public bool Literal;
            public string Raw;
            public char Kind;
            public int Count;
        }
    }
}
