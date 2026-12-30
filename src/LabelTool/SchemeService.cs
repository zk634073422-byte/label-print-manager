using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace LabelTool
{
    public class SchemeValidationResult
    {
        public string Status = "异常";
        public string Reason = "";
        public bool SettingsChanged;
        public int RequiredFields;
        public int MappedFields;
        public SheetData Data;
        public List<TemplateField> TemplateFields = new List<TemplateField>();
        public List<string> MissingFields = new List<string>();
    }

    /// <summary>
    /// Non-UI helpers shared by the manager pages.  Printing itself remains in
    /// the original MainForm workspace; these methods only validate catalogue
    /// entries and create previews/thumbnails.
    /// </summary>
    public static class SchemeService
    {
        private static readonly object BridgeLock = new object();

        public static string NormalizeFieldName(string value)
        {
            if (string.IsNullOrEmpty(value)) return "";
            StringBuilder sb = new StringBuilder(value.Length);
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                if (char.IsLetterOrDigit(c)) sb.Append(char.ToLowerInvariant(c));
            }
            return sb.ToString();
        }

        /// <summary>
        /// Fill mappings that were not explicitly set by the operator using a
        /// normalized field-name match.  Returns true when a mapping was added
        /// or corrected.
        /// </summary>
        public static bool AutoMap(AppSettings settings, SheetData data, List<TemplateField> fields)
        {
            if (settings == null || data == null || fields == null || string.IsNullOrEmpty(settings.TemplatePath)) return false;
            Dictionary<string, string> map = settings.GetMapping(settings.TemplatePath);
            Dictionary<string, string> normalizedColumns = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < data.Columns.Length; i++)
            {
                string n = NormalizeFieldName(data.Columns[i]);
                if (n.Length > 0 && !normalizedColumns.ContainsKey(n)) normalizedColumns[n] = data.Columns[i];
            }
            bool changed = false;
            for (int i = 0; i < fields.Count; i++)
            {
                TemplateField f = fields[i];
                if (f == null || string.IsNullOrEmpty(f.Name)) continue;
                string existing;
                bool mapped = map.TryGetValue(f.Name, out existing) && !string.IsNullOrEmpty(existing);
                if (mapped)
                {
                    bool found = false;
                    for (int c = 0; c < data.Columns.Length; c++)
                    {
                        if (string.Equals(data.Columns[c], existing, StringComparison.OrdinalIgnoreCase)) { found = true; break; }
                    }
                    if (found) continue;
                }
                string normalized = NormalizeFieldName(f.Name);
                string column;
                if (normalized.Length > 0 && normalizedColumns.TryGetValue(normalized, out column))
                {
                    map[f.Name] = column;
                    changed = true;
                }
            }
            return changed;
        }

        public static SchemeValidationResult Validate(SchemeRecord scheme, AppSettings settings)
        {
            SchemeValidationResult result = new SchemeValidationResult();
            if (scheme == null || settings == null) { result.Reason = "配置为空"; return result; }
            if (!scheme.Enabled) { result.Status = "停用"; result.Reason = "方案已停用"; return result; }
            string excel = settings.ExcelPath ?? "";
            string template = settings.TemplatePath ?? "";
            if (excel.Length == 0 || !File.Exists(excel))
            {
                result.Status = "Excel缺失";
                result.Reason = excel.Length == 0 ? "尚未选择 Excel 数据库" : "Excel 数据库文件不存在：" + excel;
                return result;
            }
            if (template.Length == 0 || !File.Exists(template))
            {
                result.Status = "模板缺失";
                result.Reason = template.Length == 0 ? "尚未选择 BarTender 模板" : "BarTender 模板文件不存在：" + template;
                return result;
            }
            try
            {
                SheetData data = ExcelReader.Read(excel, settings.SheetName, true);
                result.Data = data;
                if (data.Rows.Count == 0)
                {
                    result.Status = "异常";
                    result.Reason = "Excel 数据库没有数据行";
                    return result;
                }
                string printer = string.IsNullOrEmpty(settings.PrinterName) ? null : settings.PrinterName;
                result.TemplateFields = SchemeAutomation.Open(template, printer) ?? new List<TemplateField>();
                bool changed = AutoMap(settings, data, result.TemplateFields);
                result.SettingsChanged = changed;
                if (changed)
                {
                    // Persist the auto mapping immediately; it is part of the scheme.
                    ManagerStore.SaveSchemeSettings(scheme, settings, false);
                }
                List<string> missing = new List<string>();
                int required = 0;
                int mapped = 0;
                Dictionary<string, string> map = settings.GetMapping(template);
                for (int i = 0; i < result.TemplateFields.Count; i++)
                {
                    TemplateField field = result.TemplateFields[i];
                    if (field == null || string.IsNullOrEmpty(field.Name) || !field.Used) continue;
                    required++;
                    string col;
                    if (map.TryGetValue(field.Name, out col) && !string.IsNullOrEmpty(col) && ColumnExists(data, col))
                    {
                        mapped++;
                    }
                    else
                    {
                        missing.Add(field.Name);
                    }
                }
                result.RequiredFields = required;
                result.MappedFields = mapped;
                result.MissingFields = missing;
                if (missing.Count > 0)
                {
                    result.Status = "字段不匹配";
                    result.Reason = missing.Count + " 个模板字段未匹配数据列：" + string.Join("、", missing.ToArray());
                }
                else
                {
                    result.Status = "正常";
                    result.Reason = required == 0 ? "模板没有命名字段，将按模板默认值打印" : "字段映射 " + mapped + "/" + required;
                }
            }
            catch (BridgeException ex)
            {
                result.Status = "异常";
                result.Reason = "模板打开失败：" + ex.Message;
            }
            catch (Exception ex)
            {
                result.Status = "异常";
                result.Reason = ex.Message;
            }
            return result;
        }

        private static bool ColumnExists(SheetData data, string name)
        {
            for (int i = 0; i < data.Columns.Length; i++)
            {
                if (string.Equals(data.Columns[i], name, StringComparison.OrdinalIgnoreCase)) return true;
            }
            return false;
        }

        public static string ExtractTemplateSize(string templatePath)
        {
            string name = Path.GetFileNameWithoutExtension(templatePath ?? "");
            Match m = Regex.Match(name, @"(?<!\d)(\d{2,4})\s*[xX×]\s*(\d{2,4})(?!\d)");
            if (m.Success) return m.Groups[1].Value + " × " + m.Groups[2].Value + " mm";
            return "尺寸未设置";
        }
    }
}
