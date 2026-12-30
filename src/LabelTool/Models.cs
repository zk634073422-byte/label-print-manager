using System;
using System.Collections.Generic;

namespace LabelTool
{
    public class RowData
    {
        public string[] Values;
        public bool Checked;
        public int SourceRowIndex;
        public bool[] Modified;
    }

    public class SheetData
    {
        public string[] Columns = new string[0];
        public List<RowData> Rows = new List<RowData>();
        public List<string> SheetNames = new List<string>();
        public string SheetName = "";
        public long ElapsedMs;
        public int HeaderRowIndex = 1;
        public int SourceRowCount;
    }

    public class TemplateField
    {
        public string Name;
        public string Value;
        public bool Used = true;
    }

    public class LicenseInfo
    {
        public bool Valid;
        public DateTime? Expiry;
        public string Error = "";
        public string Code = "";
    }

    public class ColumnLayoutItem
    {
        public string Name = "";
        public int Width;
        public bool Hidden;
        public bool Frozen;
    }

    public class AppSettings
    {
        public string ExcelPath = "";
        public string SheetName = "";
        public string TemplatePath = "";
        public string PrinterName = "";
        public string PrintSpeed = "";
        public string PrintDensity = "";
        public int DefaultCopies = 1;
        public bool DefaultCopiesEnabled = true;
        public bool ShowDefaultCopiesSetting = true;
        public bool FormulaCurrentDate = true;
        public string ZoomMode = "Fit";
        public string WindowBounds = "";
        public int MainSplitHeight = 0;
        public int TopSplitWidth = 0;
        public string SelectionMode = "Single";
        public string PrintPopupMode = "Confirm";
        public List<string> RecentTemplates = new List<string>();
        public Dictionary<string, PrinterDefaults> PrinterDefaults =
            new Dictionary<string, PrinterDefaults>(StringComparer.OrdinalIgnoreCase);
        public Dictionary<string, Dictionary<string, string>> Mappings =
            new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);
        public List<ColumnLayoutItem> ColumnLayout = new List<ColumnLayoutItem>();

        public void AddRecentTemplate(string path)
        {
            if (string.IsNullOrEmpty(path)) return;
            RecentTemplates.RemoveAll(delegate(string p) { return string.Equals(p, path, StringComparison.OrdinalIgnoreCase); });
            RecentTemplates.Insert(0, path);
            while (RecentTemplates.Count > 10) RecentTemplates.RemoveAt(RecentTemplates.Count - 1);
        }

        public Dictionary<string, string> GetMapping(string templatePath)
        {
            Dictionary<string, string> map;
            if (string.IsNullOrEmpty(templatePath)) return new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (!Mappings.TryGetValue(templatePath, out map))
            {
                map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                Mappings[templatePath] = map;
            }
            return map;
        }

        public PrinterDefaults GetPrinterDefaults(string printerName)
        {
            PrinterDefaults d;
            if (string.IsNullOrEmpty(printerName)) return new PrinterDefaults();
            if (!PrinterDefaults.TryGetValue(printerName, out d))
            {
                d = new PrinterDefaults();
                PrinterDefaults[printerName] = d;
            }
            return d;
        }
    }

    public class PrinterDefaults
    {
        public int? Speed;
        public int? Density;
    }
}
