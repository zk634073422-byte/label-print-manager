using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Xml;

namespace LabelTool
{
    public static class SettingsStore
    {
        public static AppSettings Load()
        {
            return Load(AppPaths.SettingsFile, true);
        }

        public static AppSettings LoadFile(string path)
        {
            return Load(path, false);
        }

        private static AppSettings Load(string path, bool allowMigration)
        {
            AppSettings s = new AppSettings();
            try
            {
                if (string.IsNullOrEmpty(path)) path = AppPaths.SettingsFile;
                if (File.Exists(path))
                {
                    XmlDocument doc = new XmlDocument();
                    doc.Load(path);
                    XmlElement root = doc.DocumentElement;
                    if (root != null)
                    {
                        s.ExcelPath = GetText(root, "ExcelPath", s.ExcelPath);
                        s.SheetName = GetText(root, "SheetName", s.SheetName);
                        s.TemplatePath = GetText(root, "TemplatePath", s.TemplatePath);
                        s.PrinterName = GetText(root, "PrinterName", s.PrinterName);
                        s.PrintSpeed = GetText(root, "PrintSpeed", s.PrintSpeed);
                        s.PrintDensity = GetText(root, "PrintDensity", s.PrintDensity);
                        string copies = GetText(root, "DefaultCopies", "");
                        if (copies.Length == 0) copies = GetText(root, "BatchQuantity", "1");
                        int copiesValue;
                        if (int.TryParse(copies, out copiesValue) && copiesValue > 0) s.DefaultCopies = copiesValue;
                        string defaultCopiesEnabled = GetText(root, "DefaultCopiesEnabled", "True");
                        s.DefaultCopiesEnabled = !string.Equals(defaultCopiesEnabled, "False", StringComparison.OrdinalIgnoreCase);
                        string showDefaultCopiesSetting = GetText(root, "ShowDefaultCopiesSetting", "True");
                        s.ShowDefaultCopiesSetting = !string.Equals(showDefaultCopiesSetting, "False", StringComparison.OrdinalIgnoreCase);
                        string formula = GetText(root, "FormulaCurrentDate", "True");
                        s.FormulaCurrentDate = !string.Equals(formula, "False", StringComparison.OrdinalIgnoreCase);
                        s.ZoomMode = GetText(root, "ZoomMode", s.ZoomMode);
                        s.WindowBounds = GetText(root, "WindowBounds", s.WindowBounds);
                        int mainSplitHeight;
                        if (int.TryParse(GetText(root, "MainSplitHeight", "0"), out mainSplitHeight) && mainSplitHeight > 0)
                        {
                            s.MainSplitHeight = mainSplitHeight;
                        }
                        int topSplitWidth;
                        if (int.TryParse(GetText(root, "TopSplitWidth", "0"), out topSplitWidth) && topSplitWidth > 0)
                        {
                            s.TopSplitWidth = topSplitWidth;
                        }
                        s.SelectionMode = GetText(root, "SelectionMode", s.SelectionMode);
                        s.PrintPopupMode = GetText(root, "PrintPopupMode", s.PrintPopupMode);

                        foreach (XmlNode n in root.SelectNodes("RecentTemplates/Template"))
                        {
                            string p = n.InnerText;
                            if (!string.IsNullOrEmpty(p) && !s.RecentTemplates.Contains(p)) s.RecentTemplates.Add(p);
                        }

                        foreach (XmlNode pn in root.SelectNodes("PrinterDefaults/Printer"))
                        {
                            XmlElement pe = pn as XmlElement;
                            if (pe == null) continue;
                            string printer = pe.GetAttribute("name");
                            if (string.IsNullOrEmpty(printer)) continue;
                            PrinterDefaults pd = s.GetPrinterDefaults(printer);
                            string sv = pe.GetAttribute("speed");
                            string dv = pe.GetAttribute("density");
                            int v;
                            if (int.TryParse(sv, out v)) pd.Speed = v;
                            if (int.TryParse(dv, out v)) pd.Density = v;
                        }

                        foreach (XmlNode tn in root.SelectNodes("Mappings/Template"))
                        {
                            XmlElement te = tn as XmlElement;
                            if (te == null) continue;
                            string templateKey = te.GetAttribute("path");
                            if (string.IsNullOrEmpty(templateKey)) continue;
                            Dictionary<string, string> map = s.GetMapping(templateKey);
                            foreach (XmlNode mn in te.SelectNodes("Map"))
                            {
                                XmlElement me = mn as XmlElement;
                                if (me == null) continue;
                                string field = me.GetAttribute("field");
                                string col = me.GetAttribute("column");
                                if (!string.IsNullOrEmpty(field)) map[field] = col ?? "";
                            }
                        }

                        foreach (XmlNode cn in root.SelectNodes("ColumnLayout/Column"))
                        {
                            XmlElement ce = cn as XmlElement;
                            if (ce == null) continue;
                            string name = ce.GetAttribute("name");
                            if (string.IsNullOrEmpty(name)) continue;
                            ColumnLayoutItem item = new ColumnLayoutItem();
                            item.Name = name;
                            item.Hidden = string.Equals(ce.GetAttribute("hidden"), "true", StringComparison.OrdinalIgnoreCase);
                            item.Frozen = string.Equals(ce.GetAttribute("frozen"), "true", StringComparison.OrdinalIgnoreCase);
                            int width;
                            if (int.TryParse(ce.GetAttribute("width"), out width)) item.Width = width;
                            s.ColumnLayout.Add(item);
                        }
                    }
                }
                else if (allowMigration)
                {
                    MigrateOldSettings(s);
                }
            }
            catch (Exception ex)
            {
                AppPaths.Log("加载设置失败: " + ex);
            }
            return s;
        }

        public static void Save(AppSettings s)
        {
            Save(s, AppPaths.SettingsFile);
        }

        public static void Save(AppSettings s, string path)
        {
            if (string.IsNullOrEmpty(path)) path = AppPaths.SettingsFile;
            try
            {
                AppPaths.EnsureDirectories();
                string dir = Path.GetDirectoryName(path);
                if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                XmlDocument doc = new XmlDocument();
                XmlElement root = doc.CreateElement("Settings");
                doc.AppendChild(root);

                AddText(doc, root, "ExcelPath", s.ExcelPath);
                AddText(doc, root, "SheetName", s.SheetName);
                AddText(doc, root, "TemplatePath", s.TemplatePath);
                AddText(doc, root, "PrinterName", s.PrinterName);
                AddText(doc, root, "PrintSpeed", s.PrintSpeed);
                AddText(doc, root, "PrintDensity", s.PrintDensity);
                AddText(doc, root, "DefaultCopies", s.DefaultCopies.ToString(CultureInfo.InvariantCulture));
                AddText(doc, root, "DefaultCopiesEnabled", s.DefaultCopiesEnabled ? "True" : "False");
                AddText(doc, root, "ShowDefaultCopiesSetting", s.ShowDefaultCopiesSetting ? "True" : "False");
                AddText(doc, root, "FormulaCurrentDate", s.FormulaCurrentDate ? "True" : "False");
                AddText(doc, root, "ZoomMode", s.ZoomMode);
                AddText(doc, root, "WindowBounds", s.WindowBounds);
                AddText(doc, root, "MainSplitHeight", s.MainSplitHeight.ToString(CultureInfo.InvariantCulture));
                AddText(doc, root, "TopSplitWidth", s.TopSplitWidth.ToString(CultureInfo.InvariantCulture));
                AddText(doc, root, "SelectionMode", s.SelectionMode);
                AddText(doc, root, "PrintPopupMode", s.PrintPopupMode);

                XmlElement recent = doc.CreateElement("RecentTemplates");
                root.AppendChild(recent);
                foreach (string p in s.RecentTemplates)
                {
                    AddText(doc, recent, "Template", p);
                }

                XmlElement printerDefaults = doc.CreateElement("PrinterDefaults");
                root.AppendChild(printerDefaults);
                foreach (KeyValuePair<string, PrinterDefaults> kv in s.PrinterDefaults)
                {
                    if (string.IsNullOrEmpty(kv.Key) || kv.Value == null) continue;
                    XmlElement pe = doc.CreateElement("Printer");
                    pe.SetAttribute("name", kv.Key);
                    if (kv.Value.Speed.HasValue) pe.SetAttribute("speed", kv.Value.Speed.Value.ToString(CultureInfo.InvariantCulture));
                    if (kv.Value.Density.HasValue) pe.SetAttribute("density", kv.Value.Density.Value.ToString(CultureInfo.InvariantCulture));
                    printerDefaults.AppendChild(pe);
                }

                XmlElement mappings = doc.CreateElement("Mappings");
                root.AppendChild(mappings);
                foreach (KeyValuePair<string, Dictionary<string, string>> kv in s.Mappings)
                {
                    XmlElement te = doc.CreateElement("Template");
                    te.SetAttribute("path", kv.Key);
                    mappings.AppendChild(te);
                    foreach (KeyValuePair<string, string> mv in kv.Value)
                    {
                        if (string.IsNullOrEmpty(mv.Value)) continue;
                        XmlElement me = doc.CreateElement("Map");
                        me.SetAttribute("field", mv.Key);
                        me.SetAttribute("column", mv.Value);
                        te.AppendChild(me);
                    }
                }

                XmlElement columnLayout = doc.CreateElement("ColumnLayout");
                root.AppendChild(columnLayout);
                foreach (ColumnLayoutItem item in s.ColumnLayout)
                {
                    if (item == null || string.IsNullOrEmpty(item.Name)) continue;
                    XmlElement ce = doc.CreateElement("Column");
                    ce.SetAttribute("name", item.Name);
                    ce.SetAttribute("width", item.Width.ToString(CultureInfo.InvariantCulture));
                    ce.SetAttribute("hidden", item.Hidden ? "true" : "false");
                    ce.SetAttribute("frozen", item.Frozen ? "true" : "false");
                    columnLayout.AppendChild(ce);
                }

                XmlWriterSettings ws = new XmlWriterSettings();
                ws.Indent = true;
                ws.Encoding = new UTF8Encoding(false);
                string tmp = path + ".tmp";
                using (XmlWriter w = XmlWriter.Create(tmp, ws))
                {
                    doc.Save(w);
                }
                if (File.Exists(path)) File.Delete(path);
                File.Move(tmp, path);
            }
            catch (Exception ex)
            {
                AppPaths.Log("保存设置失败: " + ex);
            }
        }

        private static void MigrateOldSettings(AppSettings s)
        {
            string[] candidates = new string[]
            {
                Path.Combine(AppPaths.BaseDir, "App.xml"),
                Path.Combine(Path.GetDirectoryName(AppPaths.BaseDir), "标签打印工具", "App.xml"),
                @"D:\Soft\标签打印工具\App.xml"
            };
            foreach (string path in candidates)
            {
                try
                {
                    if (!File.Exists(path)) continue;
                    XmlDocument doc = new XmlDocument();
                    doc.Load(path);
                    string excel = FirstText(doc, "下载数据文件");
                    string template = FirstText(doc, "上传数据路径");
                    string printer = FirstText(doc, "默认打印机");
                    if (!string.IsNullOrEmpty(excel)) s.ExcelPath = excel;
                    if (!string.IsNullOrEmpty(template)) s.TemplatePath = template;
                    if (!string.IsNullOrEmpty(printer)) s.PrinterName = printer;
                    if (!string.IsNullOrEmpty(template)) s.AddRecentTemplate(template);
                    AppPaths.Log("已从旧版配置迁移: " + path);
                    Save(s);
                    return;
                }
                catch (Exception ex)
                {
                    AppPaths.Log("读取旧版配置失败 " + path + ": " + ex.Message);
                }
            }
        }

        private static string FirstText(XmlDocument doc, string name)
        {
            XmlNode n = doc.GetElementsByTagName(name).Count > 0 ? doc.GetElementsByTagName(name)[0] : null;
            return n == null ? "" : n.InnerText.Trim();
        }

        private static string GetText(XmlElement root, string name, string def)
        {
            XmlNode n = root.SelectSingleNode(name);
            if (n == null) return def;
            return n.InnerText;
        }

        private static void AddText(XmlDocument doc, XmlElement parent, string name, string value)
        {
            XmlElement e = doc.CreateElement(name);
            e.InnerText = value ?? "";
            parent.AppendChild(e);
        }
    }
}
