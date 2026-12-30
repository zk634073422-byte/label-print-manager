using System;
using System.IO;
using System.Text;
using System.Xml;

namespace LabelTool
{
    /// <summary>
    /// Persistence for the integrated customer / template scheme catalogue.
    /// Customer metadata lives in Config\manager.xml.  Each scheme owns an
    /// independent AppSettings file under Config\Schemes so that a saved
    /// template keeps its own paths, mapping, column layout and printing rules.
    /// </summary>
    public static class ManagerStore
    {
        public const int MaxAutoBackups = 20;
        public static readonly string DataFile = Path.Combine(AppPaths.ConfigDir, "manager.xml");
        public static readonly string SchemesDir = Path.Combine(AppPaths.ConfigDir, "Schemes");
        public static readonly string BackupsDir = Path.Combine(AppPaths.ConfigDir, "Backups");
        public static readonly string ThumbnailsDir = Path.Combine(AppPaths.ConfigDir, "Thumbnails");

        public static ManagerData Data { get; private set; }

        public static void Initialize()
        {
            EnsureDirectories();
            Data = LoadData();
            if (!File.Exists(DataFile)) Save();
        }

        public static void Reload()
        {
            Data = LoadData();
        }

        /// <summary>
        /// Keep only the newest 20 files in Config\Backups.  The list shown on
        /// the configuration-backup page is the same set, so old automatic
        /// backups are actually removed instead of just hidden from the UI.
        /// </summary>
        public static void PruneAutoBackups()
        {
            try
            {
                if (!Directory.Exists(BackupsDir)) return;
                FileInfo[] files = new DirectoryInfo(BackupsDir).GetFiles();
                if (files.Length <= MaxAutoBackups) return;
                Array.Sort(files, delegate(FileInfo a, FileInfo b)
                {
                    int c = a.LastWriteTimeUtc.CompareTo(b.LastWriteTimeUtc);
                    if (c != 0) return c;
                    return string.Compare(a.Name, b.Name, StringComparison.OrdinalIgnoreCase);
                });
                int remove = files.Length - MaxAutoBackups;
                for (int i = 0; i < remove; i++)
                {
                    try { if (files[i].Exists) files[i].Delete(); }
                    catch (Exception ex) { AppPaths.Log("清理旧自动备份失败 " + files[i].Name + ": " + ex.Message); }
                }
            }
            catch (Exception ex) { AppPaths.Log("清理自动备份失败: " + ex.Message); }
        }

        private static void EnsureDirectories()
        {
            Directory.CreateDirectory(AppPaths.ConfigDir);
            Directory.CreateDirectory(SchemesDir);
            Directory.CreateDirectory(BackupsDir);
            Directory.CreateDirectory(ThumbnailsDir);
        }

        public static bool IsNormalStatus(string status)
        {
            return string.Equals(status ?? "", "正常", StringComparison.OrdinalIgnoreCase);
        }

        public static string GetCustomerStatus(CustomerRecord c, System.Collections.Generic.List<SchemeRecord> schemes)
        {
            if (c == null) return "";
            if (!c.Enabled) return "停用";
            if (schemes == null || schemes.Count == 0) return "未配置";
            bool anyEnabled = false;
            for (int i = 0; i < schemes.Count; i++)
            {
                SchemeRecord s = schemes[i];
                if (!s.Enabled) continue;
                anyEnabled = true;
                if (!IsNormalStatus(s.LastStatus)) return "异常";
            }
            return anyEnabled ? "正常" : "停用";
        }

        public static string SchemeSettingsPath(string schemeId)
        {
            return Path.Combine(SchemesDir, schemeId + ".xml");
        }

        public static string ThumbnailPath(string schemeId)
        {
            return Path.Combine(ThumbnailsDir, schemeId + ".png");
        }

        private static ManagerData LoadData()
        {
            ManagerData data = new ManagerData();
            if (!File.Exists(DataFile)) return data;
            try
            {
                XmlDocument doc = new XmlDocument();
                doc.Load(DataFile);
                XmlElement root = doc.DocumentElement;
                if (root == null) return data;
                XmlNode customers = root.SelectSingleNode("Customers");
                if (customers != null)
                {
                    foreach (XmlNode n in customers.SelectNodes("Customer"))
                    {
                        XmlElement e = n as XmlElement;
                        if (e == null) continue;
                        CustomerRecord c = new CustomerRecord();
                        c.Id = Attr(e, "id", c.Id);
                        c.Code = Attr(e, "code", "");
                        c.Name = Attr(e, "name", "");
                        c.Notes = Attr(e, "notes", "");
                        c.Enabled = BoolAttr(e, "enabled", true);
                        c.SortOrder = IntAttr(e, "sort", 0);
                        c.CreatedAt = DateAttr(e, "createdAt", DateTime.Now);
                        c.UpdatedAt = DateAttr(e, "updatedAt", DateTime.Now);
                        if (string.IsNullOrEmpty(c.Id)) c.Id = Guid.NewGuid().ToString("N");
                        XmlNode groupNodes = e.SelectSingleNode("Groups");
                        if (groupNodes != null)
                        {
                            foreach (XmlNode gn in groupNodes.SelectNodes("Group"))
                            {
                                XmlElement ge = gn as XmlElement;
                                if (ge == null) continue;
                                string groupName = (ge.GetAttribute("name") ?? "").Trim();
                                if (groupName.Length == 0) continue;
                                bool exists = false;
                                foreach (string g in c.Groups) if (string.Equals(g, groupName, StringComparison.OrdinalIgnoreCase)) { exists = true; break; }
                                if (!exists) c.Groups.Add(groupName);
                            }
                        }
                        data.Customers.Add(c);
                    }
                }
                XmlNode schemes = root.SelectSingleNode("Schemes");
                if (schemes != null)
                {
                    foreach (XmlNode n in schemes.SelectNodes("Scheme"))
                    {
                        XmlElement e = n as XmlElement;
                        if (e == null) continue;
                        SchemeRecord s = new SchemeRecord();
                        s.Id = Attr(e, "id", s.Id);
                        s.CustomerId = Attr(e, "customerId", "");
                        s.Name = Attr(e, "name", "");
                        s.Enabled = BoolAttr(e, "enabled", true);
                        s.IsDefault = BoolAttr(e, "default", false);
                        s.Favorite = BoolAttr(e, "favorite", false);
                        s.SortOrder = IntAttr(e, "sort", 0);
                        s.Notes = Attr(e, "notes", "");
                        s.Group = (Attr(e, "group", "") ?? "").Trim();
                        s.CommonGroup = (Attr(e, "commonGroup", "") ?? "").Trim();
                        s.UseCount = IntAttr(e, "useCount", 0);
                        s.LastUsedAt = DateAttr(e, "lastUsedAt", DateTime.MinValue);
                        s.LastStatus = Attr(e, "lastStatus", "未校验");
                        s.LastStatusReason = Attr(e, "lastStatusReason", "");
                        s.ExcelPath = Attr(e, "excelPath", "");
                        s.SheetName = Attr(e, "sheet", "");
                        s.TemplatePath = Attr(e, "templatePath", "");
                        s.PrinterName = Attr(e, "printer", "");
                        s.PrintSpeed = Attr(e, "speed", "");
                        s.PrintDensity = Attr(e, "density", "");
                        s.CreatedAt = DateAttr(e, "createdAt", DateTime.Now);
                        s.UpdatedAt = DateAttr(e, "updatedAt", DateTime.Now);
                        if (string.IsNullOrEmpty(s.Id)) s.Id = Guid.NewGuid().ToString("N");
                        data.Schemes.Add(s);
                    }
                }
                XmlNode commonGroups = root.SelectSingleNode("CommonGroups");
                if (commonGroups != null)
                {
                    foreach (XmlNode gn in commonGroups.SelectNodes("Group"))
                    {
                        XmlElement ge = gn as XmlElement;
                        if (ge == null) continue;
                        string groupName = (ge.GetAttribute("name") ?? "").Trim();
                        if (groupName.Length == 0) continue;
                        bool exists = false;
                        foreach (string g in data.CommonGroups) if (string.Equals(g, groupName, StringComparison.OrdinalIgnoreCase)) { exists = true; break; }
                        if (!exists) data.CommonGroups.Add(groupName);
                    }
                }
                XmlNode options = root.SelectSingleNode("Options");
                if (options is XmlElement)
                {
                    XmlElement o = (XmlElement)options;
                    data.Options.LastCustomerId = Attr(o, "lastCustomerId", "");
                    data.Options.LastSchemeId = Attr(o, "lastSchemeId", "");
                    data.Options.LastUsedCommonTags = BoolAttr(o, "lastUsedCommonTags", true);
                    data.Options.CardSizeLevel = IntAttr(o, "cardSizeLevel", CardLayoutPreferences.DefaultLevel);
                    data.Options.Language = Localization.Normalize(Attr(o, "language", Localization.Chinese));
                    if (data.Options.CardSizeLevel < CardLayoutPreferences.MinLevel || data.Options.CardSizeLevel > CardLayoutPreferences.MaxLevel)
                        data.Options.CardSizeLevel = CardLayoutPreferences.DefaultLevel;
                }
            }
            catch (Exception ex)
            {
                AppPaths.Log("读取客户配置失败，将自动重建: " + ex.Message);
                try
                {
                    EnsureDirectories();
                    string bad = Path.Combine(BackupsDir, "manager_corrupt_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".xml");
                    File.Copy(DataFile, bad, true);
                }
                catch { }
                data = new ManagerData();
            }
            PruneAutoBackups();
            return data;
        }

        public static void Save()
        {
            EnsureDirectories();
            try
            {
                if (File.Exists(DataFile))
                {
                    string previous = Path.Combine(BackupsDir, "manager_previous.xml");
                    try { File.Copy(DataFile, previous, true); } catch { }
                }
                XmlDocument doc = new XmlDocument();
                XmlDeclaration decl = doc.CreateXmlDeclaration("1.0", "utf-8", null);
                doc.AppendChild(decl);
                XmlElement root = doc.CreateElement("ManagerData");
                root.SetAttribute("version", "1");
                doc.AppendChild(root);
                XmlElement customers = doc.CreateElement("Customers");
                root.AppendChild(customers);
                foreach (CustomerRecord c in Data.Customers)
                {
                    XmlElement e = doc.CreateElement("Customer");
                    SetAttr(e, "id", c.Id);
                    SetAttr(e, "code", c.Code);
                    SetAttr(e, "name", c.Name);
                    SetAttr(e, "notes", c.Notes);
                    SetAttr(e, "enabled", c.Enabled ? "true" : "false");
                    SetAttr(e, "sort", c.SortOrder.ToString());
                    SetAttr(e, "createdAt", c.CreatedAt.ToString("o"));
                    SetAttr(e, "updatedAt", c.UpdatedAt.ToString("o"));
                    if (c.Groups != null && c.Groups.Count > 0)
                    {
                        XmlElement groups = doc.CreateElement("Groups");
                        foreach (string g in c.Groups)
                        {
                            if (string.IsNullOrEmpty(g)) continue;
                            XmlElement ge = doc.CreateElement("Group");
                            ge.SetAttribute("name", g);
                            groups.AppendChild(ge);
                        }
                        e.AppendChild(groups);
                    }
                    customers.AppendChild(e);
                }
                XmlElement schemes = doc.CreateElement("Schemes");
                root.AppendChild(schemes);
                foreach (SchemeRecord s in Data.Schemes)
                {
                    XmlElement e = doc.CreateElement("Scheme");
                    SetAttr(e, "id", s.Id);
                    SetAttr(e, "customerId", s.CustomerId);
                    SetAttr(e, "name", s.Name);
                    SetAttr(e, "enabled", s.Enabled ? "true" : "false");
                    SetAttr(e, "default", s.IsDefault ? "true" : "false");
                    SetAttr(e, "favorite", s.Favorite ? "true" : "false");
                    SetAttr(e, "sort", s.SortOrder.ToString());
                    SetAttr(e, "notes", s.Notes);
                    SetAttr(e, "group", s.Group ?? "");
                    SetAttr(e, "commonGroup", s.CommonGroup ?? "");
                    SetAttr(e, "useCount", s.UseCount.ToString());
                    SetAttr(e, "lastUsedAt", s.LastUsedAt == DateTime.MinValue ? "" : s.LastUsedAt.ToString("o"));
                    SetAttr(e, "lastStatus", s.LastStatus);
                    SetAttr(e, "lastStatusReason", s.LastStatusReason);
                    SetAttr(e, "excelPath", s.ExcelPath);
                    SetAttr(e, "sheet", s.SheetName);
                    SetAttr(e, "templatePath", s.TemplatePath);
                    SetAttr(e, "printer", s.PrinterName);
                    SetAttr(e, "speed", s.PrintSpeed);
                    SetAttr(e, "density", s.PrintDensity);
                    SetAttr(e, "createdAt", s.CreatedAt.ToString("o"));
                    SetAttr(e, "updatedAt", s.UpdatedAt.ToString("o"));
                    schemes.AppendChild(e);
                }
                XmlElement commonGroups = doc.CreateElement("CommonGroups");
                root.AppendChild(commonGroups);
                if (Data.CommonGroups != null)
                {
                    foreach (string g in Data.CommonGroups)
                    {
                        if (string.IsNullOrEmpty(g)) continue;
                        XmlElement ge = doc.CreateElement("Group");
                        ge.SetAttribute("name", g);
                        commonGroups.AppendChild(ge);
                    }
                }
                XmlElement options = doc.CreateElement("Options");
                SetAttr(options, "lastCustomerId", Data.Options.LastCustomerId);
                SetAttr(options, "lastSchemeId", Data.Options.LastSchemeId);
                SetAttr(options, "lastUsedCommonTags", Data.Options.LastUsedCommonTags ? "true" : "false");
                SetAttr(options, "cardSizeLevel", Data.Options.CardSizeLevel.ToString());
                SetAttr(options, "language", Localization.Normalize(Data.Options.Language));
                root.AppendChild(options);

                string tmp = DataFile + ".tmp";
                XmlWriterSettings ws = new XmlWriterSettings();
                ws.Indent = true;
                ws.Encoding = new UTF8Encoding(false);
                using (XmlWriter w = XmlWriter.Create(tmp, ws)) doc.Save(w);
                if (File.Exists(DataFile)) File.Delete(DataFile);
                File.Move(tmp, DataFile);
                PruneAutoBackups();
            }
            catch (Exception ex)
            {
                AppPaths.Log("保存客户配置失败: " + ex.Message);
                throw;
            }
        }

        public static SchemeRecord CreateScheme(string customerId, string name)
        {
            SchemeRecord s = new SchemeRecord();
            s.CustomerId = customerId;
            s.Name = string.IsNullOrEmpty(name) ? "新标签方案" : name;
            s.SortOrder = Data.SchemesFor(customerId).Count;
            Data.Schemes.Add(s);
            AppSettings settings = new AppSettings();
            settings.SelectionMode = "Single";
            settings.PrintPopupMode = "Confirm";
            settings.DefaultCopiesEnabled = true;
            settings.ShowDefaultCopiesSetting = true;
            SaveSchemeSettings(s, settings, false);
            Save();
            return s;
        }

        public static AppSettings LoadSchemeSettings(SchemeRecord s)
        {
            AppSettings settings = null;
            string path = SchemeSettingsPath(s.Id);
            if (File.Exists(path))
            {
                try { settings = SettingsStore.LoadFile(path); }
                catch (Exception ex) { AppPaths.Log("读取方案配置失败 " + s.Id + ": " + ex.Message); }
            }
            if (settings == null)
            {
                settings = new AppSettings();
                settings.ExcelPath = s.ExcelPath ?? "";
                settings.SheetName = s.SheetName ?? "";
                settings.TemplatePath = s.TemplatePath ?? "";
                settings.PrinterName = s.PrinterName ?? "";
                settings.PrintSpeed = s.PrintSpeed ?? "";
                settings.PrintDensity = s.PrintDensity ?? "";
            }
            return settings;
        }

        public static void SaveSchemeSettings(SchemeRecord s, AppSettings settings, bool saveStore)
        {
            EnsureDirectories();
            string path = SchemeSettingsPath(s.Id);
            try
            {
                if (File.Exists(path))
                {
                    string backup = Path.Combine(BackupsDir, "scheme_" + s.Id + "_previous.xml");
                    try { File.Copy(path, backup, true); } catch { }
                }
                SettingsStore.Save(settings, path);
            }
            catch (Exception ex)
            {
                AppPaths.Log("保存方案配置失败 " + s.Id + ": " + ex.Message);
                throw;
            }
            s.ExcelPath = settings.ExcelPath ?? "";
            s.SheetName = settings.SheetName ?? "";
            s.TemplatePath = settings.TemplatePath ?? "";
            s.PrinterName = settings.PrinterName ?? "";
            s.PrintSpeed = settings.PrintSpeed ?? "";
            s.PrintDensity = settings.PrintDensity ?? "";
            s.UpdatedAt = DateTime.Now;
            PruneAutoBackups();
            if (saveStore) Save();
        }

        public static void RecordSchemeUse(string schemeId)
        {
            if (Data == null || string.IsNullOrEmpty(schemeId)) return;
            SchemeRecord s = Data.FindScheme(schemeId);
            if (s == null) return;
            s.UseCount++;
            s.LastUsedAt = DateTime.Now;
            Save();
        }

        public static bool DeleteScheme(SchemeRecord s)
        {
            if (s == null) return false;
            Data.Schemes.Remove(s);
            try
            {
                string path = SchemeSettingsPath(s.Id);
                if (File.Exists(path)) File.Delete(path);
                string thumb = ThumbnailPath(s.Id);
                if (File.Exists(thumb)) File.Delete(thumb);
            }
            catch (Exception ex) { AppPaths.Log("删除方案文件失败: " + ex.Message); }
            Save();
            return true;
        }

        private static string Attr(XmlElement e, string name, string def)
        {
            if (!e.HasAttribute(name)) return def;
            return e.GetAttribute(name);
        }

        private static bool BoolAttr(XmlElement e, string name, bool def)
        {
            string v = Attr(e, name, "");
            if (v.Length == 0) return def;
            return string.Equals(v, "true", StringComparison.OrdinalIgnoreCase) || v == "1";
        }

        private static int IntAttr(XmlElement e, string name, int def)
        {
            int n;
            return int.TryParse(Attr(e, name, ""), out n) ? n : def;
        }

        private static DateTime DateAttr(XmlElement e, string name, DateTime def)
        {
            string v = Attr(e, name, "");
            if (v.Length == 0) return def;
            DateTime dt;
            if (DateTime.TryParse(v, null, System.Globalization.DateTimeStyles.RoundtripKind, out dt)) return dt;
            return def;
        }

        private static void SetAttr(XmlElement e, string name, string value)
        {
            e.SetAttribute(name, value ?? "");
        }
    }
}
