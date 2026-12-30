using System;
using System.IO;
using System.Xml;

namespace LabelTool
{
    /// <summary>
    /// Per-user window/UI state, stored separately from manager.xml so closing
    /// one of several running instances never overwrites customer data.
    /// </summary>
    public static class UiStateStore
    {
        private static bool _loaded;
        public static string WindowBounds = "";
        public static bool WindowMaximized;
        public static string LastPage = "common";
        public static string LastCustomerId = "";
        private static string FilePath { get { return Path.Combine(AppPaths.ConfigDir, "ui_state.xml"); } }

        public static void Load()
        {
            if (_loaded) return;
            _loaded = true;
            try
            {
                if (!File.Exists(FilePath)) return;
                XmlDocument d = new XmlDocument();
                d.Load(FilePath);
                XmlElement e = d.DocumentElement;
                if (e == null) return;
                WindowBounds = e.GetAttribute("windowBounds") ?? "";
                WindowMaximized = string.Equals(e.GetAttribute("maximized"), "true", StringComparison.OrdinalIgnoreCase);
                LastPage = e.GetAttribute("lastPage") ?? "common";
                LastCustomerId = e.GetAttribute("lastCustomerId") ?? "";
            }
            catch { }
        }

        public static void Save()
        {
            try
            {
                Directory.CreateDirectory(AppPaths.ConfigDir);
                XmlDocument d = new XmlDocument();
                XmlElement e = d.CreateElement("UiState");
                e.SetAttribute("windowBounds", WindowBounds ?? "");
                e.SetAttribute("maximized", WindowMaximized ? "true" : "false");
                e.SetAttribute("lastPage", string.IsNullOrEmpty(LastPage) ? "common" : LastPage);
                e.SetAttribute("lastCustomerId", LastCustomerId ?? "");
                d.AppendChild(e);
                string tmp = FilePath + ".tmp";
                d.Save(tmp);
                if (File.Exists(FilePath)) File.Delete(FilePath);
                File.Move(tmp, FilePath);
            }
            catch { }
        }
    }
}
