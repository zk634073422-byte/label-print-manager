using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;

namespace LabelTool
{
    public static class AppPaths
    {
        public static string BaseDir
        {
            get
            {
                return AppDomain.CurrentDomain.BaseDirectory.TrimEnd(Path.DirectorySeparatorChar);
            }
        }

        public static string ConfigDir { get { return Path.Combine(BaseDir, "Config"); } }
        public static string TmpDir { get { return Path.Combine(BaseDir, "tmp"); } }
        public static string LogsDir { get { return Path.Combine(BaseDir, "Logs"); } }
        public static string SettingsFile { get { return Path.Combine(ConfigDir, "settings.xml"); } }
        public static string LicenseFile { get { return Path.Combine(ConfigDir, "license.dat"); } }
        public static string BridgeScript { get { return Path.Combine(BaseDir, "BarTenderBridge.vbs"); } }
        public static string LogFile { get { return Path.Combine(TmpDir, "app.log"); } }

        private static string _bridgeDir;
        private static readonly object BridgeLock = new object();

        /// <summary>
        /// ASCII-only working folder for the cscript bridge (request, response,
        /// preview images and the bridge script itself). Keeping this path free of
        /// Chinese characters avoids WSH command-line/script-host path issues on some
        /// Windows installations. Each process gets its own subfolder.
        /// </summary>
        public static string BridgeDir
        {
            get
            {
                lock (BridgeLock)
                {
                    if (_bridgeDir != null)
                    {
                        // A print workspace and a preview form share this
                        // process-wide folder.  Another form may have cleaned
                        // it up, so make sure the cached directory still exists
                        // before callers copy the bridge script into it.
                        try { Directory.CreateDirectory(_bridgeDir); } catch { }
                        return _bridgeDir;
                    }
                    string pid = Process.GetCurrentProcess().Id.ToString(CultureInfo.InvariantCulture);
                    try
                    {
                        string root = Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData);
                        string d = Path.Combine(root, "LabelPrintToolV2", "p" + pid);
                        Directory.CreateDirectory(d);
                        string probe = Path.Combine(d, "probe.tmp");
                        File.WriteAllText(probe, "ok");
                        File.Delete(probe);
                        _bridgeDir = d;
                        return _bridgeDir;
                    }
                    catch { }
                    try
                    {
                        string root = Environment.GetFolderPath(Environment.SpecialFolder.CommonDocuments);
                        if (!string.IsNullOrEmpty(root))
                        {
                            string d = Path.Combine(root, "LabelPrintToolV2", "p" + pid);
                            Directory.CreateDirectory(d);
                            string probe = Path.Combine(d, "probe.tmp");
                            File.WriteAllText(probe, "ok");
                            File.Delete(probe);
                            _bridgeDir = d;
                            return _bridgeDir;
                        }
                    }
                    catch { }
                    try
                    {
                        string d = Path.Combine(Path.GetTempPath(), "LabelPrintToolV2", "p" + pid);
                        Directory.CreateDirectory(d);
                        _bridgeDir = d;
                        return _bridgeDir;
                    }
                    catch { }
                    try
                    {
                        string d = Path.Combine(TmpDir, "bridge");
                        Directory.CreateDirectory(d);
                        _bridgeDir = d;
                        return _bridgeDir;
                    }
                    catch { }
                    _bridgeDir = BaseDir;
                    return _bridgeDir;
                }
            }
        }

        public static string BridgeScriptFile { get { return Path.Combine(BridgeDir, "BarTenderBridge.vbs"); } }
        public static string BridgeRequestFile { get { return Path.Combine(BridgeDir, "bt_request.xml"); } }
        public static string BridgeResponseFile { get { return Path.Combine(BridgeDir, "bt_response.xml"); } }

        public static void EnsureDirectories()
        {
            Directory.CreateDirectory(ConfigDir);
            Directory.CreateDirectory(TmpDir);
        }

        public static void Log(string message)
        {
            try
            {
                Directory.CreateDirectory(TmpDir);
                File.AppendAllText(LogFile, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff") + "  " + message + Environment.NewLine);
            }
            catch { }
        }
    }
}
