using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Management;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using Microsoft.Win32;

namespace LabelTool
{
    public static class LicenseService
    {
        private static readonly object MachineLock = new object();
        private static string _cachedMachineCode;
        private static string _publicKey;

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool GetVolumeInformation(
            string lpRootPathName,
            StringBuilder lpVolumeNameBuffer,
            int nVolumeNameSize,
            out uint lpVolumeSerialNumber,
            out uint lpMaximumComponentLength,
            out uint lpFileSystemFlags,
            StringBuilder lpFileSystemNameBuffer,
            int nFileSystemNameSize);

        public static string GetMachineCode()
        {
            lock (MachineLock)
            {
                if (!string.IsNullOrEmpty(_cachedMachineCode)) return _cachedMachineCode;
                List<string> parts = new List<string>();

                string baseBoard = WmiValue("SELECT SerialNumber FROM Win32_BaseBoard", "SerialNumber");
                AddPart(parts, baseBoard, true);
                string uuid = WmiValue("SELECT UUID FROM Win32_ComputerSystemProduct", "UUID");
                AddPart(parts, uuid, true);
                string cpu = WmiValue("SELECT ProcessorId FROM Win32_Processor", "ProcessorId");
                AddPart(parts, cpu, true);

                string vol = GetSystemVolumeSerial();
                AddPart(parts, vol, true);

                string machineGuid = GetMachineGuid();
                AddPart(parts, machineGuid, true);

                if (parts.Count == 0)
                {
                    parts.Add(Environment.MachineName);
                }

                string raw = "LabelToolV2|" + string.Join("|", parts.ToArray());
                using (SHA256 sha = SHA256.Create())
                {
                    byte[] hash = sha.ComputeHash(Encoding.UTF8.GetBytes(raw));
                    string hex = BitConverter.ToString(hash, 0, 8).Replace("-", "");
                    hex = hex.ToUpperInvariant();
                    _cachedMachineCode = hex.Substring(0, 4) + "-" + hex.Substring(4, 4) + "-" +
                                         hex.Substring(8, 4) + "-" + hex.Substring(12, 4);
                }
                return _cachedMachineCode;
            }
        }

        private static void AddPart(List<string> parts, string value, bool upper)
        {
            if (value == null) return;
            string v = value.Trim();
            if (v.Length == 0) return;
            if (upper) v = v.ToUpperInvariant();
            string compact = v.Replace(" ", "");
            string[] bad = new string[]
            {
                "TOBEFILLEDBYO.E.M.", "TOBEFILLEDBYOEM", "DEFAULTSTRING", "SYSTEMSERIALNUMBER",
                "NONE", "NOTSPECIFIED", "NOTAVAILABLE", "UNKNOWN", "00000000", "0000000000000000",
                "FFFFFFFFFFFFFFFF", "FFFFFFFF-FFFF-FFFF-FFFF-FFFFFFFFFFFF",
                "00000000-0000-0000-0000-000000000000"
            };
            foreach (string b in bad)
            {
                if (string.Equals(compact, b, StringComparison.OrdinalIgnoreCase)) return;
            }
            if (compact.Length == 0) return;
            parts.Add(v);
        }

        private static string WmiValue(string query, string property)
        {
            try
            {
                using (ManagementObjectSearcher searcher = new ManagementObjectSearcher(query))
                {
                    foreach (ManagementObject mo in searcher.Get())
                    {
                        object val = mo[property];
                        if (val != null) return val.ToString();
                    }
                }
            }
            catch { }
            return "";
        }

        private static string GetSystemVolumeSerial()
        {
            try
            {
                string root = Path.GetPathRoot(Environment.SystemDirectory);
                if (string.IsNullOrEmpty(root)) return "";
                uint serial, maxComp, flags;
                StringBuilder label = new StringBuilder(261);
                StringBuilder fs = new StringBuilder(261);
                if (GetVolumeInformation(root, label, label.Capacity, out serial, out maxComp, out flags, fs, fs.Capacity))
                {
                    return serial.ToString("X8", CultureInfo.InvariantCulture);
                }
            }
            catch { }
            return "";
        }

        private static string GetMachineGuid()
        {
            try
            {
                using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
                using (RegistryKey key = baseKey.OpenSubKey(@"SOFTWARE\Microsoft\Cryptography"))
                {
                    if (key != null)
                    {
                        object val = key.GetValue("MachineGuid");
                        if (val != null) return val.ToString();
                    }
                }
            }
            catch { }
            return "";
        }

        private static string GetPublicKey()
        {
            if (_publicKey != null) return _publicKey;
            try
            {
                using (Stream s = ResourceUtil.Open("LabelTool.PublicKey.xml", ".PublicKey.xml"))
                {
                    if (s == null) throw new Exception("缺少公钥资源。");
                    using (StreamReader r = new StreamReader(s, Encoding.UTF8))
                    {
                        _publicKey = r.ReadToEnd();
                    }
                }
            }
            catch (Exception ex)
            {
                throw new Exception("读取公钥失败：" + ex.Message);
            }
            return _publicKey;
        }

        public static LicenseInfo Validate(string code)
        {
            LicenseInfo info = new LicenseInfo();
            info.Code = code ?? "";
            try
            {
                string c = RemoveWhitespace(code ?? "");
                if (c.Length == 0)
                {
                    info.Error = "未激活";
                    return info;
                }
                string[] parts = c.Split('.');
                if (parts.Length != 2)
                {
                    info.Error = "激活码格式不正确";
                    return info;
                }
                byte[] payloadBytes = Convert.FromBase64String(parts[0]);
                byte[] sig = Convert.FromBase64String(parts[1]);
                string payload = Encoding.UTF8.GetString(payloadBytes);

                RSACryptoServiceProvider rsa = new RSACryptoServiceProvider();
                rsa.PersistKeyInCsp = false;
                rsa.FromXmlString(GetPublicKey());
                bool ok = false;
                try
                {
                    ok = rsa.VerifyData(payloadBytes, CryptoConfig.MapNameToOID("SHA256"), sig);
                }
                finally
                {
                    try { rsa.Dispose(); } catch { }
                }
                if (!ok)
                {
                    info.Error = "激活码无效（签名不匹配）";
                    return info;
                }

                string[] fields = payload.Split('|');
                if (fields.Length != 3 || fields[0] != "LBL1")
                {
                    info.Error = "激活码内容不正确";
                    return info;
                }
                string machine = fields[1];
                string expiry = fields[2];
                string localMachine = GetMachineCode();
                if (!string.Equals(machine, localMachine, StringComparison.OrdinalIgnoreCase))
                {
                    info.Error = "这个激活码不属于这台电脑（机器码不同）";
                    return info;
                }
                if (string.Equals(expiry, "PERMANENT", StringComparison.OrdinalIgnoreCase))
                {
                    info.Valid = true;
                    info.Expiry = null;
                    return info;
                }
                DateTime dt;
                if (!DateTime.TryParseExact(expiry, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out dt))
                {
                    info.Error = "激活码有效期格式不正确";
                    return info;
                }
                info.Expiry = dt;
                if (dt < DateTime.Today)
                {
                    info.Error = "激活码已过期（有效期至 " + dt.ToString("yyyy-MM-dd") + "）";
                    return info;
                }
                info.Valid = true;
                return info;
            }
            catch (Exception)
            {
                info.Error = "激活码无法识别";
                return info;
            }
        }

        public static string RemoveWhitespace(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            StringBuilder sb = new StringBuilder(s.Length);
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                if (!char.IsWhiteSpace(c)) sb.Append(c);
            }
            return sb.ToString();
        }

        public static LicenseInfo LoadSavedLicense()
        {
            try
            {
                if (!File.Exists(AppPaths.LicenseFile))
                {
                    LicenseInfo missing = new LicenseInfo();
                    missing.Error = "未激活";
                    return missing;
                }
                string code = File.ReadAllText(AppPaths.LicenseFile, Encoding.UTF8).Trim();
                return Validate(code);
            }
            catch (Exception ex)
            {
                LicenseInfo info = new LicenseInfo();
                info.Error = "读取激活信息失败：" + ex.Message;
                return info;
            }
        }

        public static void SaveLicense(string code)
        {
            AppPaths.EnsureDirectories();
            File.WriteAllText(AppPaths.LicenseFile, code.Trim(), new UTF8Encoding(false));
        }
    }
}
