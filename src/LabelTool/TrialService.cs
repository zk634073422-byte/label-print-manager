using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using Microsoft.Win32;

namespace LabelTool
{
    public class TrialStatus
    {
        public LicenseInfo License = new LicenseInfo();
        public bool Activated;
        public DateTime TrialStart;
        public DateTime TrialEndExclusive;
        public DateTime LastTrialDay;
        public int DaysLeft;
        public bool TrialActive;
        public bool Expired;
        public string Label = "";
        public bool ClockRollback;
        public bool TamperDetected;
    }

    /// <summary>
    /// Offline, machine-bound trial guard.  The trial record is HMAC-signed,
    /// protected with Windows DPAPI (AES fallback), and mirrored to several
    /// independent locations.  The first-run date is a high-water mark: it is
    /// never moved forward, and the last-seen date is never moved backward.
    /// </summary>
    public static class TrialService
    {
        private const int TrialDays = 7;
        private const string AppId = "LabelPrintManagerV3";
        private const string StatePrefix = "LBLTRIAL2:";
        private const string DpapiPrefix = "D2:";
        private const string AesPrefix = "A2:";
        private const string RegistryValueName = "TrialState";
        // 公开仓库版本：生产用试用签名密钥已移除，请自行替换为您自己的密钥（至少 32 个字符）。
        private const string GuardSecret = "REPLACE_WITH_YOUR_OWN_TRIAL_SECRET_32CHARS_OR_MORE";

        private static readonly object Sync = new object();

        private class TrialRecord
        {
            public DateTime FirstRun;
            public DateTime LastRun;
            public TrialRecord(DateTime first, DateTime last)
            {
                FirstRun = first.Date;
                LastRun = last.Date;
            }
        }

        public static string TrialFile { get { return Path.Combine(AppPaths.ConfigDir, "trial.dat"); } }
        private static string LocalTrialFile
        {
            get
            {
                string root = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                return Path.Combine(Path.Combine(Path.Combine(root, "LabelToolGuard"), AppId), "trial.dat");
            }
        }
        private static string CommonTrialFile
        {
            get
            {
                string root = Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData);
                return Path.Combine(Path.Combine(Path.Combine(root, "LabelToolGuard"), AppId), "trial.dat");
            }
        }
        private static string RegistryPath { get { return @"Software\LabelToolGuard\" + AppId; } }

        public static TrialStatus GetStatus()
        {
            lock (Sync)
            {
                TrialStatus s = new TrialStatus();
                try { s.License = LicenseService.LoadSavedLicense(); }
                catch { s.License = new LicenseInfo(); }
                s.Activated = s.License != null && s.License.Valid;
                DateTime today = DateTime.Today;
                bool anyMarker;
                bool tamper;
                TrialRecord rec = LoadMerged(out anyMarker, out tamper, today);
                if (rec == null)
                {
                    if (anyMarker)
                    {
                        // Something was stored before, but none of it verified.
                        // Never hand out a fresh trial in this situation.
                        rec = new TrialRecord(today.AddDays(-(TrialDays + 1)), today);
                        tamper = true;
                    }
                    else
                    {
                        rec = new TrialRecord(today, today);
                    }
                }

                bool rollback = today < rec.LastRun;
                if (rec.FirstRun > today)
                {
                    rec.FirstRun = today.AddDays(-(TrialDays + 1));
                    rec.LastRun = today;
                    rollback = true;
                    tamper = true;
                }
                if (today > rec.LastRun) rec.LastRun = today;

                // Always mirror the merged high-water marks back to every
                // independent location so deleting one marker cannot reset it.
                Persist(rec);

                s.TrialStart = rec.FirstRun;
                s.TrialEndExclusive = rec.FirstRun.AddDays(TrialDays);
                s.LastTrialDay = s.TrialEndExclusive.AddDays(-1);
                DateTime effectiveToday = rollback ? rec.LastRun : today;
                s.DaysLeft = Math.Max(0, (s.TrialEndExclusive.Date - effectiveToday).Days);
                s.ClockRollback = rollback;
                s.TamperDetected = tamper;
                s.TrialActive = !s.Activated && !tamper && effectiveToday < s.TrialEndExclusive.Date;
                s.Expired = !s.Activated && !s.TrialActive;

                if (s.Activated)
                {
                    s.Label = s.License.Expiry.HasValue
                        ? "已激活至 " + s.License.Expiry.Value.ToString("yyyy-MM-dd")
                        : "已激活永久";
                }
                else if (tamper)
                {
                    s.Label = "试用记录异常，请激活";
                }
                else if (s.TrialActive)
                {
                    s.Label = "试用期至 " + s.LastTrialDay.ToString("yyyy-MM-dd") +
                              "（剩余 " + s.DaysLeft + " 天）" +
                              (rollback ? " · 检测到时间回退" : "");
                }
                else if (rollback)
                {
                    s.Label = "试用期已结束（检测到系统时间回退）";
                }
                else
                {
                    s.Label = "试用期已结束，请激活";
                }
                return s;
            }
        }

        public static bool IsUsable()
        {
            TrialStatus s = GetStatus();
            return s.Activated || s.TrialActive;
        }

        private static TrialRecord LoadMerged(out bool anyMarker, out bool tamper, DateTime today)
        {
            anyMarker = false;
            tamper = false;
            List<TrialRecord> records = new List<TrialRecord>();
            DateTime legacyFirst = DateTime.MinValue;

            string text;
            if (File.Exists(TrialFile))
            {
                anyMarker = true;
                if (TryReadFile(TrialFile, out text))
                {
                    TrialRecord r = DecodeToken(text);
                    if (r != null) records.Add(r);
                    else
                    {
                        DateTime d;
                        if (TryParseLegacyDate(text, out d) && d <= today) legacyFirst = d;
                    }
                }
            }

            if (File.Exists(LocalTrialFile))
            {
                anyMarker = true;
                if (TryReadFile(LocalTrialFile, out text))
                {
                    TrialRecord r = DecodeToken(text);
                    if (r != null) records.Add(r);
                    else tamper = true;
                }
            }

            if (File.Exists(CommonTrialFile))
            {
                anyMarker = true;
                if (TryReadFile(CommonTrialFile, out text))
                {
                    TrialRecord r = DecodeToken(text);
                    if (r != null) records.Add(r);
                    else tamper = true;
                }
            }

            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(RegistryPath))
                {
                    if (key != null)
                    {
                        object v = key.GetValue(RegistryValueName);
                        if (v != null)
                        {
                            anyMarker = true;
                            string regText = Convert.ToString(v, CultureInfo.InvariantCulture);
                            TrialRecord r = DecodeToken(regText);
                            if (r != null) records.Add(r);
                            else tamper = true;
                        }
                    }
                }
            }
            catch { }

            // Legacy plaintext trial.dat is accepted only during migration,
            // i.e. when no encrypted record exists anywhere yet.
            if (records.Count == 0 && legacyFirst != DateTime.MinValue)
            {
                records.Add(new TrialRecord(legacyFirst, legacyFirst));
            }

            if (records.Count == 0)
            {
                tamper = anyMarker && tamper;
                return null;
            }

            DateTime first = DateTime.MaxValue;
            DateTime last = DateTime.MinValue;
            for (int i = 0; i < records.Count; i++)
            {
                TrialRecord r = records[i];
                if (r.FirstRun < first) first = r.FirstRun;
                if (r.LastRun > last) last = r.LastRun;
            }
            if (first == DateTime.MaxValue) return null;
            // An invalid or damaged copy in one location never overrides valid
            // copies elsewhere.  Only the absence of every valid copy is fatal.
            tamper = false;
            return new TrialRecord(first, last);
        }

        private static bool TryReadFile(string path, out string text)
        {
            text = "";
            try
            {
                text = File.ReadAllText(path, Encoding.UTF8).Trim();
                return text.Length > 0;
            }
            catch { return false; }
        }

        private static bool TryParseLegacyDate(string text, out DateTime d)
        {
            d = DateTime.MinValue;
            if (string.IsNullOrEmpty(text)) return false;
            return DateTime.TryParseExact(text.Trim(), "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out d);
        }

        private static void Persist(TrialRecord rec)
        {
            string token;
            try { token = MakeToken(rec); }
            catch { return; }
            TryWriteFile(TrialFile, token);
            TryWriteFile(LocalTrialFile, token);
            TryWriteFile(CommonTrialFile, token);
            try
            {
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(RegistryPath))
                {
                    if (key != null) key.SetValue(RegistryValueName, token, RegistryValueKind.String);
                }
            }
            catch { }
        }

        private static void TryWriteFile(string path, string text)
        {
            try
            {
                string dir = Path.GetDirectoryName(path);
                if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                File.WriteAllText(path, text, new UTF8Encoding(false));
            }
            catch { }
        }

        private static string MakeToken(TrialRecord rec)
        {
            string data = "T2|" + AppId + "|" +
                          rec.FirstRun.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "|" +
                          rec.LastRun.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "|" +
                          Guid.NewGuid().ToString("N");
            string signed = data + "|" + ComputeHmac(data);
            byte[] plain = Encoding.UTF8.GetBytes(signed);
            byte[] entropy = ComputeEntropy();
            try
            {
                byte[] enc = ProtectedData.Protect(plain, entropy, DataProtectionScope.LocalMachine);
                return StatePrefix + DpapiPrefix + Convert.ToBase64String(enc);
            }
            catch
            {
                try
                {
                    byte[] enc = AesEncrypt(plain);
                    return StatePrefix + AesPrefix + Convert.ToBase64String(enc);
                }
                catch { throw; }
            }
        }

        private static TrialRecord DecodeToken(string text)
        {
            try
            {
                if (string.IsNullOrEmpty(text)) return null;
                string t = text.Trim();
                if (!t.StartsWith(StatePrefix, StringComparison.Ordinal)) return null;
                string body = t.Substring(StatePrefix.Length);
                byte[] encoded;
                byte[] plain;
                if (body.StartsWith(DpapiPrefix, StringComparison.Ordinal))
                {
                    encoded = Convert.FromBase64String(body.Substring(DpapiPrefix.Length));
                    plain = ProtectedData.Unprotect(encoded, ComputeEntropy(), DataProtectionScope.LocalMachine);
                }
                else if (body.StartsWith(AesPrefix, StringComparison.Ordinal))
                {
                    encoded = Convert.FromBase64String(body.Substring(AesPrefix.Length));
                    plain = AesDecrypt(encoded);
                }
                else return null;
                string signed = Encoding.UTF8.GetString(plain);
                string[] parts = signed.Split('|');
                if (parts.Length != 6 || parts[0] != "T2" || !string.Equals(parts[1], AppId, StringComparison.Ordinal)) return null;
                string data = parts[0] + "|" + parts[1] + "|" + parts[2] + "|" + parts[3] + "|" + parts[4];
                string expected = ComputeHmac(data);
                if (!ConstantTimeEquals(expected, parts[5])) return null;
                DateTime first, last;
                if (!DateTime.TryParseExact(parts[2], "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, out first)) return null;
                if (!DateTime.TryParseExact(parts[3], "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, out last)) return null;
                if (first > last) return null;
                if (first.Year < 2000 || last.Year > 2200) return null;
                return new TrialRecord(first, last);
            }
            catch { return null; }
        }

        private static byte[] ComputeEntropy()
        {
            return SHA256.Create().ComputeHash(Encoding.UTF8.GetBytes("LabelToolGuard|entropy|" + AppId));
        }

        private static string ComputeHmac(string data)
        {
            using (HMACSHA256 h = new HMACSHA256(Encoding.UTF8.GetBytes(GuardSecret + "|" + AppId)))
            {
                return Hex(h.ComputeHash(Encoding.UTF8.GetBytes(data)));
            }
        }

        private static bool ConstantTimeEquals(string a, string b)
        {
            if (a == null || b == null) return false;
            if (a.Length != b.Length) return false;
            int diff = 0;
            for (int i = 0; i < a.Length; i++) diff |= (a[i] ^ b[i]);
            return diff == 0;
        }

        private static string Hex(byte[] bytes)
        {
            StringBuilder sb = new StringBuilder(bytes.Length * 2);
            for (int i = 0; i < bytes.Length; i++) sb.Append(bytes[i].ToString("x2", CultureInfo.InvariantCulture));
            return sb.ToString();
        }

        private static byte[] AesKey()
        {
            string machine = "";
            try { machine = LicenseService.GetMachineCode(); } catch { }
            using (SHA256 sha = SHA256.Create())
            {
                return sha.ComputeHash(Encoding.UTF8.GetBytes(GuardSecret + "|AES|" + AppId + "|" + machine));
            }
        }

        private static byte[] AesEncrypt(byte[] plain)
        {
            using (AesManaged aes = new AesManaged())
            {
                aes.KeySize = 256;
                aes.Key = AesKey();
                aes.GenerateIV();
                using (ICryptoTransform enc = aes.CreateEncryptor())
                {
                    byte[] cipher = enc.TransformFinalBlock(plain, 0, plain.Length);
                    byte[] result = new byte[aes.IV.Length + cipher.Length];
                    Buffer.BlockCopy(aes.IV, 0, result, 0, aes.IV.Length);
                    Buffer.BlockCopy(cipher, 0, result, aes.IV.Length, cipher.Length);
                    return result;
                }
            }
        }

        private static byte[] AesDecrypt(byte[] all)
        {
            using (AesManaged aes = new AesManaged())
            {
                aes.KeySize = 256;
                aes.Key = AesKey();
                int ivLen = 16;
                if (all.Length <= ivLen) throw new CryptographicException();
                byte[] iv = new byte[ivLen];
                byte[] cipher = new byte[all.Length - ivLen];
                Buffer.BlockCopy(all, 0, iv, 0, ivLen);
                Buffer.BlockCopy(all, ivLen, cipher, 0, cipher.Length);
                aes.IV = iv;
                using (ICryptoTransform dec = aes.CreateDecryptor())
                {
                    return dec.TransformFinalBlock(cipher, 0, cipher.Length);
                }
            }
        }
    }
}
