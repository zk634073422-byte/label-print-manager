using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace LabelTool
{
    /// <summary>
    /// UI string resources.  Only built-in interface copy lives here; customer
    /// names, scheme names, template fields and Excel data never pass through
    /// this class and are therefore never translated.
    /// </summary>
    public static class Localization
    {
        public const string Chinese = "zh-CN";
        public const string English = "en-US";

        private static readonly Dictionary<string, string> Zh = new Dictionary<string, string>(StringComparer.Ordinal);
        private static readonly Dictionary<string, string> Current = new Dictionary<string, string>(StringComparer.Ordinal);
        private static readonly Dictionary<string, string> LegacyEn = new Dictionary<string, string>(StringComparer.Ordinal);
        private static readonly Dictionary<string, string> LegacyEnTrimmed = new Dictionary<string, string>(StringComparer.Ordinal);
        private static readonly List<KeyValuePair<string, string>> PhraseEn = new List<KeyValuePair<string, string>>();
        private static string _language = Chinese;
        private static bool _initialized;
        private static bool _legacyLoaded;
        private static Timer _uiTimer;

        public static string Language { get { return _language; } }
        public static bool IsEnglish { get { return string.Equals(_language, English, StringComparison.OrdinalIgnoreCase); } }

        public static string Normalize(string language)
        {
            if (!string.IsNullOrEmpty(language))
            {
                string l = language.Trim().Replace('_', '-');
                if (l.StartsWith("en", StringComparison.OrdinalIgnoreCase)) return English;
            }
            return Chinese;
        }

        public static void Initialize(string language)
        {
            _language = Normalize(language);
            if (!_initialized)
            {
                LoadInto("zh-CN", Zh);
                _initialized = true;
            }
            Current.Clear();
            foreach (KeyValuePair<string, string> kv in Zh) Current[kv.Key] = kv.Value;
            if (!string.Equals(_language, Chinese, StringComparison.OrdinalIgnoreCase))
            {
                Dictionary<string, string> other = new Dictionary<string, string>(StringComparer.Ordinal);
                LoadInto(_language, other);
                foreach (KeyValuePair<string, string> kv in other) Current[kv.Key] = kv.Value;
            }
        }

        public static string T(string key)
        {
            if (key == null) return "";
            if (!_initialized) Initialize(Chinese);
            string value;
            if (Current.TryGetValue(key, out value)) return value;
            if (Zh.TryGetValue(key, out value)) return value;
            return key;
        }

        public static string Format(string key, params object[] args)
        {
            try { return string.Format(CultureInfo.CurrentCulture, T(key), args); }
            catch { return T(key); }
        }

        private static void LoadInto(string language, Dictionary<string, string> target)
        {
            string suffix = ".lang." + language + ".txt";
            try
            {
                using (Stream stream = ResourceUtil.Open("LabelTool.lang." + language + ".txt", suffix))
                {
                    if (stream == null) return;
                    using (StreamReader reader = new StreamReader(stream, Encoding.UTF8, true))
                    {
                        string line;
                        while ((line = reader.ReadLine()) != null)
                        {
                            if (line.Length == 0) continue;
                            if (line[0] == '#' || line[0] == ';') continue;
                            int eq = line.IndexOf('=');
                            if (eq <= 0) continue;
                            string key = line.Substring(0, eq).Trim();
                            string value = line.Substring(eq + 1).Replace("\\n", "\n");
                            if (key.Length > 0) target[key] = value;
                        }
                    }
                }
            }
            catch { }
        }

        // ------------------------------------------------------------------
        // Legacy UI translator: looks up complete built-in Chinese display
        // strings in a resource table and returns English.  External data is
        // never passed here; only control captions, column headers and
        // message-box body text are translated.
        // ------------------------------------------------------------------
        private static void EnsureLegacyLoaded()
        {
            if (_legacyLoaded) return;
            _legacyLoaded = true;
            try
            {
                using (Stream stream = ResourceUtil.Open("LabelTool.lang.legacy-en.txt", ".lang.legacy-en.txt"))
                {
                    if (stream == null) return;
                    using (StreamReader reader = new StreamReader(stream, Encoding.UTF8, true))
                    {
                        string line;
                        while ((line = reader.ReadLine()) != null)
                        {
                            if (line.Length == 0 || line[0] == '#') continue;
                            int tab = line.IndexOf('\t');
                            if (tab <= 0) continue;
                            string source = Unescape(line.Substring(0, tab));
                            string target = Unescape(line.Substring(tab + 1));
                            if (source.Length == 0 || target.Length == 0) continue;
                            LegacyEn[source] = target;
                            string trimmed = source.Trim();
                            if (trimmed.Length > 0) LegacyEnTrimmed[trimmed] = target.Trim();
                            if (source.Length >= 4 || HasSeparator(source) || IsKnownShortTerm(source))
                            {
                                PhraseEn.Add(new KeyValuePair<string, string>(source, target));
                            }
                        }
                    }
                }
                PhraseEn.Sort(delegate(KeyValuePair<string, string> a, KeyValuePair<string, string> b)
                {
                    return b.Key.Length.CompareTo(a.Key.Length);
                });
            }
            catch { }
        }

        private static bool HasSeparator(string s)
        {
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                if (char.IsWhiteSpace(c)) return true;
                if ("：:，。、；;！？!?（）()【】[]·/…".IndexOf(c) >= 0) return true;
            }
            return false;
        }

        private static bool IsKnownShortTerm(string s)
        {
            switch (s)
            {
                case "就绪": case "默认": case "启用": case "停用": case "成功": case "失败":
                case "正常": case "异常": case "是": case "否": case "确定": case "取消":
                case "未填写":
                    return true;
            }
            return false;
        }

        private static string Escape(string text)
        {
            return text.Replace("\\", "\\\\").Replace("\r", "\\r").Replace("\n", "\\n").Replace("\t", "\\t");
        }

        private static string Unescape(string text)
        {
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (c == '\\' && i + 1 < text.Length)
                {
                    char n = text[i + 1];
                    if (n == 'n') { sb.Append('\n'); i++; continue; }
                    if (n == 'r') { sb.Append('\r'); i++; continue; }
                    if (n == 't') { sb.Append('\t'); i++; continue; }
                    if (n == '\\') { sb.Append('\\'); i++; continue; }
                }
                sb.Append(c);
            }
            return sb.ToString();
        }

        public static string Translate(string text)
        {
            if (!IsEnglish || string.IsNullOrEmpty(text)) return text;
            EnsureLegacyLoaded();
            string value;
            if (LegacyEn.TryGetValue(text, out value)) return value;
            if (LegacyEnTrimmed.TryGetValue(text.Trim(), out value)) return value;
            if (!HasChinese(text)) return text;
            // Dynamic captions are assembled from smaller built-in pieces
            // (for example status + count + unit).  Replace only longer or
            // punctuated phrases so external names are not touched.
            string result = text;
            for (int i = 0; i < PhraseEn.Count; i++)
            {
                string from = PhraseEn[i].Key;
                if (from.Length == 0 || result.IndexOf(from, StringComparison.Ordinal) < 0) continue;
                result = result.Replace(from, PhraseEn[i].Value);
            }
            if (result != text) return result;
            return text;
        }

        private static bool HasChinese(string text)
        {
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (c >= 0x4E00 && c <= 0x9FFF) return true;
            }
            return false;
        }

        public static void EnableUiTranslation()
        {
            if (_uiTimer != null) return;
            _uiTimer = new Timer();
            _uiTimer.Interval = 300;
            _uiTimer.Tick += delegate
            {
                if (!IsEnglish) return;
                try
                {
                    FormCollection forms = Application.OpenForms;
                    for (int i = 0; i < forms.Count; i++) ApplyToForm(forms[i]);
                }
                catch { }
            };
            _uiTimer.Start();
        }

        private static void ApplyToForm(Form form)
        {
            if (form == null || form.IsDisposed) return;
            ApplyControl(form, new HashSet<Control>());
        }

        private static void ApplyControl(Control control, HashSet<Control> seen)
        {
            if (control == null || control.IsDisposed || !seen.Add(control)) return;
            // TextBox / ComboBox / ListBox often hold external data (customer,
            // scheme, Excel values), so never overwrite their text.  Other
            // controls only carry built-in captions.
            bool dataControl = control is TextBoxBase || control is ComboBox || control is ListBox || control is DataGridView;
            if (!dataControl)
            {
                string text = control.Text;
                string translated = Translate(text);
                if (!ReferenceEquals(text, translated) && text != translated)
                {
                    try { control.Text = translated; } catch { }
                }
            }
            DataGridView grid = control as DataGridView;
            if (grid != null && string.Equals(grid.Tag as string, "uiHeaders", StringComparison.Ordinal))
            {
                try
                {
                    foreach (DataGridViewColumn col in grid.Columns)
                    {
                        if (col == null || string.IsNullOrEmpty(col.HeaderText)) continue;
                        string h = Translate(col.HeaderText);
                        if (h != col.HeaderText) col.HeaderText = h;
                    }
                }
                catch { }
            }
            ContextMenuStrip menu = control.ContextMenuStrip;
            if (menu != null) ApplyToolStrip(menu);
            ToolStrip strip = control as ToolStrip;
            if (strip != null) ApplyToolStrip(strip);
            foreach (Control child in control.Controls) ApplyControl(child, seen);
        }

        private static void ApplyToolStrip(ToolStrip strip)
        {
            if (strip == null) return;
            foreach (ToolStripItem item in strip.Items)
            {
                if (item == null) continue;
                string t = Translate(item.Text);
                if (t != item.Text) item.Text = t;
                ToolStripDropDownItem drop = item as ToolStripDropDownItem;
                if (drop != null && drop.HasDropDownItems) ApplyToolStrip(drop.DropDown);
            }
        }

        private static string LegacyLookupExact(string text)
        {
            EnsureLegacyLoaded();
            string value;
            if (LegacyEn.TryGetValue(text, out value)) return value;
            if (LegacyEnTrimmed.TryGetValue(text.Trim(), out value)) return value;
            return null;
        }

        // Message boxes are not WinForms controls, so callers use these
        // wrappers; every built-in message body and caption goes through the
        // same resource lookup before display.
        public static DialogResult ShowMessageBox(string text)
        {
            return MessageBox.Show(Translate(text));
        }
        public static DialogResult ShowMessageBox(string text, string caption)
        {
            return MessageBox.Show(Translate(text), Translate(caption));
        }
        public static DialogResult ShowMessageBox(string text, string caption, MessageBoxButtons buttons)
        {
            return MessageBox.Show(Translate(text), Translate(caption), buttons);
        }
        public static DialogResult ShowMessageBox(string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon)
        {
            return MessageBox.Show(Translate(text), Translate(caption), buttons, icon);
        }
        public static DialogResult ShowMessageBox(string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon, MessageBoxDefaultButton defaultButton)
        {
            return MessageBox.Show(Translate(text), Translate(caption), buttons, icon, defaultButton);
        }
        public static DialogResult ShowMessageBox(string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon, MessageBoxDefaultButton defaultButton, MessageBoxOptions options)
        {
            return MessageBox.Show(Translate(text), Translate(caption), buttons, icon, defaultButton, options);
        }
        public static DialogResult ShowMessageBox(IWin32Window owner, string text)
        {
            return MessageBox.Show(owner, Translate(text));
        }
        public static DialogResult ShowMessageBox(IWin32Window owner, string text, string caption)
        {
            return MessageBox.Show(owner, Translate(text), Translate(caption));
        }
        public static DialogResult ShowMessageBox(IWin32Window owner, string text, string caption, MessageBoxButtons buttons)
        {
            return MessageBox.Show(owner, Translate(text), Translate(caption), buttons);
        }
        public static DialogResult ShowMessageBox(IWin32Window owner, string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon)
        {
            return MessageBox.Show(owner, Translate(text), Translate(caption), buttons, icon);
        }
        public static DialogResult ShowMessageBox(IWin32Window owner, string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon, MessageBoxDefaultButton defaultButton)
        {
            return MessageBox.Show(owner, Translate(text), Translate(caption), buttons, icon, defaultButton);
        }
        public static DialogResult ShowMessageBox(IWin32Window owner, string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon, MessageBoxDefaultButton defaultButton, MessageBoxOptions options)
        {
            return MessageBox.Show(owner, Translate(text), Translate(caption), buttons, icon, defaultButton, options);
        }
    }
}
