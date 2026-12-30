using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Printing;
using System.Globalization;
using System.IO;
using System.Windows.Forms;
using System.Xml;
using PdfiumViewer;

namespace LabelTool
{
    /// <summary>
    /// PDF imposition print page.  Source PDF pages stay vector; the imposed
    /// output is a vector PDF and is printed through an installed PDF reader
    /// command line, never through a bitmap copy of the pages.
    /// </summary>
    public class PdfPrintPage : ManagerPageBase
    {
        private class Preset
        {
            public string Name;
            public PdfLayout Layout = new PdfLayout();
            public bool Builtin;
        }

        private static readonly string SettingsFile = Path.Combine(AppPaths.ConfigDir, "pdf_print_layout.xml");
        private const int PreviewPadding = 10;
        private const int FieldLabelWidth = 78;
        private static readonly string PresetsFile = Path.Combine(AppPaths.ConfigDir, "pdf_print_presets.xml");

        private PdfDocument _pdf;
        private string _pdfPath = "";
        private PdfLayout _layout = new PdfLayout();
        private PdfPlan _plan;
        private bool _loading;
        private bool _busy;
        private bool _previewRendering;
        private ToolTip _tip;
        private readonly List<Preset> _presets = new List<Preset>();
        private Timer _groupTimer;

        private ComboBox _cmbPreset;
        private Button _btnSavePreset;
        private Button _btnDeletePreset;
        private TextBox _txtFile;
        private Button _btnChoose;
        private Label _lblPageInfo;
        private NumericUpDown _numPaperW, _numPaperH, _numCols, _numRows, _numLabelW, _numLabelH;
        private NumericUpDown _numGapX, _numGapY, _numMarginLeft, _numMarginTop, _numOffsetX, _numOffsetY;
        private NumericUpDown _numScale, _numStartPage, _numSkipSlots, _numRangeFrom, _numRangeTo, _numPreviewSheet;
        private NumericUpDown _numCopies;
        private ComboBox _cmbRotation, _cmbDpi, _cmbPrinter, _cmbRange, _cmbScaleMode;
        private CheckBox _chkAlternate;
        private class GroupRowEditor
        {
            public Panel Row;
            public TextBox Name;
            public NumericUpDown From;
            public NumericUpDown To;
            public Button Delete;
        }
        private const int GroupNameWidth = 240;
        private const int GroupNumWidth = 70;
        private const int GroupDelWidth = 30;
        private readonly List<GroupRowEditor> _groupEditors = new List<GroupRowEditor>();
        private FlowLayoutPanel _groupsPanel;
        private Label _lblGroupStatus;
        private Button _btnAddGroup, _btnClearGroups;
        private bool _groupsLoading;
        private Button _btnPrint, _btnExport;
        private Button _btnPrinterProps;
        private Button _btnEqualize;
        private PictureBox _picPreview;
        private Panel _previewScroll;
        private Button _btnZoomIn, _btnZoomOut, _btnZoomFit;
        private Label _lblPreviewInfo, _lblSummary, _lblStatus, _lblZoom;
        private double _previewZoom = 1.0;

        public PdfPrintPage(ManagerShellForm host) : base(host)
        {
            LoadSettings();
            LoadPresets();
            _tip = new ToolTip();
            BuildUi();
            LoadControlsFromLayout(_layout);
            FillPresetCombo();
            TryLoadLastPdf();
        }

        // ------------------------------------------------------------
        // Settings and presets
        // ------------------------------------------------------------
        private static float AttrSignedFloat(XmlElement e, string name, float fallback)
        {
            float v;
            if (e != null && float.TryParse(e.GetAttribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out v) && v > -10000f && v < 10000f) return v;
            return fallback;
        }

        private static float AttrFloat(XmlElement e, string name, float fallback)
        {
            float v;
            if (e != null && float.TryParse(e.GetAttribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out v) && v >= 0f && v < 10000f) return v;
            return fallback;
        }

        private static int AttrInt(XmlElement e, string name, int fallback)
        {
            int v;
            if (e != null && int.TryParse(e.GetAttribute(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out v)) return v;
            return fallback;
        }

        private static bool AttrBool(XmlElement e, string name, bool fallback)
        {
            if (e == null) return fallback;
            string v = e.GetAttribute(name);
            if (string.IsNullOrEmpty(v)) return fallback;
            return string.Equals(v, "true", StringComparison.OrdinalIgnoreCase) || v == "1";
        }

        private static void AttachLayoutAttrs(XmlElement e, PdfLayout l)
        {
            e.SetAttribute("paperW", l.PaperW.ToString("0.###", CultureInfo.InvariantCulture));
            e.SetAttribute("paperH", l.PaperH.ToString("0.###", CultureInfo.InvariantCulture));
            e.SetAttribute("labelW", l.LabelW.ToString("0.###", CultureInfo.InvariantCulture));
            e.SetAttribute("labelH", l.LabelH.ToString("0.###", CultureInfo.InvariantCulture));
            e.SetAttribute("gapX", l.GapX.ToString("0.###", CultureInfo.InvariantCulture));
            e.SetAttribute("gapY", l.GapY.ToString("0.###", CultureInfo.InvariantCulture));
            e.SetAttribute("marginLeft", l.MarginLeft.ToString("0.###", CultureInfo.InvariantCulture));
            e.SetAttribute("marginTop", l.MarginTop.ToString("0.###", CultureInfo.InvariantCulture));
            e.SetAttribute("offsetX", l.OffsetX.ToString("0.###", CultureInfo.InvariantCulture));
            e.SetAttribute("offsetY", l.OffsetY.ToString("0.###", CultureInfo.InvariantCulture));
            e.SetAttribute("scale", l.Scale.ToString("0.###", CultureInfo.InvariantCulture));
            e.SetAttribute("scaleMode", l.ScaleMode.ToString(CultureInfo.InvariantCulture));
            e.SetAttribute("cols", l.Cols.ToString(CultureInfo.InvariantCulture));
            e.SetAttribute("rows", l.Rows.ToString(CultureInfo.InvariantCulture));
            e.SetAttribute("rotation", l.Rotation.ToString(CultureInfo.InvariantCulture));
            e.SetAttribute("dpi", l.Dpi.ToString(CultureInfo.InvariantCulture));
            e.SetAttribute("skipSlots", l.SkipSlots.ToString(CultureInfo.InvariantCulture));
            e.SetAttribute("alternate", l.Alternate ? "true" : "false");
        }

        private static void ReadLayoutAttrs(XmlElement e, PdfLayout l)
        {
            l.PaperW = AttrFloat(e, "paperW", l.PaperW);
            l.PaperH = AttrFloat(e, "paperH", l.PaperH);
            l.LabelW = AttrFloat(e, "labelW", l.LabelW);
            l.LabelH = AttrFloat(e, "labelH", l.LabelH);
            l.GapX = AttrFloat(e, "gapX", l.GapX);
            l.GapY = AttrFloat(e, "gapY", l.GapY);
            l.MarginLeft = AttrFloat(e, "marginLeft", l.MarginLeft);
            l.MarginTop = AttrFloat(e, "marginTop", l.MarginTop);
            l.OffsetX = AttrSignedFloat(e, "offsetX", l.OffsetX);
            l.OffsetY = AttrSignedFloat(e, "offsetY", l.OffsetY);
            l.Scale = AttrFloat(e, "scale", l.Scale);
            l.ScaleMode = AttrInt(e, "scaleMode", l.ScaleMode) == 1 ? 1 : 0;
            l.Cols = Math.Max(1, Math.Min(100, AttrInt(e, "cols", l.Cols)));
            l.Rows = Math.Max(1, Math.Min(100, AttrInt(e, "rows", l.Rows)));
            l.Rotation = NormalizeRotation(AttrInt(e, "rotation", l.Rotation));
            l.Dpi = NormalizeDpi(AttrInt(e, "dpi", l.Dpi));
            l.SkipSlots = Math.Max(0, Math.Min(1000, AttrInt(e, "skipSlots", l.SkipSlots)));
            l.Alternate = AttrBool(e, "alternate", l.Alternate);
        }

        private static int NormalizeRotation(int r)
        {
            r = r % 360;
            if (r < 0) r += 360;
            if (r < 45 || r >= 315) return 0;
            if (r < 135) return 90;
            if (r < 225) return 180;
            return 270;
        }

        private static int NormalizeDpi(int dpi)
        {
            if (dpi <= 110) return 96;
            if (dpi >= 250) return 300;
            return 150;
        }

        private void LoadSettings()
        {
            try
            {
                if (!File.Exists(SettingsFile)) return;
                XmlDocument doc = new XmlDocument();
                doc.Load(SettingsFile);
                XmlElement e = doc.DocumentElement;
                if (e == null) return;
                PdfLayout l = new PdfLayout();
                if (!string.Equals(e.GetAttribute("version"), "2", StringComparison.Ordinal))
                {
                    // The first PDF-print version used different factory
                    // defaults (100×50, gaps 1, rows 5).  The new defaults are
                    // requested by the customer; keep only the remembered file
                    // and printer when upgrading that old settings file.
                    l.Printer = e.GetAttribute("printer") ?? "";
                    l.PdfPath = e.GetAttribute("pdf") ?? "";
                    _layout = l;
                    return;
                }
                ReadLayoutAttrs(e, l);
                l.RangeMode = Math.Max(0, Math.Min(2, AttrInt(e, "rangeMode", l.RangeMode)));
                l.RangeFrom = Math.Max(1, AttrInt(e, "rangeFrom", l.RangeFrom));
                l.RangeTo = Math.Max(1, AttrInt(e, "rangeTo", l.RangeTo));
                l.StartPage = Math.Max(1, AttrInt(e, "startPage", l.StartPage));
                l.Copies = Math.Max(1, Math.Min(99, AttrInt(e, "copies", 1)));
                l.Groups = e.GetAttribute("groups") ?? "";
                l.Printer = e.GetAttribute("printer") ?? "";
                l.PdfPath = e.GetAttribute("pdf") ?? "";
                _layout = l;
            }
            catch { _layout = new PdfLayout(); }
        }

        private void SaveSettings()
        {
            try
            {
                if (_loading || _numPaperW == null) return;
                SaveLayoutToXml(ReadLayout());
            }
            catch { }
        }

        /// <summary>
        /// Writes one layout to disk.  "One-click equal spacing" builds the new
        /// layout arithmetically and saves it through this method, so the file
        /// can never disagree with the numbers shown in the boxes.
        /// </summary>
        private void SaveLayoutToXml(PdfLayout l)
        {
            if (l == null) return;
            try
            {
                XmlDocument doc = new XmlDocument();
                XmlElement e = doc.CreateElement("PdfPrintLayout");
                doc.AppendChild(e);
                AttachLayoutAttrs(e, l);
                e.SetAttribute("version", "2");
                e.SetAttribute("rangeMode", l.RangeMode.ToString(CultureInfo.InvariantCulture));
                e.SetAttribute("rangeFrom", l.RangeFrom.ToString(CultureInfo.InvariantCulture));
                e.SetAttribute("rangeTo", l.RangeTo.ToString(CultureInfo.InvariantCulture));
                e.SetAttribute("startPage", l.StartPage.ToString(CultureInfo.InvariantCulture));
                e.SetAttribute("copies", l.Copies.ToString(CultureInfo.InvariantCulture));
                e.SetAttribute("groups", l.Groups ?? "");
                e.SetAttribute("printer", l.Printer ?? "");
                e.SetAttribute("pdf", l.PdfPath ?? "");
                doc.Save(SettingsFile);
            }
            catch { }
        }

        private void AddBuiltin(string key, float paperW, float paperH, float labelW, float labelH, int cols, int rows)
        {
            Preset p = new Preset();
            p.Name = Localization.T(key);
            p.Builtin = true;
            p.Layout = new PdfLayout();
            p.Layout.PaperW = paperW;
            p.Layout.PaperH = paperH;
            p.Layout.LabelW = labelW;
            p.Layout.LabelH = labelH;
            p.Layout.Cols = cols;
            p.Layout.Rows = rows;
            p.Layout.GapX = 1f;
            p.Layout.GapY = 1f;
            p.Layout.MarginLeft = 1f;
            p.Layout.MarginTop = 1f;
            p.Layout.Scale = 100f;
            p.Layout.Rotation = 0;
            p.Layout.Dpi = 150;
            p.Layout.SkipSlots = 0;
            p.Layout.Alternate = false;
            _presets.Add(p);
        }

        private void LoadPresets()
        {
            _presets.Clear();
            AddBuiltin("pdf.preset.default_106x40", 106, 40, 50, 38, 2, 1);
            _presets[_presets.Count - 1].Layout.GapX = 3f;
            _presets[_presets.Count - 1].Layout.GapY = 3f;
            AddBuiltin("pdf.preset.a4_2x3", 210, 297, 100, 90, 2, 3);
            AddBuiltin("pdf.preset.a4_2x4", 210, 297, 100, 60, 2, 4);
            AddBuiltin("pdf.preset.a4_2x5", 210, 297, 100, 50, 2, 5);
            AddBuiltin("pdf.preset.a4_2x6", 210, 297, 100, 40, 2, 6);
            AddBuiltin("pdf.preset.a4_2x8", 210, 297, 100, 30, 2, 8);
            AddBuiltin("pdf.preset.a4_1x8", 210, 297, 190, 32, 1, 8);
            try
            {
                if (!File.Exists(PresetsFile)) return;
                XmlDocument doc = new XmlDocument();
                doc.Load(PresetsFile);
                XmlNodeList nodes = doc.SelectNodes("//Preset");
                if (nodes == null) return;
                foreach (XmlNode n in nodes)
                {
                    XmlElement e = n as XmlElement;
                    if (e == null) continue;
                    string name = e.GetAttribute("name");
                    if (string.IsNullOrWhiteSpace(name)) continue;
                    Preset p = new Preset();
                    p.Name = name.Trim();
                    p.Builtin = false;
                    p.Layout = new PdfLayout();
                    ReadLayoutAttrs(e, p.Layout);
                    _presets.Add(p);
                }
            }
            catch { }
        }

        private void SavePresets()
        {
            try
            {
                XmlDocument doc = new XmlDocument();
                XmlElement root = doc.CreateElement("Presets");
                doc.AppendChild(root);
                foreach (Preset p in _presets)
                {
                    if (p.Builtin) continue;
                    XmlElement e = doc.CreateElement("Preset");
                    e.SetAttribute("name", p.Name);
                    AttachLayoutAttrs(e, p.Layout);
                    root.AppendChild(e);
                }
                doc.Save(PresetsFile);
            }
            catch { }
        }

        private void FillPresetCombo()
        {
            _loading = true;
            try
            {
                _cmbPreset.Items.Clear();
                _cmbPreset.Items.Add(Localization.T("pdf.preset.custom"));
                for (int i = 0; i < _presets.Count; i++) _cmbPreset.Items.Add(_presets[i].Name);
                _cmbPreset.SelectedIndex = 0;
                UpdatePresetButtons();
            }
            finally { _loading = false; }
        }

        private Preset FindPresetByName(string name)
        {
            for (int i = 0; i < _presets.Count; i++) if (_presets[i].Name == name) return _presets[i];
            return null;
        }

        private void UpdatePresetButtons()
        {
            if (_btnDeletePreset == null) return;
            Preset p = _cmbPreset.SelectedItem == null ? null : FindPresetByName(_cmbPreset.SelectedItem.ToString());
            _btnDeletePreset.Enabled = p != null && !p.Builtin;
        }

        private void OnPresetChanged()
        {
            if (_loading) return;
            if (_cmbPreset.SelectedItem == null) { UpdatePresetButtons(); return; }
            string customLabel = Localization.T("pdf.preset.custom");
            if (string.Equals(_cmbPreset.SelectedItem.ToString(), customLabel, StringComparison.Ordinal))
            {
                UpdatePresetButtons();
                SetStatus(Localization.T("pdf.preset.custom_hint"));
                return;
            }
            Preset p = FindPresetByName(_cmbPreset.SelectedItem.ToString());
            if (p == null) { UpdatePresetButtons(); return; }
            _loading = true;
            try
            {
                _numPaperW.Value = ClampNum(_numPaperW, p.Layout.PaperW);
                _numPaperH.Value = ClampNum(_numPaperH, p.Layout.PaperH);
                _numLabelW.Value = ClampNum(_numLabelW, p.Layout.LabelW);
                _numLabelH.Value = ClampNum(_numLabelH, p.Layout.LabelH);
                _numCols.Value = Math.Max(1, Math.Min(100, p.Layout.Cols));
                _numRows.Value = Math.Max(1, Math.Min(100, p.Layout.Rows));
                _numGapX.Value = ClampNum(_numGapX, p.Layout.GapX);
                _numGapY.Value = ClampNum(_numGapY, p.Layout.GapY);
                _numMarginLeft.Value = ClampNum(_numMarginLeft, p.Layout.MarginLeft);
                _numMarginTop.Value = ClampNum(_numMarginTop, p.Layout.MarginTop);
                _numOffsetX.Value = ClampNum(_numOffsetX, p.Layout.OffsetX);
                _numOffsetY.Value = ClampNum(_numOffsetY, p.Layout.OffsetY);
                _numScale.Value = ClampNum(_numScale, p.Layout.Scale);
                _cmbScaleMode.SelectedIndex = p.Layout.ScaleMode == 1 ? 1 : 0;
                UpdateScaleEnabled();
                _cmbRotation.SelectedIndex = Math.Max(0, Math.Min(3, NormalizeRotation(p.Layout.Rotation) / 90));
                _cmbDpi.SelectedIndex = DpiIndex(p.Layout.Dpi);
                _numSkipSlots.Value = Math.Max(0, Math.Min(1000, p.Layout.SkipSlots));
                _chkAlternate.Checked = p.Layout.Alternate;
            }
            finally { _loading = false; }
            UpdatePresetButtons();
            OnLayoutChanged();
        }

        private static int DpiIndex(int dpi)
        {
            int d = NormalizeDpi(dpi);
            if (d <= 96) return 0;
            if (d >= 300) return 2;
            return 1;
        }

        private void UpdateScaleEnabled()
        {
            if (_numScale != null && _cmbScaleMode != null) _numScale.Enabled = _cmbScaleMode.SelectedIndex == 1;
        }

        // ------------------------------------------------------------
        // Custom groups: one row per group (name, from page, to page)
        // ------------------------------------------------------------
        private void AddGroupHeaderLabel(Panel header, string text, int x)
        {
            Label l = ManagerTheme.MakeLabel(text, ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            l.AutoSize = false;
            l.Size = new Size(120, 20);
            l.Location = new Point(x, 2);
            l.TextAlign = ContentAlignment.MiddleLeft;
            header.Controls.Add(l);
        }

        private Control BuildGroupEditor()
        {
            Panel container = new Panel();
            container.Dock = DockStyle.Fill;
            container.Margin = new Padding(0, 2, 0, 2);
            container.BackColor = Color.White;

            _groupsPanel = new FlowLayoutPanel();
            _groupsPanel.Dock = DockStyle.Fill;
            _groupsPanel.FlowDirection = FlowDirection.TopDown;
            _groupsPanel.WrapContents = false;
            _groupsPanel.AutoScroll = true;
            _groupsPanel.BackColor = Color.White;
            _groupsPanel.Padding = new Padding(0);
            _groupsPanel.Resize += delegate { RelayoutGroupRows(); };

            // Action line first: add / clear buttons and the status text, all on
            // one line directly under the section title.
            Panel actions = new Panel();
            actions.Dock = DockStyle.Top;
            actions.Height = 30;
            actions.BackColor = Color.White;
            actions.Margin = new Padding(0);

            _btnAddGroup.Location = new Point(2, 2);
            _btnAddGroup.Size = new Size(110, 26);
            actions.Controls.Add(_btnAddGroup);
            _btnClearGroups.Location = new Point(118, 2);
            _btnClearGroups.Size = new Size(100, 26);
            actions.Controls.Add(_btnClearGroups);
            _lblGroupStatus.Location = new Point(226, 4);
            _lblGroupStatus.Height = 24;
            _lblGroupStatus.Width = 600;
            _lblGroupStatus.TextAlign = ContentAlignment.MiddleLeft;
            actions.Controls.Add(_lblGroupStatus);
            actions.Resize += delegate
            {
                _lblGroupStatus.Width = Math.Max(120, actions.ClientSize.Width - 232);
            };

            // Group rows fill the space below the action line.  No table header
            // is drawn; the row layout is name box, from page, to page, delete.
            container.Controls.Add(_groupsPanel);
            container.Controls.Add(actions);
            return container;
        }
        private NumericUpDown MakeGroupNum(int max)
        {
            NumericUpDown n = new NumericUpDown();
            n.Minimum = 1;
            n.Maximum = Math.Max(1, max);
            n.DecimalPlaces = 0;
            n.Increment = 1;
            n.TextAlign = HorizontalAlignment.Right;
            n.BorderStyle = BorderStyle.FixedSingle;
            return n;
        }

        private int CurrentPdfPageMax()
        {
            return _pdf != null && _pdf.PageCount > 0 ? _pdf.PageCount : 9999;
        }

        private GroupRowEditor AddGroupRow(string name, int from, int to)
        {
            if (_groupsPanel == null) return null;
            int max = CurrentPdfPageMax();
            GroupRowEditor ed = new GroupRowEditor();
            Panel row = new Panel();
            row.Height = 30;
            row.Width = Math.Max(360, _groupsPanel.ClientSize.Width - 22);
            row.Margin = new Padding(0, 1, 0, 1);
            row.BackColor = Color.White;

            TextBox tb = new TextBox();
            tb.Location = new Point(2, 4);
            tb.Width = GroupNameWidth;
            tb.Text = name ?? "";
            row.Controls.Add(tb);

            NumericUpDown f = MakeGroupNum(max);
            f.Location = new Point(GroupNameWidth + 10, 2);
            f.Width = GroupNumWidth;
            f.Value = Math.Max(1, Math.Min(max, from <= 0 ? 1 : from));
            row.Controls.Add(f);

            NumericUpDown t = MakeGroupNum(max);
            t.Location = new Point(GroupNameWidth + GroupNumWidth + 20, 2);
            t.Width = GroupNumWidth;
            t.Value = Math.Max(1, Math.Min(max, to <= 0 ? 1 : to));
            row.Controls.Add(t);

            Button del = ManagerTheme.MakeButton("×", false);
            del.Size = new Size(GroupDelWidth, 24);
            del.Location = new Point(GroupNameWidth + 2 * GroupNumWidth + 30, 2);
            if (_tip != null) _tip.SetToolTip(del, Localization.T("pdf.groups.delete_tip"));
            row.Controls.Add(del);

            ed.Row = row;
            ed.Name = tb;
            ed.From = f;
            ed.To = t;
            ed.Delete = del;
            _groupEditors.Add(ed);
            _groupsPanel.Controls.Add(row);

            tb.TextChanged += delegate { OnGroupNameChanged(); };
            f.ValueChanged += delegate { OnGroupValueChanged(); };
            t.ValueChanged += delegate { OnGroupValueChanged(); };
            del.Click += delegate { RemoveGroupRow(ed); };
            return ed;
        }

        private void RelayoutGroupRows()
        {
            if (_groupsPanel == null) return;
            int w = Math.Max(360, _groupsPanel.ClientSize.Width - 22);
            for (int i = 0; i < _groupEditors.Count; i++)
            {
                if (_groupEditors[i].Row != null) _groupEditors[i].Row.Width = w;
            }
        }

        private void OnGroupNameChanged()
        {
            if (_groupsLoading) return;
            if (_groupTimer != null) { _groupTimer.Stop(); _groupTimer.Start(); }
        }

        private void OnGroupValueChanged()
        {
            if (_groupsLoading) return;
            UpdateGroupStatus();
            OnLayoutChanged();
        }

        private void OnGroupTimerTick()
        {
            UpdateGroupStatus();
            OnLayoutChanged();
        }

        private void RemoveGroupRow(GroupRowEditor ed)
        {
            if (ed == null) return;
            _groupEditors.Remove(ed);
            if (_groupsPanel != null && _groupsPanel.Controls.Contains(ed.Row)) _groupsPanel.Controls.Remove(ed.Row);
            try { ed.Row.Dispose(); } catch { }
            UpdateGroupStatus();
            OnLayoutChanged();
        }

        private void ClearGroups()
        {
            if (_groupEditors.Count == 0) return;
            if (Localization.ShowMessageBox(this, Localization.T("pdf.groups.clear_confirm"), Localization.T("pdf.groups.title"),
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            _groupsLoading = true;
            try
            {
                foreach (GroupRowEditor ed in _groupEditors.ToArray())
                {
                    if (_groupsPanel != null && _groupsPanel.Controls.Contains(ed.Row)) _groupsPanel.Controls.Remove(ed.Row);
                    try { ed.Row.Dispose(); } catch { }
                }
                _groupEditors.Clear();
            }
            finally { _groupsLoading = false; }
            UpdateGroupStatus();
            OnLayoutChanged();
        }

        private void AddGroupClick()
        {
            if (_groupEditors.Count >= 100) return;
            int pageCount = _pdf != null ? _pdf.PageCount : 0;
            int from = 1;
            int to = pageCount > 0 ? pageCount : 10;
            if (_groupEditors.Count > 0)
            {
                int maxTo = 0;
                for (int i = 0; i < _groupEditors.Count; i++) maxTo = Math.Max(maxTo, (int)_groupEditors[i].To.Value);
                from = maxTo + 1;
                if (pageCount > 0)
                {
                    if (from > pageCount) from = pageCount;
                    to = pageCount;
                }
                else to = from + 9;
            }
            string name = Localization.Format("pdf.groups.default_name", _groupEditors.Count + 1);
            _groupsLoading = true;
            try { AddGroupRow(name, from, to); }
            finally { _groupsLoading = false; }
            UpdateGroupStatus();
            OnLayoutChanged();
        }

        /// <summary>
        /// Serialises the visible group rows into the same "name:from-to;..."
        /// text the imposition planner already understands.
        /// </summary>
        private string BuildGroupsText()
        {
            if (_groupEditors.Count == 0) return "";
            List<string> parts = new List<string>();
            for (int i = 0; i < _groupEditors.Count; i++)
            {
                GroupRowEditor ed = _groupEditors[i];
                int a = (int)ed.From.Value;
                int b = (int)ed.To.Value;
                if (a > b) { int tmp = a; a = b; b = tmp; }
                string name = (ed.Name.Text ?? "").Trim();
                name = name.Replace(":", " ").Replace("：", " ").Replace(";", " ").Replace("；", " ").Replace("=", " ");
                name = name.Replace(",", " ").Replace("，", " ");
                if (name.Length > 0) parts.Add(name + ":" + a.ToString(CultureInfo.InvariantCulture) + "-" + b.ToString(CultureInfo.InvariantCulture));
                else parts.Add(a.ToString(CultureInfo.InvariantCulture) + "-" + b.ToString(CultureInfo.InvariantCulture));
            }
            return string.Join(";", parts.ToArray());
        }

        private void LoadGroupsFromText(string text)
        {
            if (_groupsPanel == null) return;
            _groupsLoading = true;
            try
            {
                foreach (GroupRowEditor ed in _groupEditors.ToArray())
                {
                    if (_groupsPanel.Controls.Contains(ed.Row)) _groupsPanel.Controls.Remove(ed.Row);
                    try { ed.Row.Dispose(); } catch { }
                }
                _groupEditors.Clear();
                string all = text ?? "";
                if (all.Trim().Length > 0)
                {
                    string[] lines = all.Replace(";", "\n").Replace("；", "\n").Split(new char[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                    for (int li = 0; li < lines.Length; li++)
                    {
                        string line = lines[li].Trim();
                        if (line.Length == 0) continue;
                        string name = "";
                        string rest = line;
                        int sep = line.IndexOf(':');
                        if (sep < 0) sep = line.IndexOf('：');
                        if (sep < 0) sep = line.IndexOf('=');
                        if (sep >= 0)
                        {
                            name = line.Substring(0, sep).Trim();
                            rest = line.Substring(sep + 1).Trim();
                        }
                        string[] parts = rest.Split(new char[] { ',', '，' }, StringSplitOptions.RemoveEmptyEntries);
                        for (int pi = 0; pi < parts.Length; pi++)
                        {
                            string part = parts[pi].Trim();
                            if (part.Length == 0) continue;
                            int a, b;
                            int dash = part.IndexOf('-');
                            if (dash < 0)
                            {
                                if (!int.TryParse(part, out a)) continue;
                                b = a;
                            }
                            else
                            {
                                if (!int.TryParse(part.Substring(0, dash).Trim(), out a)) continue;
                                if (!int.TryParse(part.Substring(dash + 1).Trim(), out b)) continue;
                            }
                            if (a > b) { int tmp = a; a = b; b = tmp; }
                            AddGroupRow(name, a, b);
                        }
                    }
                }
            }
            finally { _groupsLoading = false; }
            UpdateGroupStatus();
        }

        private void UpdateGroupLimits()
        {
            int max = CurrentPdfPageMax();
            bool old = _groupsLoading;
            _groupsLoading = true;
            try
            {
                for (int i = 0; i < _groupEditors.Count; i++)
                {
                    GroupRowEditor ed = _groupEditors[i];
                    ed.From.Maximum = max;
                    ed.To.Maximum = max;
                }
            }
            finally { _groupsLoading = old; }
            UpdateGroupStatus();
        }

        private void UpdateGroupStatus()
        {
            if (_lblGroupStatus == null) return;
            if (_groupEditors.Count == 0)
                _lblGroupStatus.Text = Localization.T("pdf.groups.empty");
            else
                _lblGroupStatus.Text = Localization.Format("pdf.groups.count", _groupEditors.Count);
        }

        private void EqualizeLayout()
        {
            PdfLayout l = ReadLayout();
            if (l.Cols < 1 || l.Rows < 1 || l.LabelW <= 0 || l.LabelH <= 0) return;
            float freeX = l.PaperW - l.Cols * l.LabelW;
            float freeY = l.PaperH - l.Rows * l.LabelH;
            if (freeX < -0.001f || freeY < -0.001f)
            {
                ShowWarning(Localization.T("pdf.equal_no_space"));
                return;
            }
            float gapX = l.GapX;
            float marginLeft = l.MarginLeft;
            float gapY = l.GapY;
            float marginTop = l.MarginTop;
            if (l.Cols > 1)
            {
                gapX = freeX / (l.Cols + 1);
                marginLeft = gapX;
            }
            else
            {
                gapX = 0f;
                marginLeft = freeX / 2f;
            }
            if (l.Rows > 1)
            {
                gapY = freeY / (l.Rows + 1);
                marginTop = gapY;
            }
            else
            {
                gapY = 0f;
                marginTop = freeY / 2f;
            }
            _loading = true;
            try
            {
                _numGapX.Value = ClampNum(_numGapX, gapX);
                _numGapY.Value = ClampNum(_numGapY, gapY);
                _numMarginLeft.Value = ClampNum(_numMarginLeft, marginLeft);
                _numMarginTop.Value = ClampNum(_numMarginTop, marginTop);
                _numOffsetX.Value = 0;
                _numOffsetY.Value = 0;
            }
            finally { _loading = false; }
            PdfLayout saved = ReadLayout();
            saved.GapX = gapX;
            saved.GapY = gapY;
            saved.MarginLeft = marginLeft;
            saved.MarginTop = marginTop;
            saved.OffsetX = 0f;
            saved.OffsetY = 0f;
            SaveLayoutToXml(saved);
            UpdateLayoutSummary();
            RefreshPreview(false);
            SetStatus(Localization.Format("pdf.equal_done",
                gapX.ToString("0.##", CultureInfo.InvariantCulture),
                gapY.ToString("0.##", CultureInfo.InvariantCulture)));
        }

        private static decimal ClampNum(NumericUpDown n, float v)
        {
            decimal d = (decimal)v;
            if (d < n.Minimum) d = n.Minimum;
            if (d > n.Maximum) d = n.Maximum;
            return d;
        }

        private void SaveCurrentAsPreset()
        {
            string name = PromptPresetName(Localization.T("pdf.preset.name_default"));
            if (name == null) return;
            name = name.Trim();
            if (name.Length == 0) return;
            if (string.Equals(name, Localization.T("pdf.preset.custom"), StringComparison.Ordinal))
            {
                Localization.ShowMessageBox(this, Localization.T("pdf.preset.exists_builtin"), Localization.T("pdf.preset.name_title"),
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            Preset existing = FindPresetByName(name);
            if (existing != null && existing.Builtin)
            {
                Localization.ShowMessageBox(this, Localization.T("pdf.preset.exists_builtin"), Localization.T("pdf.preset.name_title"),
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (existing != null)
            {
                if (Localization.ShowMessageBox(this, Localization.T("pdf.preset.overwrite"), Localization.T("pdf.preset.name_title"),
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            }
            PdfLayout layout = ReadLayout();
            Preset p = existing;
            if (p == null)
            {
                p = new Preset();
                p.Name = name;
                p.Builtin = false;
                _presets.Add(p);
            }
            p.Layout = new PdfLayout();
            p.Layout.PaperW = layout.PaperW;
            p.Layout.PaperH = layout.PaperH;
            p.Layout.LabelW = layout.LabelW;
            p.Layout.LabelH = layout.LabelH;
            p.Layout.Cols = layout.Cols;
            p.Layout.Rows = layout.Rows;
            p.Layout.GapX = layout.GapX;
            p.Layout.GapY = layout.GapY;
            p.Layout.MarginLeft = layout.MarginLeft;
            p.Layout.MarginTop = layout.MarginTop;
            p.Layout.OffsetX = layout.OffsetX;
            p.Layout.OffsetY = layout.OffsetY;
            p.Layout.Scale = layout.Scale;
            p.Layout.Rotation = layout.Rotation;
            p.Layout.Dpi = layout.Dpi;
            p.Layout.SkipSlots = layout.SkipSlots;
            p.Layout.Alternate = layout.Alternate;
            SavePresets();
            FillPresetCombo();
            _loading = true;
            try { _cmbPreset.SelectedItem = p.Name; } finally { _loading = false; }
            UpdatePresetButtons();
            SetStatus(Localization.T("pdf.preset.saved"));
        }

        private void DeleteCurrentPreset()
        {
            if (_cmbPreset.SelectedItem == null) return;
            Preset p = FindPresetByName(_cmbPreset.SelectedItem.ToString());
            if (p == null || p.Builtin) return;
            if (Localization.ShowMessageBox(this, Localization.Format("pdf.preset.delete_confirm", p.Name), Localization.T("pdf.preset.name_title"),
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            _presets.Remove(p);
            SavePresets();
            FillPresetCombo();
            SetStatus(Localization.T("pdf.preset.deleted"));
        }

        private string PromptPresetName(string defaultName)
        {
            using (Form f = new Form())
            {
                f.Text = Localization.T("pdf.preset.name_title");
                f.FormBorderStyle = FormBorderStyle.FixedDialog;
                f.StartPosition = FormStartPosition.CenterParent;
                f.MinimizeBox = false;
                f.MaximizeBox = false;
                f.ShowInTaskbar = false;
                f.Font = ManagerTheme.FontNormal;
                f.ClientSize = new Size(390, 150);
                Label l = ManagerTheme.MakeLabel(Localization.T("pdf.preset.name_label"), ManagerTheme.FontNormal, ManagerTheme.TextPrimary);
                l.Location = new Point(18, 20);
                l.AutoSize = true;
                f.Controls.Add(l);
                TextBox t = new TextBox();
                t.Location = new Point(20, 50);
                t.Width = 350;
                t.Text = defaultName ?? "";
                t.SelectAll();
                f.Controls.Add(t);
                Button ok = ManagerTheme.MakeButton(Localization.T("pdf.preset.ok"), true);
                ok.SetBounds(200, 100, 82, 30);
                ok.DialogResult = DialogResult.OK;
                f.Controls.Add(ok);
                Button cancel = ManagerTheme.MakeButton(Localization.T("pdf.preset.cancel"), false);
                cancel.SetBounds(290, 100, 82, 30);
                cancel.DialogResult = DialogResult.Cancel;
                f.Controls.Add(cancel);
                f.AcceptButton = ok;
                f.CancelButton = cancel;
                if (f.ShowDialog(this) != DialogResult.OK) return null;
                return t.Text;
            }
        }

        // ------------------------------------------------------------
        // UI
        // ------------------------------------------------------------
        private NumericUpDown MakeNum(float min, float max, float value, int decimals, float increment, int width)
        {
            NumericUpDown n = new NumericUpDown();
            n.DecimalPlaces = decimals;
            n.Minimum = (decimal)min;
            n.Maximum = (decimal)max;
            n.Increment = (decimal)increment;
            n.Value = Math.Max(n.Minimum, Math.Min(n.Maximum, (decimal)value));
            n.Width = width;
            n.TextAlign = HorizontalAlignment.Right;
            n.BorderStyle = BorderStyle.FixedSingle;
            n.Margin = new Padding(0);
            n.ValueChanged += delegate { OnLayoutChanged(); };
            return n;
        }

        private Control MakeField(string labelKey, Control control)
        {
            Panel p = new Panel();
            p.Height = 30;
            p.Margin = new Padding(0, 2, 8, 2);
            Label l = ManagerTheme.MakeLabel(Localization.T(labelKey), ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            l.AutoSize = true;
            l.Location = new Point(0, 7);
            p.Controls.Add(l);
            int x = l.PreferredWidth + 6;
            control.Location = new Point(x, 3);
            p.Controls.Add(control);
            p.Width = x + control.Width + 4;
            return p;
        }

        private FlowLayoutPanel MakeRow(params Control[] controls)
        {
            FlowLayoutPanel row = new FlowLayoutPanel();
            row.Dock = DockStyle.Fill;
            row.WrapContents = false;
            row.FlowDirection = FlowDirection.LeftToRight;
            row.Margin = new Padding(0);
            row.Padding = new Padding(0);
            row.BackColor = Color.White;
            for (int i = 0; i < controls.Length; i++) row.Controls.Add(controls[i]);
            return row;
        }

        /// <summary>
        /// Builds a label + field + trailing button row.  Every row built here
        /// uses the same label column width, so the PDF file box and the printer
        /// box always start at the same x and get exactly the same length.
        /// </summary>
        private Panel MakeFieldRow(string labelKey, Control field, Control trailing)
        {
            Panel row = new Panel();
            row.Dock = DockStyle.Fill;
            row.Margin = new Padding(0);
            Label l = ManagerTheme.MakeLabel(Localization.T(labelKey), ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            l.AutoSize = false;
            l.Size = new Size(FieldLabelWidth, 20);
            l.Location = new Point(0, 6);
            l.TextAlign = ContentAlignment.MiddleLeft;
            row.Controls.Add(l);
            field.Location = new Point(FieldLabelWidth, 3);
            row.Controls.Add(field);
            if (trailing != null) row.Controls.Add(trailing);
            row.Resize += delegate
            {
                int trailW = 0;
                if (trailing != null) trailW = trailing.Width + 8;
                int available = row.ClientSize.Width - FieldLabelWidth - trailW - 4;
                // One third shorter than the full row width, so the file box and
                // the printer box do not stretch across the whole panel.
                field.Width = Math.Max(80, available * 2 / 3);
                if (trailing != null)
                    trailing.Location = new Point(field.Right + 8, 1);
            };
            return row;
        }

        private void BuildUi()
        {
            _loading = true;
            _groupTimer = new Timer();
            _groupTimer.Interval = 400;
            _groupTimer.Tick += delegate { _groupTimer.Stop(); OnGroupTimerTick(); };
            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 3;
            root.BackColor = ManagerTheme.PageBackground;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 64F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 314F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            this.Controls.Add(root);

            Panel header = new Panel();
            header.Dock = DockStyle.Fill;
            header.BackColor = ManagerTheme.PageBackground;
            Label title = ManagerTheme.MakeLabel(Localization.T("pdf.title"), ManagerTheme.FontTitle, ManagerTheme.TextPrimary);
            title.Location = new Point(2, 2);
            header.Controls.Add(title);
            Label sub = ManagerTheme.MakeLabel(Localization.T("pdf.subtitle"), ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            sub.Location = new Point(4, 40);
            sub.AutoSize = false;
            sub.Height = 18;
            sub.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            sub.Width = 1000;
            header.Controls.Add(sub);
            header.Resize += delegate { sub.Width = Math.Max(200, header.ClientSize.Width - 8); };
            root.Controls.Add(header, 0, 0);

            TableLayoutPanel cfgArea = new TableLayoutPanel();
            cfgArea.Dock = DockStyle.Fill;
            cfgArea.ColumnCount = 2;
            cfgArea.RowCount = 1;
            cfgArea.BackColor = ManagerTheme.PageBackground;
            cfgArea.Margin = new Padding(0, 0, 0, 8);
            cfgArea.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 43F));
            cfgArea.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 57F));
            cfgArea.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.Controls.Add(cfgArea, 0, 1);

            RoundedPanel leftBox = new RoundedPanel();
            leftBox.Dock = DockStyle.Fill;
            leftBox.FillColor = Color.White;
            leftBox.BorderColor = ManagerTheme.Border;
            leftBox.Margin = new Padding(0, 0, 8, 0);
            leftBox.Padding = new Padding(12, 8, 12, 8);
            cfgArea.Controls.Add(leftBox, 0, 0);
            TableLayoutPanel leftGrid = new TableLayoutPanel();
            leftGrid.Dock = DockStyle.Fill;
            leftGrid.ColumnCount = 2;
            leftGrid.RowCount = 7;
            leftGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 72F));
            leftGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 28F));
            leftGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, 26F));
            leftGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, 34F));
            leftGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, 32F));
            leftGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, 32F));
            leftGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, 40F));
            leftGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, 32F));
            leftGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, 32F));
            leftBox.Controls.Add(leftGrid);
            Label lt = ManagerTheme.MakeLabel(Localization.T("pdf.section.print"), ManagerTheme.FontSection, ManagerTheme.TextPrimary);
            lt.Dock = DockStyle.Fill;
            lt.TextAlign = ContentAlignment.MiddleLeft;
            leftGrid.Controls.Add(lt, 0, 0);
            leftGrid.SetColumnSpan(lt, 2);

            RoundedPanel rightBox = new RoundedPanel();
            rightBox.Dock = DockStyle.Fill;
            rightBox.FillColor = Color.White;
            rightBox.BorderColor = ManagerTheme.Border;
            rightBox.Margin = new Padding(0);
            rightBox.Padding = new Padding(12, 8, 12, 8);
            cfgArea.Controls.Add(rightBox, 1, 0);
            TableLayoutPanel rightGrid = new TableLayoutPanel();
            rightGrid.Dock = DockStyle.Fill;
            rightGrid.ColumnCount = 1;
            rightGrid.RowCount = 7;
            rightGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            rightGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, 26F));
            rightGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, 30F));
            rightGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, 34F));
            rightGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, 34F));
            rightGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, 34F));
            rightGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, 24F));
            rightGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, 104F));
            rightBox.Controls.Add(rightGrid);
            Label rt = ManagerTheme.MakeLabel(Localization.T("pdf.section.paper"), ManagerTheme.FontSection, ManagerTheme.TextPrimary);
            rt.Dock = DockStyle.Fill;
            rt.TextAlign = ContentAlignment.MiddleLeft;
            rightGrid.Controls.Add(rt, 0, 0);

            _cmbPreset = new ComboBox();
            _cmbPreset.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbPreset.Width = 280;
            _cmbPreset.SelectedIndexChanged += delegate { OnPresetChanged(); };
            _btnSavePreset = ManagerTheme.MakeButton(Localization.T("pdf.preset.save"), false);
            _btnSavePreset.Size = new Size(118, 26);
            _btnSavePreset.Click += delegate { SaveCurrentAsPreset(); };
            _btnDeletePreset = ManagerTheme.MakeButton(Localization.T("pdf.preset.delete"), false);
            _btnDeletePreset.Size = new Size(96, 26);
            _btnDeletePreset.Click += delegate { DeleteCurrentPreset(); };
            _btnEqualize = ManagerTheme.MakeButton(Localization.T("pdf.equalize"), false);
            _btnEqualize.Size = new Size(150, 26);
            _btnEqualize.Click += delegate { EqualizeLayout(); };
            rightGrid.Controls.Add(MakeRow(MakeField("pdf.preset", _cmbPreset), _btnSavePreset, _btnDeletePreset), 0, 1);

            _txtFile = new TextBox();
            _txtFile.ReadOnly = true;
            _btnChoose = ManagerTheme.MakeButton(Localization.T("pdf.choose"), false);
            _btnChoose.Size = new Size(104, 26);
            _btnChoose.Click += delegate { ChoosePdf(); };
            Panel fileRow = MakeFieldRow("pdf.file", _txtFile, _btnChoose);
            leftGrid.Controls.Add(fileRow, 0, 1);
            leftGrid.SetColumnSpan(fileRow, 2);
            _lblPageInfo = ManagerTheme.MakeLabel(Localization.T("pdf.no_file"), ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblPageInfo.AutoSize = false;
            _lblPageInfo.AutoEllipsis = true;
            _lblPageInfo.Size = new Size(330, 20);
            _lblPageInfo.TextAlign = ContentAlignment.MiddleLeft;

            _numPaperW = MakeNum(20, 1000, _layout.PaperW, 1, 0.5f, 70);
            _numPaperH = MakeNum(20, 1000, _layout.PaperH, 1, 0.5f, 70);
            _numCols = MakeNum(1, 100, _layout.Cols, 0, 1, 50);
            _numRows = MakeNum(1, 100, _layout.Rows, 0, 1, 50);
            _numLabelW = MakeNum(5, 1000, _layout.LabelW, 1, 0.5f, 70);
            _numLabelH = MakeNum(5, 1000, _layout.LabelH, 1, 0.5f, 70);
            rightGrid.Controls.Add(MakeRow(
                MakeField("pdf.paper_width", _numPaperW), MakeField("pdf.paper_height", _numPaperH),
                MakeField("pdf.label_width", _numLabelW), MakeField("pdf.label_height", _numLabelH),
                MakeField("pdf.cols", _numCols), MakeField("pdf.rows", _numRows)), 0, 2);

            _numGapX = MakeNum(0, 500, _layout.GapX, 1, 0.5f, 70);
            _numGapY = MakeNum(0, 500, _layout.GapY, 1, 0.5f, 70);
            _numMarginLeft = MakeNum(0, 500, _layout.MarginLeft, 1, 0.5f, 70);
            _numMarginTop = MakeNum(0, 500, _layout.MarginTop, 1, 0.5f, 70);
            _numOffsetX = MakeNum(-100, 100, _layout.OffsetX, 1, 0.5f, 70);
            _numOffsetY = MakeNum(-100, 100, _layout.OffsetY, 1, 0.5f, 70);
            rightGrid.Controls.Add(MakeRow(
                MakeField("pdf.gap_x", _numGapX), MakeField("pdf.gap_y", _numGapY),
                MakeField("pdf.margin_left", _numMarginLeft), MakeField("pdf.margin_top", _numMarginTop),
                MakeField("pdf.offset_x", _numOffsetX), MakeField("pdf.offset_y", _numOffsetY)), 0, 3);

            _cmbRotation = new ComboBox();
            _cmbRotation.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbRotation.Width = 68;
            _cmbRotation.Items.AddRange(new object[] { "0°", "90°", "180°", "270°" });
            _cmbRotation.SelectedIndex = Math.Max(0, Math.Min(3, _layout.Rotation / 90));
            _cmbRotation.SelectedIndexChanged += delegate { OnLayoutChanged(); };
            _cmbDpi = new ComboBox();
            _cmbDpi.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbDpi.Width = 64;
            _cmbDpi.Items.AddRange(new object[] { "96", "150", "300" });
            _cmbDpi.SelectedIndex = DpiIndex(_layout.Dpi);
            _cmbDpi.SelectedIndexChanged += delegate { OnLayoutChanged(); };
            _cmbPrinter = new ComboBox();
            _cmbPrinter.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbPrinter.Width = 420;
            PopulatePrinters();
            _cmbPrinter.SelectedIndexChanged += delegate { SaveSettings(); };
            _btnPrinterProps = ManagerTheme.MakeButton(Localization.T("pdf.printer_props"), false);
            _btnPrinterProps.Size = new Size(104, 26);
            _btnPrinterProps.Click += delegate
            {
                if (_cmbPrinter.SelectedItem == null) return;
                try { PdfPrinterProperties.Show(this.Handle, _cmbPrinter.SelectedItem.ToString()); SaveSettings(); }
                catch (Exception ex) { ShowWarning(Localization.Format("pdf.printer_props_failed", ex.Message)); }
            };
            _btnPrint = ManagerTheme.MakeButton(Localization.T("pdf.print"), true);
            _btnPrint.Size = new Size(150, 44);
            _btnPrint.Font = new Font(ManagerTheme.FontNormal.FontFamily, 11f, FontStyle.Bold);
            _btnPrint.Click += delegate { OnPrintClick(); };
            _btnExport = ManagerTheme.MakeButton(Localization.T("pdf.export"), false);
            _btnExport.Size = new Size(150, 30);
            _btnExport.Click += delegate { OnExportClick(); };
            _lblStatus = ManagerTheme.MakeLabel("", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblStatus.AutoSize = false;
            _lblStatus.TextAlign = ContentAlignment.MiddleLeft;
            _lblStatus.Dock = DockStyle.Fill;
            leftGrid.Controls.Add(_lblStatus, 0, 6);
            leftGrid.SetColumnSpan(_lblStatus, 2);
            Panel printerRow = MakeFieldRow("pdf.printer", _cmbPrinter, _btnPrinterProps);
            leftGrid.Controls.Add(printerRow, 0, 2);
            leftGrid.SetColumnSpan(printerRow, 2);
            leftGrid.Controls.Add(_btnExport, 1, 3);
            _btnExport.Anchor = AnchorStyles.None;
            leftGrid.Controls.Add(_btnPrint, 1, 4);
            leftGrid.SetRowSpan(_btnPrint, 2);
            _btnPrint.Anchor = AnchorStyles.None;

            _cmbRange = new ComboBox();
            _cmbRange.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbRange.Width = 160;
            _cmbRange.Items.AddRange(new object[] {
                Localization.T("pdf.range.all"), Localization.T("pdf.range.current"), Localization.T("pdf.range.fromto") });
            _cmbRange.SelectedIndex = Math.Max(0, Math.Min(2, _layout.RangeMode));
            _cmbRange.SelectedIndexChanged += delegate { UpdateRangeControls(); OnLayoutChanged(); };
            _numRangeFrom = MakeNum(1, 1, _layout.RangeFrom <= 0 ? 1 : _layout.RangeFrom, 0, 1, 50);
            _numRangeFrom.ValueChanged += delegate { OnLayoutChanged(); };
            _numRangeTo = MakeNum(1, 1, _layout.RangeTo <= 0 ? 1 : _layout.RangeTo, 0, 1, 50);
            _numRangeTo.ValueChanged += delegate { OnLayoutChanged(); };
            _numStartPage = MakeNum(1, 100000, _layout.StartPage <= 0 ? 1 : _layout.StartPage, 0, 1, 56);
            _numStartPage.ValueChanged += delegate { OnLayoutChanged(); };
            _numSkipSlots = MakeNum(0, 1000, _layout.SkipSlots, 0, 1, 56);
            _numSkipSlots.ValueChanged += delegate { OnLayoutChanged(); };
            _numScale = MakeNum(5, 500, _layout.Scale <= 0 ? 100 : _layout.Scale, 1, 1, 64);
            _numScale.ValueChanged += delegate { OnLayoutChanged(); };
            _numCopies = MakeNum(1, 99, _layout.Copies <= 0 ? 1 : _layout.Copies, 0, 1, 50);
            _numCopies.ValueChanged += delegate { SaveSettings(); };
            _cmbScaleMode = new ComboBox();
            _cmbScaleMode.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbScaleMode.Width = 118;
            _cmbScaleMode.Items.AddRange(new object[] { Localization.T("pdf.scale.fit"), Localization.T("pdf.scale.percent") });
            _cmbScaleMode.SelectedIndex = _layout.ScaleMode == 1 ? 1 : 0;
            _cmbScaleMode.SelectedIndexChanged += delegate { UpdateScaleEnabled(); OnLayoutChanged(); };
            UpdateScaleEnabled();
            Control dpiField = MakeField("pdf.dpi", _cmbDpi);
            if (_tip != null) { _tip.SetToolTip(_cmbDpi, Localization.T("pdf.dpi.tooltip")); }
            leftGrid.Controls.Add(MakeRow(
                MakeField("pdf.range", _cmbRange), MakeField("pdf.range.from", _numRangeFrom), MakeField("pdf.range.to", _numRangeTo)), 0, 3);
            leftGrid.Controls.Add(MakeRow(
                MakeField("pdf.start_page", _numStartPage), MakeField("pdf.skip_slots", _numSkipSlots),
                MakeField("pdf.scale_mode", _cmbScaleMode), MakeField("pdf.scale", _numScale)), 0, 4);
            leftGrid.Controls.Add(MakeRow(
                MakeField("pdf.rotation", _cmbRotation), dpiField, MakeField("pdf.copies", _numCopies)), 0, 5);

            _chkAlternate = new CheckBox();
            _chkAlternate.Text = Localization.T("pdf.alternate");
            _chkAlternate.AutoSize = true;
            _chkAlternate.Checked = _layout.Alternate;
            _chkAlternate.Margin = new Padding(0, 7, 14, 2);
            _chkAlternate.CheckedChanged += delegate { OnLayoutChanged(); };
            Label designHint = ManagerTheme.MakeLabel(Localization.T("pdf.design_hint"), ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            designHint.AutoSize = false;
            designHint.Height = 24;
            designHint.Width = 320;
            designHint.TextAlign = ContentAlignment.MiddleLeft;
            designHint.Margin = new Padding(6, 2, 0, 0);
            rightGrid.Controls.Add(MakeRow(_chkAlternate, _btnEqualize, designHint), 0, 4);

            Label grpTitle = ManagerTheme.MakeLabel(Localization.T("pdf.groups.title"), ManagerTheme.FontSection, ManagerTheme.TextPrimary);
            grpTitle.Dock = DockStyle.Fill;
            grpTitle.TextAlign = ContentAlignment.MiddleLeft;
            rightGrid.Controls.Add(grpTitle, 0, 5);

            _btnAddGroup = ManagerTheme.MakeButton(Localization.T("pdf.groups.add"), false);
            _btnAddGroup.Size = new Size(110, 26);
            _btnAddGroup.Click += delegate { AddGroupClick(); };
            _btnClearGroups = ManagerTheme.MakeButton(Localization.T("pdf.groups.clear"), false);
            _btnClearGroups.Size = new Size(100, 26);
            _btnClearGroups.Click += delegate { ClearGroups(); };
            _lblGroupStatus = ManagerTheme.MakeLabel(Localization.T("pdf.groups.empty"), ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblGroupStatus.AutoSize = false;
            _lblGroupStatus.Height = 22;
            _lblGroupStatus.TextAlign = ContentAlignment.MiddleLeft;
            rightGrid.Controls.Add(BuildGroupEditor(), 0, 6);

            RoundedPanel preview = new RoundedPanel();
            preview.Dock = DockStyle.Fill;
            preview.FillColor = Color.White;
            preview.BorderColor = ManagerTheme.Border;
            root.Controls.Add(preview, 0, 2);
            TableLayoutPanel pv = new TableLayoutPanel();
            pv.Dock = DockStyle.Fill;
            pv.ColumnCount = 1;
            pv.RowCount = 3;
            pv.Padding = new Padding(10, 6, 10, 10);
            pv.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            pv.RowStyles.Add(new RowStyle(SizeType.Absolute, 36F));
            pv.RowStyles.Add(new RowStyle(SizeType.Absolute, 24F));
            pv.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            preview.Controls.Add(pv);

            Panel pvHeader = new Panel();
            pvHeader.Dock = DockStyle.Fill;
            Label pvTitle = ManagerTheme.MakeLabel(Localization.T("pdf.preview"), ManagerTheme.FontSection, ManagerTheme.TextPrimary);
            pvTitle.Location = new Point(0, 7);
            pvHeader.Controls.Add(pvTitle);
            _lblPageInfo.Anchor = AnchorStyles.Top | AnchorStyles.Left;
            pvHeader.Controls.Add(_lblPageInfo);
            Label pvBefore = ManagerTheme.MakeLabel(Localization.T("pdf.preview_sheet"), ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            pvBefore.AutoSize = true;
            pvBefore.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            pvHeader.Controls.Add(pvBefore);
            _numPreviewSheet = new NumericUpDown();
            _numPreviewSheet.Minimum = 1;
            _numPreviewSheet.Maximum = 1;
            _numPreviewSheet.Value = 1;
            _numPreviewSheet.Width = 62;
            _numPreviewSheet.TextAlign = HorizontalAlignment.Right;
            _numPreviewSheet.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _numPreviewSheet.ValueChanged += delegate { if (!_loading) RefreshPreview(false); };
            pvHeader.Controls.Add(_numPreviewSheet);
            _lblPreviewInfo = ManagerTheme.MakeLabel("", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblPreviewInfo.AutoSize = true;
            _lblPreviewInfo.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            pvHeader.Controls.Add(_lblPreviewInfo);
            _btnZoomOut = ManagerTheme.MakeButton("−", false);
            _btnZoomOut.Size = new Size(28, 22);
            _btnZoomOut.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _btnZoomOut.Click += delegate
            {
                _previewZoom = Math.Max(0.25, _previewZoom / 1.25);
                RefreshPreview(false);
            };
            pvHeader.Controls.Add(_btnZoomOut);
            _lblZoom = ManagerTheme.MakeLabel("100%", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblZoom.AutoSize = false;
            _lblZoom.Size = new Size(44, 22);
            _lblZoom.TextAlign = ContentAlignment.MiddleCenter;
            _lblZoom.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            pvHeader.Controls.Add(_lblZoom);
            _btnZoomIn = ManagerTheme.MakeButton("+", false);
            _btnZoomIn.Size = new Size(28, 22);
            _btnZoomIn.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _btnZoomIn.Click += delegate
            {
                _previewZoom = Math.Min(4.0, _previewZoom * 1.25);
                RefreshPreview(false);
            };
            pvHeader.Controls.Add(_btnZoomIn);
            _btnZoomFit = ManagerTheme.MakeButton(Localization.T("pdf.zoom_fit"), false);
            _btnZoomFit.Size = new Size(52, 22);
            _btnZoomFit.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _btnZoomFit.Click += delegate
            {
                _previewZoom = 1.0;
                RefreshPreview(false);
            };
            pvHeader.Controls.Add(_btnZoomFit);
            pvHeader.Resize += delegate
            {
                // Zoom buttons sit right after the title so they can never be
                // pushed outside the header when the window is narrow.
                int left = pvTitle.PreferredWidth + 12;
                _btnZoomOut.Location = new Point(left, 6);
                left += _btnZoomOut.Width + 2;
                _lblZoom.Location = new Point(left, 6);
                left += _lblZoom.Width + 2;
                _btnZoomIn.Location = new Point(left, 6);
                left += _btnZoomIn.Width + 3;
                _btnZoomFit.Location = new Point(left, 6);
                left += _btnZoomFit.Width + 14;
                _lblPageInfo.Location = new Point(left, 9);
                _lblPageInfo.Width = Math.Max(120, pvHeader.ClientSize.Width - left
                    - _lblPreviewInfo.PreferredWidth - _numPreviewSheet.Width - pvBefore.PreferredWidth - 30);

                int x = pvHeader.ClientSize.Width;
                _lblPreviewInfo.Location = new Point(x - _lblPreviewInfo.PreferredWidth, 9);
                x -= _lblPreviewInfo.PreferredWidth + 6;
                _numPreviewSheet.Location = new Point(x - _numPreviewSheet.Width, 6);
                x -= _numPreviewSheet.Width + 4;
                pvBefore.Location = new Point(x - pvBefore.PreferredWidth, 9);
            };
            pv.Controls.Add(pvHeader, 0, 0);

            _lblSummary = ManagerTheme.MakeLabel("", ManagerTheme.FontSmall, ManagerTheme.TextPrimary);
            _lblSummary.AutoSize = false;
            _lblSummary.Dock = DockStyle.Fill;
            _lblSummary.TextAlign = ContentAlignment.MiddleLeft;
            pv.Controls.Add(_lblSummary, 0, 1);

            _previewScroll = new Panel();
            _previewScroll.Dock = DockStyle.Fill;
            _previewScroll.AutoScroll = true;
            _previewScroll.BackColor = Color.White;
            _previewScroll.BorderStyle = BorderStyle.FixedSingle;
            _previewScroll.Margin = new Padding(0);
            _previewScroll.Resize += delegate
            {
                if (!_loading && !_previewRendering && _pdf != null) RefreshPreview(false);
            };
            _picPreview = new PictureBox();
            _picPreview.Location = new Point(0, 0);
            _picPreview.BackColor = Color.White;
            _picPreview.SizeMode = PictureBoxSizeMode.Normal;
            _picPreview.BorderStyle = BorderStyle.None;
            _picPreview.Margin = new Padding(0);
            _previewScroll.Controls.Add(_picPreview);
            pv.Controls.Add(_previewScroll, 0, 2);

            _loading = false;
        }

        private void PopulatePrinters()
        {
            _cmbPrinter.Items.Clear();
            try
            {
                foreach (string p in PrinterSettings.InstalledPrinters) _cmbPrinter.Items.Add(p);
            }
            catch { }
            if (_cmbPrinter.Items.Count == 0) { _cmbPrinter.Visible = false; return; }
            string wanted = _layout.Printer ?? "";
            int idx = -1;
            if (wanted.Length > 0) idx = _cmbPrinter.Items.IndexOf(wanted);
            if (idx < 0)
            {
                try { idx = _cmbPrinter.Items.IndexOf(new PrinterSettings().PrinterName); } catch { }
            }
            if (idx < 0) idx = 0;
            _cmbPrinter.SelectedIndex = idx;
        }

        private void LoadControlsFromLayout(PdfLayout l)
        {
            _loading = true;
            try
            {
                _numPaperW.Value = ClampNum(_numPaperW, l.PaperW);
                _numPaperH.Value = ClampNum(_numPaperH, l.PaperH);
                _numLabelW.Value = ClampNum(_numLabelW, l.LabelW);
                _numLabelH.Value = ClampNum(_numLabelH, l.LabelH);
                _numGapX.Value = ClampNum(_numGapX, l.GapX);
                _numGapY.Value = ClampNum(_numGapY, l.GapY);
                _numMarginLeft.Value = ClampNum(_numMarginLeft, l.MarginLeft);
                _numMarginTop.Value = ClampNum(_numMarginTop, l.MarginTop);
                _numOffsetX.Value = ClampNum(_numOffsetX, l.OffsetX);
                _numOffsetY.Value = ClampNum(_numOffsetY, l.OffsetY);
                _numCols.Value = Math.Max(1, Math.Min(100, l.Cols));
                _numRows.Value = Math.Max(1, Math.Min(100, l.Rows));
                _numScale.Value = ClampNum(_numScale, l.Scale <= 0 ? 100 : l.Scale);
                _numStartPage.Value = Math.Max(1, Math.Min(_numStartPage.Maximum, l.StartPage <= 0 ? 1 : l.StartPage));
                _numSkipSlots.Value = Math.Max(0, Math.Min(1000, l.SkipSlots));
                _numCopies.Value = Math.Max(1, Math.Min(99, l.Copies <= 0 ? 1 : l.Copies));
                _numRangeFrom.Value = Math.Max(1, Math.Min(_numRangeFrom.Maximum, l.RangeFrom <= 0 ? 1 : l.RangeFrom));
                _numRangeTo.Value = Math.Max(1, Math.Min(_numRangeTo.Maximum, l.RangeTo <= 0 ? 1 : l.RangeTo));
                _cmbRotation.SelectedIndex = Math.Max(0, Math.Min(3, NormalizeRotation(l.Rotation) / 90));
                _cmbDpi.SelectedIndex = DpiIndex(l.Dpi);
                _cmbScaleMode.SelectedIndex = l.ScaleMode == 1 ? 1 : 0;
                UpdateScaleEnabled();
                _cmbRange.SelectedIndex = Math.Max(0, Math.Min(2, l.RangeMode));
            _chkAlternate.Checked = l.Alternate;
            LoadGroupsFromText(l.Groups ?? "");
                _txtFile.Text = l.PdfPath ?? "";
            }
            finally { _loading = false; }
        }

        private float CtrlFloat(NumericUpDown n) { return n == null ? 0f : Convert.ToSingle(n.Value, CultureInfo.InvariantCulture); }
        private int CtrlInt(NumericUpDown n) { return n == null ? 1 : Convert.ToInt32(n.Value, CultureInfo.InvariantCulture); }

        private PdfLayout ReadLayout()
        {
            PdfLayout l = new PdfLayout();
            l.PaperW = CtrlFloat(_numPaperW);
            l.PaperH = CtrlFloat(_numPaperH);
            l.LabelW = CtrlFloat(_numLabelW);
            l.LabelH = CtrlFloat(_numLabelH);
            l.GapX = CtrlFloat(_numGapX);
            l.GapY = CtrlFloat(_numGapY);
            l.MarginLeft = CtrlFloat(_numMarginLeft);
            l.MarginTop = CtrlFloat(_numMarginTop);
            l.OffsetX = CtrlFloat(_numOffsetX);
            l.OffsetY = CtrlFloat(_numOffsetY);
            l.Scale = CtrlFloat(_numScale);
            l.ScaleMode = _cmbScaleMode != null && _cmbScaleMode.SelectedIndex == 1 ? 1 : 0;
            l.Cols = Math.Max(1, CtrlInt(_numCols));
            l.Rows = Math.Max(1, CtrlInt(_numRows));
            l.Rotation = NormalizeRotation(_cmbRotation.SelectedIndex * 90);
            l.Dpi = _cmbDpi.SelectedIndex == 0 ? 96 : (_cmbDpi.SelectedIndex == 2 ? 300 : 150);
            l.RangeMode = Math.Max(0, Math.Min(2, _cmbRange.SelectedIndex));
            l.RangeFrom = Math.Max(1, CtrlInt(_numRangeFrom));
            l.RangeTo = Math.Max(1, CtrlInt(_numRangeTo));
            l.StartPage = Math.Max(1, CtrlInt(_numStartPage));
            l.SkipSlots = Math.Max(0, CtrlInt(_numSkipSlots));
            l.Copies = Math.Max(1, Math.Min(99, CtrlInt(_numCopies)));
            l.Alternate = _chkAlternate.Checked;
            l.Groups = BuildGroupsText();
            l.Printer = _cmbPrinter.SelectedItem as string ?? "";
            l.PdfPath = _txtFile.Text ?? "";
            return l;
        }

        // ------------------------------------------------------------
        // PDF loading and plan / preview
        // ------------------------------------------------------------
        private void TryLoadLastPdf()
        {
            string path = _layout.PdfPath ?? "";
            if (path.Length > 0 && File.Exists(path)) LoadPdf(path, false);
            else UpdateEmptyState();
        }

        private void ChoosePdf()
        {
            using (OpenFileDialog f = new OpenFileDialog())
            {
                f.Title = Localization.T("pdf.choose_title");
                f.Filter = Localization.T("pdf.file_filter");
                f.CheckFileExists = true;
                if (_txtFile.Text.Length > 0 && File.Exists(_txtFile.Text))
                {
                    try { f.InitialDirectory = Path.GetDirectoryName(_txtFile.Text); } catch { }
                }
                if (f.ShowDialog(this) == DialogResult.OK) LoadPdf(f.FileName, true);
            }
        }

        private void LoadPdf(string path, bool autoLabelSize)
        {
            try
            {
                if (_pdf != null) { try { _pdf.Dispose(); } catch { } _pdf = null; }
                _pdf = PdfDocument.Load(path);
                _pdfPath = path;
                _txtFile.Text = path;
                if (_pdf.PageCount <= 0) throw new Exception(Localization.T("pdf.empty_pdf"));
                SizeF first = _pdf.PageSizes[0];
                _numStartPage.Maximum = Math.Max(1, _pdf.PageCount);
                UpdateGroupLimits();
                _loading = true;
                try
                {
                    if (autoLabelSize) _numStartPage.Value = 1;
                    else if (_numStartPage.Value > _pdf.PageCount) _numStartPage.Value = _pdf.PageCount;
                }
                finally { _loading = false; }
                _lblPageInfo.Text = Localization.Format("pdf.page_info", _pdf.PageCount,
                    (first.Width * 25.4f / 72f).ToString("0.#", CultureInfo.InvariantCulture),
                    (first.Height * 25.4f / 72f).ToString("0.#", CultureInfo.InvariantCulture));
                _lblStatus.Text = "";
                UpdateLayoutSummary();
                RefreshPreview(true);
                SaveSettings();
            }
            catch (Exception ex)
            {
                if (_pdf != null) { try { _pdf.Dispose(); } catch { } _pdf = null; }
                _pdfPath = "";
                _lblPageInfo.Text = Localization.T("pdf.no_file");
                UpdateEmptyState();
                Localization.ShowMessageBox(this, Localization.Format("pdf.load_failed", ex.Message), Localization.T("pdf.title"),
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void UpdateEmptyState()
        {
            _plan = null;
            if (_picPreview != null)
            {
                if (_picPreview.Image != null) { try { _picPreview.Image.Dispose(); } catch { } _picPreview.Image = null; }
                _picPreview.Size = new Size(0, 0);
            }
            _previewZoom = 1.0;
            if (_lblZoom != null) _lblZoom.Text = "100%";
            if (_lblSummary != null) _lblSummary.Text = "";
            if (_lblPreviewInfo != null) _lblPreviewInfo.Text = "";
            if (_numPreviewSheet != null)
            {
                _loading = true; try { _numPreviewSheet.Maximum = 1; _numPreviewSheet.Value = 1; } finally { _loading = false; }
            }
            if (_btnPrint != null) _btnPrint.Enabled = false;
            if (_btnExport != null) _btnExport.Enabled = false;
            UpdateRangeControls();
        }

        private bool ValidateLayout(PdfLayout l, bool showStatus)
        {
            if (l.PaperW <= 0 || l.PaperH <= 0 || l.LabelW <= 0 || l.LabelH <= 0 || l.Cols < 1 || l.Rows < 1) return false;
            float needW = l.MarginLeft + l.Cols * l.LabelW + Math.Max(0, l.Cols - 1) * l.GapX;
            float needH = l.MarginTop + l.Rows * l.LabelH + Math.Max(0, l.Rows - 1) * l.GapY;
            if (needW > l.PaperW + 0.05f || needH > l.PaperH + 0.05f)
            {
                if (showStatus)
                {
                    SetStatus(Localization.Format("pdf.layout_overflow",
                        needW.ToString("0.#", CultureInfo.InvariantCulture), needH.ToString("0.#", CultureInfo.InvariantCulture),
                        l.PaperW.ToString("0.#", CultureInfo.InvariantCulture), l.PaperH.ToString("0.#", CultureInfo.InvariantCulture)), true);
                }
                return false;
            }
            if (l.StartPage < 1 || l.StartPage > Math.Max(1, _pdf == null ? 1 : _pdf.PageCount))
            {
                if (showStatus) SetStatus(Localization.T("pdf.start_page_invalid"), true);
                return false;
            }
            return true;
        }

        private PdfPlan BuildPlan(PdfLayout l)
        {
            if (_pdf == null) return null;
            return PdfPlanBuilder.Build(_pdf.PageCount, l, l.Groups);
        }

        private void UpdateLayoutSummary()
        {
            PdfLayout l = ReadLayout();
            bool valid = ValidateLayout(l, false);
            if (_pdf == null)
            {
                _plan = null;
                if (_lblSummary != null) _lblSummary.Text = "";
                if (_btnPrint != null) _btnPrint.Enabled = false;
                if (_btnExport != null) _btnExport.Enabled = false;
                UpdateRangeControls();
                return;
            }
            _plan = valid ? BuildPlan(l) : null;
            int per = Math.Max(1, l.Cols * l.Rows);
            if (valid && _plan != null)
            {
                int sheets = _plan.Sheets.Count;
                int labels = _plan.SourcePages;
                int empty = Math.Max(0, sheets * per - labels);
                if (_lblSummary != null)
                {
                    _lblSummary.Text = Localization.Format("pdf.summary", labels, per, sheets, empty, _plan.GroupCount);
                    _lblSummary.ForeColor = ManagerTheme.TextPrimary;
                }
                if (_btnPrint != null) _btnPrint.Enabled = sheets > 0 && !_busy;
                if (_btnExport != null) _btnExport.Enabled = sheets > 0 && !_busy;
            }
            else
            {
                if (_lblSummary != null)
                {
                    _lblSummary.Text = _lblStatus.Text;
                    _lblSummary.ForeColor = ManagerTheme.Warning;
                }
                if (_btnPrint != null) _btnPrint.Enabled = false;
                if (_btnExport != null) _btnExport.Enabled = false;
            }
            UpdateRangeControls();
        }

        private void UpdateRangeControls()
        {
            if (_cmbRange == null || _numRangeFrom == null || _numRangeTo == null) return;
            int total = _plan == null ? 0 : _plan.Sheets.Count;
            int max = Math.Max(1, total);
            bool old = _loading;
            _loading = true;
            try
            {
                _numRangeFrom.Maximum = max;
                _numRangeTo.Maximum = max;
                if (_numRangeFrom.Value > max) _numRangeFrom.Value = max;
                if (_numRangeTo.Value > max) _numRangeTo.Value = max;
                if (_numRangeTo.Value < _numRangeFrom.Value) _numRangeTo.Value = _numRangeFrom.Value;
                _numPreviewSheet.Maximum = max;
                if (_numPreviewSheet.Value > max) _numPreviewSheet.Value = max;
                _cmbRange.Enabled = total > 0;
                bool fromto = _cmbRange.SelectedIndex == 2 && total > 0;
                _numRangeFrom.Enabled = fromto;
                _numRangeTo.Enabled = fromto;
            }
            finally { _loading = old; }
        }

        private void SetStatus(string text, bool warning = false)
        {
            if (_lblStatus == null) return;
            _lblStatus.Text = text ?? "";
            _lblStatus.ForeColor = warning ? ManagerTheme.Warning : ManagerTheme.TextMuted;
        }

        private void OnLayoutChanged()
        {
            if (_loading) return;
            SaveSettings();
            UpdateLayoutSummary();
            RefreshPreview(false);
        }

        private void RefreshPreview(bool resetSheet)
        {
            if (_loading || _pdf == null || _picPreview == null) return;
            PdfLayout l = ReadLayout();
            bool valid = ValidateLayout(l, true);
            if (!valid || _plan == null)
            {
                if (_picPreview.Image != null) { try { _picPreview.Image.Dispose(); } catch { } _picPreview.Image = null; }
                UpdateLayoutSummary();
                return;
            }
            int total = _plan.Sheets.Count;
            if (total == 0)
            {
                _picPreview.Image = null;
                _lblPreviewInfo.Text = "";
                return;
            }
            int sheetIndex = resetSheet ? 0 : Math.Max(0, Math.Min(total - 1, CtrlInt(_numPreviewSheet) - 1));
            if (resetSheet)
            {
                _loading = true;
                try { _numPreviewSheet.Maximum = total; _numPreviewSheet.Value = 1; } finally { _loading = false; }
                sheetIndex = 0;
            }
            try
            {
                _previewRendering = true;
                int availW = Math.Max(120, _previewScroll.ClientSize.Width - PreviewPadding * 2 - 4);
                int availH = Math.Max(120, _previewScroll.ClientSize.Height - PreviewPadding * 2 - 4);
                if (l.PaperW <= 0 || l.PaperH <= 0) return;
                float fitDpi = Math.Min(availW / (l.PaperW / 25.4f), availH / (l.PaperH / 25.4f));
                float renderDpi = fitDpi * (float)_previewZoom;
                if (renderDpi < 48f) renderDpi = 48f;
                if (renderDpi > 1200f) renderDpi = 1200f;
                using (Bitmap bmp = PdfImposeRenderer.RenderSheet(_pdf, l, _plan, sheetIndex, renderDpi))
                {
                    Image old = _picPreview.Image;
                    _picPreview.Image = new Bitmap(bmp);
                    _picPreview.Size = _picPreview.Image.Size;
                    _picPreview.Location = new Point(PreviewPadding, PreviewPadding);
                    _previewScroll.AutoScrollMinSize = new Size(
                        _picPreview.Image.Width + PreviewPadding * 2,
                        _picPreview.Image.Height + PreviewPadding * 2);
                    _previewScroll.AutoScrollPosition = new Point(0, 0);
                    if (old != null) { try { old.Dispose(); } catch { } }
                }
                _lblZoom.Text = ((int)Math.Round(_previewZoom * 100)).ToString(CultureInfo.InvariantCulture) + "%";
                _lblPreviewInfo.Text = Localization.Format("pdf.preview_of", sheetIndex + 1, total);
                _lblStatus.Text = "";
                _lblStatus.ForeColor = ManagerTheme.TextMuted;
                _lblSummary.Text = Localization.Format("pdf.summary", _plan.SourcePages, Math.Max(1, l.Cols * l.Rows), total,
                    Math.Max(0, total * l.Cols * l.Rows - _plan.SourcePages), _plan.GroupCount);
                _lblSummary.ForeColor = ManagerTheme.TextPrimary;
                _btnPrint.Enabled = !_busy;
                _btnExport.Enabled = !_busy;
            }
            catch (Exception ex)
            {
                _lblPreviewInfo.Text = Localization.T("pdf.preview_failed");
                _lblSummary.Text = Localization.Format("pdf.render_failed", ex.Message);
                _lblSummary.ForeColor = ManagerTheme.Warning;
                _btnPrint.Enabled = false;
                _btnExport.Enabled = false;
            }
            finally { _previewRendering = false; }
        }

        // ------------------------------------------------------------
        // Export and print
        // ------------------------------------------------------------
        private int[] GetSelectedSheetIndices(PdfLayout l)
        {
            if (_plan == null) return new int[0];
            return PdfPlanBuilder.SelectSheets(_plan, l.RangeMode, CtrlInt(_numPreviewSheet), l.RangeFrom, l.RangeTo);
        }

        private string DefaultExportName()
        {
            string baseName = "imposed";
            try { baseName = Path.GetFileNameWithoutExtension(_pdfPath); } catch { }
            if (string.IsNullOrEmpty(baseName)) baseName = "imposed";
            return baseName + "_imposed.pdf";
        }

        private void OnExportClick()
        {
            if (_pdf == null) { ShowNoPdf(); return; }
            PdfLayout l = ReadLayout();
            if (!ValidateLayout(l, true)) { ShowWarning(_lblStatus.Text); return; }
            if (_plan == null) _plan = BuildPlan(l);
            int[] sheets = GetSelectedSheetIndices(l);
            if (sheets.Length == 0) { ShowWarning(Localization.T("pdf.export_no_pages")); return; }
            using (SaveFileDialog f = new SaveFileDialog())
            {
                f.Title = Localization.T("pdf.export_title");
                f.Filter = Localization.T("pdf.export_filter");
                f.FileName = DefaultExportName();
                f.OverwritePrompt = true;
                if (f.ShowDialog(this) != DialogResult.OK) return;
                _busy = true;
                _btnPrint.Enabled = false;
                _btnExport.Enabled = false;
                this.UseWaitCursor = true;
                try
                {
                    PdfImposeExporter.Export(_pdfPath, l, _plan, sheets, f.FileName);
                    Host.SetOperation(Localization.Format("pdf.export_done_short", sheets.Length));
                    Localization.ShowMessageBox(this, Localization.Format("pdf.export_done", sheets.Length, f.FileName),
                        Localization.T("pdf.title"), MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    Localization.ShowMessageBox(this, Localization.Format("pdf.export_failed", ex.Message),
                        Localization.T("pdf.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                finally
                {
                    _busy = false;
                    this.UseWaitCursor = false;
                    _btnPrint.Enabled = true;
                    _btnExport.Enabled = true;
                }
            }
        }

        private void ShowNoPdf()
        {
            Localization.ShowMessageBox(this, Localization.T("pdf.no_pdf"), Localization.T("pdf.title"),
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void ShowWarning(string text)
        {
            Localization.ShowMessageBox(this, text, Localization.T("pdf.title"),
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        private void OnPrintClick()
        {
            if (_pdf == null) { ShowNoPdf(); return; }
            if (_busy) return;
            PdfLayout l = ReadLayout();
            if (!ValidateLayout(l, true)) { ShowWarning(_lblStatus.Text); return; }
            if (_plan == null) _plan = BuildPlan(l);
            int[] sheets = GetSelectedSheetIndices(l);
            if (sheets.Length == 0) { ShowWarning(Localization.T("pdf.export_no_pages")); return; }
            int copies = Math.Max(1, Math.Min(99, l.Copies));
            int[] printSheets = new int[sheets.Length * copies];
            for (int c = 0; c < copies; c++)
            {
                for (int i = 0; i < sheets.Length; i++) printSheets[c * sheets.Length + i] = sheets[i];
            }
            if (_cmbPrinter.Items.Count == 0 || _cmbPrinter.SelectedItem == null)
            {
                ShowWarning(Localization.T("pdf.no_printer"));
                return;
            }
            string printer = _cmbPrinter.SelectedItem.ToString();
            if (printer.IndexOf("Microsoft Print to PDF", StringComparison.OrdinalIgnoreCase) >= 0 ||
                printer.IndexOf("Adobe PDF", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                ShowWarning(Localization.T("pdf.virtual_printer"));
                return;
            }
            string viewerKind;
            string viewer = PdfPrintLauncher.FindViewer(out viewerKind);
            if (viewer.Length == 0)
            {
                ShowWarning(Localization.T("pdf.no_pdf_viewer"));
                return;
            }
            string temp = Path.Combine(Path.GetTempPath(), "LabelTool_PDF_" + Guid.NewGuid().ToString("N") + ".pdf");
            _busy = true;
            _btnPrint.Enabled = false;
            _btnExport.Enabled = false;
            this.UseWaitCursor = true;
            try
            {
                SetStatus(Localization.Format("pdf.printing_prepare", printSheets.Length), false);
                Application.DoEvents();
                PdfImposeExporter.Export(_pdfPath, l, _plan, printSheets, temp);
                SetStatus(Localization.T("pdf.printing_pdf"), false);
                Application.DoEvents();
                string err;
                bool ok = PdfPrintLauncher.Print(temp, printer, out err);
                if (ok)
                {
                    SetStatus(Localization.Format("pdf.print_done", printSheets.Length, printer), false);
                    Host.SetOperation(Localization.Format("pdf.print_done_short", printSheets.Length));
                    SaveSettings();
                }
                else
                {
                    SetStatus(Localization.Format("pdf.print_failed", err), true);
                    ShowWarning(Localization.Format("pdf.print_failed", err));
                }
            }
            catch (Exception ex)
            {
                SetStatus(Localization.Format("pdf.print_failed", ex.Message), true);
                ShowWarning(Localization.Format("pdf.print_failed", ex.Message));
            }
            finally
            {
                _busy = false;
                this.UseWaitCursor = false;
                _btnPrint.Enabled = true;
                _btnExport.Enabled = true;
                try { if (File.Exists(temp)) File.Delete(temp); } catch { }
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_groupTimer != null) { try { _groupTimer.Stop(); _groupTimer.Dispose(); } catch { } _groupTimer = null; }
                if (_tip != null) { try { _tip.Dispose(); } catch { } _tip = null; }
                if (_pdf != null) { try { _pdf.Dispose(); } catch { } _pdf = null; }
                if (_picPreview != null && _picPreview.Image != null) { try { _picPreview.Image.Dispose(); } catch { } }
            }
            base.Dispose(disposing);
        }
    }
}
