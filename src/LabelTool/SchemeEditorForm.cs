using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Printing;
using System.IO;
using System.Windows.Forms;

namespace LabelTool
{
    public class SchemeEditorForm : Form
    {
        private readonly SchemeRecord _scheme;
        private readonly CustomerRecord _customer;
        private readonly AppSettings _settings;
        private readonly bool _isNew;
        private TextBox _txtName;
        private TextBox _txtNotes;
        private ComboBox _cmbGroup;
        private ComboBox _cmbCommonGroup;
        private CheckBox _chkEnabled;
        private CheckBox _chkDefault;
        private CheckBox _chkFavorite;
        private TextBox _txtExcel;
        private ComboBox _cmbSheet;
        private TextBox _txtTemplate;
        private ComboBox _cmbPrinter;
        private TextBox _txtSpeed;
        private TextBox _txtDensity;
        private CheckBox _chkDefaultCopies;
        private ComboBox _cmbSelection;
        private ComboBox _cmbPopup;
        private Label _lblMapping;
        private Label _lblDataInfo;
        private Label _lblFooterStatus;
        private SheetData _data;
        private List<TemplateField> _fields;
        private string _fieldsTemplate = "";

        public string SavedStatus { get; private set; }
        public string SavedStatusReason { get; private set; }

        public SchemeEditorForm(CustomerRecord customer, SchemeRecord scheme, bool isNew)
        {
            _customer = customer;
            _scheme = scheme;
            _isNew = isNew;
            _settings = ManagerStore.LoadSchemeSettings(scheme);
            this.Text = isNew ? "新增标签方案" : "编辑标签方案";
            this.Font = ManagerTheme.FontNormal;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.StartPosition = FormStartPosition.CenterParent;
            this.MinimizeBox = false;
            this.MaximizeBox = false;
            this.ShowInTaskbar = false;
            this.ClientSize = new Size(880, 760);
            this.BackColor = ManagerTheme.PageBackground;
            try { this.Icon = AppIcon.Get(); } catch { }
            BuildUi();
            LoadValues();
            this.Shown += delegate { _txtName.Focus(); _txtName.SelectAll(); };
        }

        private void BuildUi()
        {
            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 3;
            root.BackColor = ManagerTheme.PageBackground;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 62F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 58F));
            this.Controls.Add(root);

            Panel header = new Panel();
            header.Dock = DockStyle.Fill;
            header.BackColor = ManagerTheme.PageBackground;
            Label title = ManagerTheme.MakeLabel(_isNew ? "新增标签方案" : "编辑标签方案", ManagerTheme.FontTitle, ManagerTheme.TextPrimary);
            title.Location = new Point(18, 8);
            header.Controls.Add(title);
            Label sub = ManagerTheme.MakeLabel("客户：" + (_customer == null ? "" : _customer.Name) + "    ·    保存后自动校验绑定并更新状态", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            sub.Location = new Point(20, 38);
            header.Controls.Add(sub);
            root.Controls.Add(header, 0, 0);

            Panel scroll = new Panel();
            scroll.Dock = DockStyle.Fill;
            scroll.AutoScroll = true;
            scroll.BackColor = ManagerTheme.PageBackground;
            scroll.Padding = new Padding(16, 4, 16, 12);
            root.Controls.Add(scroll, 0, 1);

            Panel basic = Section(scroll, 0, 146);
            AddSectionTitle(basic, "基本信息", 0);
            Label ln = FieldLabel(basic, "方案名称", 12, 38);
            _txtName = FieldBox(basic, 88, 34, 330);
            _chkEnabled = new CheckBox(); _chkEnabled.Text = "启用"; _chkEnabled.AutoSize = true; _chkEnabled.Location = new Point(442, 38); basic.Controls.Add(_chkEnabled);
            _chkDefault = new CheckBox(); _chkDefault.Text = "默认方案"; _chkDefault.AutoSize = true; _chkDefault.Location = new Point(524, 38); basic.Controls.Add(_chkDefault);
            _chkFavorite = new CheckBox(); _chkFavorite.Text = "设为常用"; _chkFavorite.AutoSize = true; _chkFavorite.Location = new Point(630, 38); basic.Controls.Add(_chkFavorite);
            FieldLabel(basic, "备注", 12, 76);
            _txtNotes = FieldBox(basic, 88, 72, 720);
            _txtNotes.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            FieldLabel(basic, "客户分组", 12, 108);
            _cmbGroup = new ComboBox();
            _cmbGroup.DropDownStyle = ComboBoxStyle.DropDown;
            _cmbGroup.Location = new Point(88, 104);
            _cmbGroup.Size = new Size(200, 25);
            basic.Controls.Add(_cmbGroup);
            FieldLabel(basic, "常用分组", 304, 108);
            _cmbCommonGroup = new ComboBox();
            _cmbCommonGroup.DropDownStyle = ComboBoxStyle.DropDown;
            _cmbCommonGroup.Location = new Point(380, 104);
            _cmbCommonGroup.Size = new Size(200, 25);
            basic.Controls.Add(_cmbCommonGroup);
            Label groupHint = ManagerTheme.MakeLabel("可自定义，例如：成品、配件；留空为未分组。", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            groupHint.Location = new Point(590, 108);
            groupHint.AutoSize = true;
            basic.Controls.Add(groupHint);

            Panel paths = Section(scroll, 154, 196);
            AddSectionTitle(paths, "数据源、模板与打印参数", 0);
            FieldLabel(paths, "Excel 路径", 12, 38);
            _txtExcel = FieldBox(paths, 96, 34, 638);
            _txtExcel.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            Button be = SmallButton(paths, "选择…", 742, 35, 76);
            be.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            be.Click += delegate { BrowseExcel(); };
            FieldLabel(paths, "工作表", 12, 76);
            _cmbSheet = new ComboBox();
            _cmbSheet.DropDownStyle = ComboBoxStyle.DropDown;
            _cmbSheet.Location = new Point(96, 72);
            _cmbSheet.Size = new Size(250, 25);
            paths.Controls.Add(_cmbSheet);
            Button refresh = SmallButton(paths, "读取工作表", 360, 71, 100);
            refresh.Click += delegate { LoadExcelData(true); };
            paths.Controls.Add(refresh);
            FieldLabel(paths, "模板路径", 12, 112);
            _txtTemplate = FieldBox(paths, 96, 108, 638);
            _txtTemplate.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            Button bt = SmallButton(paths, "选择…", 742, 109, 76);
            bt.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            bt.Click += delegate { BrowseTemplate(); };
            FieldLabel(paths, "默认打印机", 12, 150);
            _cmbPrinter = new ComboBox();
            _cmbPrinter.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbPrinter.Location = new Point(96, 146);
            _cmbPrinter.Size = new Size(340, 25);
            paths.Controls.Add(_cmbPrinter);
            FieldLabel(paths, "打印速度", 460, 150);
            _txtSpeed = FieldBox(paths, 532, 146, 76);
            FieldLabel(paths, "打印浓度", 624, 150);
            _txtDensity = FieldBox(paths, 696, 146, 76);
            _lblDataInfo = ManagerTheme.MakeLabel("", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblDataInfo.Location = new Point(96, 175);
            _lblDataInfo.Size = new Size(700, 18);
            _lblDataInfo.AutoSize = false;
            _lblDataInfo.AutoEllipsis = true;
            paths.Controls.Add(_lblDataInfo);

            Panel print = Section(scroll, 358, 82);
            AddSectionTitle(print, "打印行为", 0);
            _chkDefaultCopies = new CheckBox();
            _chkDefaultCopies.Text = "启用默认打印份数";
            _chkDefaultCopies.AutoSize = true;
            _chkDefaultCopies.Location = new Point(18, 38);
            print.Controls.Add(_chkDefaultCopies);
            FieldLabel(print, "勾选模式", 270, 38);
            _cmbSelection = new ComboBox();
            _cmbSelection.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbSelection.Items.Add(Localization.Translate("单选"));
            _cmbSelection.Items.Add(Localization.Translate("多选"));
            _cmbSelection.Location = new Point(340, 34);
            _cmbSelection.Size = new Size(110, 25);
            print.Controls.Add(_cmbSelection);
            FieldLabel(print, "弹窗设置", 490, 38);
            _cmbPopup = new ComboBox();
            _cmbPopup.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbPopup.Items.Add(Localization.Translate("无弹窗"));
            _cmbPopup.Items.Add(Localization.Translate("确认打印"));
            _cmbPopup.Items.Add(Localization.Translate("全部弹窗"));
            _cmbPopup.Location = new Point(562, 34);
            _cmbPopup.Size = new Size(150, 25);
            print.Controls.Add(_cmbPopup);
            Label hint = ManagerTheme.MakeLabel("默认份数默认 1 张；空/无效份数回退默认份数；停用默认份数时空/无效份数按 1 张打印。", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            hint.Location = new Point(270, 2);
            hint.AutoSize = false;
            hint.AutoEllipsis = true;
            hint.Size = new Size(690, 18);
            print.Controls.Add(hint);

            Panel mapping = Section(scroll, 448, 126);
            AddSectionTitle(mapping, "字段映射与列设置", 0);
            _lblMapping = ManagerTheme.MakeLabel("字段映射：保存时自动校验", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblMapping.Location = new Point(18, 38);
            _lblMapping.Size = new Size(650, 20);
            _lblMapping.AutoSize = false;
            _lblMapping.AutoEllipsis = true;
            mapping.Controls.Add(_lblMapping);
            Button auto = SmallButton(mapping, "测试加载 / 自动匹配", 18, 66, 156);
            auto.Click += delegate { TestAndAutoMap(); };
            mapping.Controls.Add(auto);
            Button map = SmallButton(mapping, "字段映射…", 184, 66, 100);
            map.Click += delegate { OpenMapping(); };
            mapping.Controls.Add(map);
            Button detail = SmallButton(mapping, "查看明细", 294, 66, 90);
            detail.Click += delegate { OpenMappingDetail(); };
            mapping.Controls.Add(detail);
            Button cols = SmallButton(mapping, "显示 / 隐藏列…", 394, 66, 130);
            cols.Click += delegate { OpenColumnSettings(); };
            mapping.Controls.Add(cols);

            Panel footer = new Panel();
            footer.Dock = DockStyle.Fill;
            footer.BackColor = ManagerTheme.Surface;
            footer.Paint += delegate(object s, PaintEventArgs e)
            {
                using (Pen p = new Pen(ManagerTheme.Border)) e.Graphics.DrawLine(p, 0, 0, footer.Width, 0);
            };
            _lblFooterStatus = ManagerTheme.MakeLabel("", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblFooterStatus.Location = new Point(18, 19);
            _lblFooterStatus.Size = new Size(520, 22);
            _lblFooterStatus.AutoSize = false;
            _lblFooterStatus.AutoEllipsis = true;
            footer.Controls.Add(_lblFooterStatus);
            Button ok = ManagerTheme.MakeButton("保存", true);
            ok.Size = new Size(94, 32);
            ok.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            ok.Location = new Point(footer.Width - 210, 12);
            ok.Click += delegate { SaveScheme(); };
            footer.Controls.Add(ok);
            Button cancel = ManagerTheme.MakeButton("取消", false);
            cancel.Size = new Size(94, 32);
            cancel.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            cancel.Location = new Point(footer.Width - 110, 12);
            cancel.DialogResult = DialogResult.Cancel;
            footer.Controls.Add(cancel);
            footer.Resize += delegate
            {
                ok.Location = new Point(footer.ClientSize.Width - 210, 12);
                cancel.Location = new Point(footer.ClientSize.Width - 110, 12);
                _lblFooterStatus.Width = Math.Max(120, footer.ClientSize.Width - 226 - 18);
            };
            root.Controls.Add(footer, 0, 2);
            this.AcceptButton = ok;
            this.CancelButton = cancel;
        }

        private Panel Section(Panel scroll, int y, int height)
        {
            RoundedPanel p = new RoundedPanel();
            p.FillColor = Color.White;
            p.BorderColor = ManagerTheme.Border;
            p.Radius = 8;
            p.Location = new Point(0, y);
            p.Size = new Size(832, height);
            p.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            scroll.Controls.Add(p);
            return p;
        }

        private static void AddSectionTitle(Panel p, string text, int y)
        {
            Label l = ManagerTheme.MakeLabel(text, ManagerTheme.FontBold, ManagerTheme.TextPrimary);
            l.Location = new Point(16, 9);
            p.Controls.Add(l);
        }

        private static Label FieldLabel(Panel p, string text, int x, int y)
        {
            Label l = ManagerTheme.MakeLabel(text, ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            l.Location = new Point(x, y);
            p.Controls.Add(l);
            return l;
        }

        private static TextBox FieldBox(Panel p, int x, int y, int width)
        {
            TextBox tb = new TextBox();
            tb.Location = new Point(x, y);
            tb.Width = width;
            tb.Font = ManagerTheme.FontNormal;
            p.Controls.Add(tb);
            return tb;
        }

        private static Button SmallButton(Panel p, string text, int x, int y, int width)
        {
            Button b = ManagerTheme.MakeButton(text, false);
            b.Size = new Size(width, 30);
            b.Location = new Point(x, y);
            b.Font = ManagerTheme.FontSmall;
            p.Controls.Add(b);
            return b;
        }

        private void LoadValues()
        {
            _txtName.Text = _scheme.Name ?? "";
            _txtNotes.Text = _scheme.Notes ?? "";
            _cmbGroup.Items.Clear();
            _cmbGroup.Items.Add("");
            foreach (string g in SchemeGrouping.GetGroups(_customer)) _cmbGroup.Items.Add(g);
            _cmbGroup.Text = _scheme.Group ?? "";
            _cmbCommonGroup.Items.Clear();
            _cmbCommonGroup.Items.Add("");
            foreach (string g in CommonTagGrouping.GetGroups()) _cmbCommonGroup.Items.Add(g);
            _cmbCommonGroup.Text = _scheme.CommonGroup ?? "";
            _chkEnabled.Checked = _scheme.Enabled;
            _chkDefault.Checked = _scheme.IsDefault;
            _chkFavorite.Checked = _scheme.Favorite;
            _txtExcel.Text = _settings.ExcelPath ?? "";
            _cmbSheet.Text = _settings.SheetName ?? "";
            _txtTemplate.Text = _settings.TemplatePath ?? "";
            _txtSpeed.Text = _settings.PrintSpeed ?? "";
            _txtDensity.Text = _settings.PrintDensity ?? "";
            _chkDefaultCopies.Checked = _settings.DefaultCopiesEnabled;
            _cmbSelection.SelectedIndex = string.Equals(_settings.SelectionMode, "Multi", StringComparison.OrdinalIgnoreCase) ? 1 : 0;
            _cmbPopup.SelectedIndex = string.Equals(_settings.PrintPopupMode, "None", StringComparison.OrdinalIgnoreCase) ? 0 :
                (string.Equals(_settings.PrintPopupMode, "All", StringComparison.OrdinalIgnoreCase) ? 2 : 1);
            _cmbPrinter.Items.Clear();
            string current = _settings.PrinterName ?? "";
            try
            {
                foreach (string pr in PrinterSettings.InstalledPrinters) _cmbPrinter.Items.Add(pr);
            }
            catch { }
            if (current.Length > 0 && !_cmbPrinter.Items.Contains(current)) _cmbPrinter.Items.Add(current);
            _cmbPrinter.SelectedItem = current.Length == 0 ? null : current;
            _lblFooterStatus.Text = _isNew ? "填写完成后保存，系统自动校验并记忆。" : "当前状态：" + _scheme.LastStatus + (string.IsNullOrEmpty(_scheme.LastStatusReason) ? "" : " · " + _scheme.LastStatusReason);
        }

        private void BrowseExcel()
        {
            using (OpenFileDialog d = new OpenFileDialog())
            {
                d.Title = "选择客户 Excel 数据库";
                d.Filter = "Excel 数据库 (*.xlsx;*.xls;*.xlsm)|*.xlsx;*.xls;*.xlsm|所有文件 (*.*)|*.*";
                d.CheckFileExists = true;
                string cur = _txtExcel.Text;
                if (!string.IsNullOrEmpty(cur) && File.Exists(cur)) d.InitialDirectory = Path.GetDirectoryName(cur);
                if (d.ShowDialog(this) == DialogResult.OK)
                {
                    _txtExcel.Text = d.FileName;
                    _data = null;
                    _lblMapping.Text = "字段映射：Excel 已更改，请点击“测试加载 / 自动匹配”";
                    _lblMapping.ForeColor = ManagerTheme.TextMuted;
                    LoadExcelData(false);
                }
            }
        }

        private void BrowseTemplate()
        {
            using (OpenFileDialog d = new OpenFileDialog())
            {
                d.Title = "选择 BarTender 标签模板";
                d.Filter = "BarTender 模板 (*.btw)|*.btw|所有文件 (*.*)|*.*";
                d.CheckFileExists = true;
                string cur = _txtTemplate.Text;
                if (!string.IsNullOrEmpty(cur) && File.Exists(cur)) d.InitialDirectory = Path.GetDirectoryName(cur);
                if (d.ShowDialog(this) == DialogResult.OK)
                {
                    _txtTemplate.Text = d.FileName;
                    _fields = null;
                    _fieldsTemplate = "";
                    _lblMapping.Text = "字段映射：模板已更改，请点击“测试加载 / 自动匹配”";
                    _lblMapping.ForeColor = ManagerTheme.TextMuted;
                }
            }
        }

        private bool LoadExcelData(bool showMessage)
        {
            string path = _txtExcel.Text.Trim();
            if (path.Length == 0 || !File.Exists(path))
            {
                _data = null;
                if (showMessage) Localization.ShowMessageBox(this, "请先选择存在的 Excel 数据库。", "数据源", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return false;
            }
            this.Cursor = Cursors.WaitCursor;
            try
            {
                _data = ExcelReader.Read(path, _cmbSheet.Text, true);
                _cmbSheet.Items.Clear();
                foreach (string sn in _data.SheetNames) _cmbSheet.Items.Add(sn);
                if (!string.IsNullOrEmpty(_data.SheetName)) _cmbSheet.Text = _data.SheetName;
                _lblDataInfo.Text = "工作表：" + _data.SheetName + "    ·    " + _data.Rows.Count + " 行数据    ·    " + _data.Columns.Length + " 列";
                return true;
            }
            catch (Exception ex)
            {
                _data = null;
                if (showMessage) Localization.ShowMessageBox(this, "读取 Excel 失败：" + ex.Message, "数据源", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
            finally { this.Cursor = Cursors.Default; }
        }

        private bool EnsureData()
        {
            if (_data != null) return true;
            return LoadExcelData(true);
        }

        private List<string> UnusedFieldNames()
        {
            List<string> u = new List<string>();
            if (_fields == null) return u;
            foreach (TemplateField f in _fields) if (!f.Used) u.Add(f.Name);
            return u;
        }

        private bool EnsureTemplateFields(bool showErrors)
        {
            string path = _txtTemplate.Text.Trim();
            if (path.Length == 0 || !File.Exists(path))
            {
                if (showErrors) Localization.ShowMessageBox(this, "请先选择存在的 BarTender 模板。", "模板", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return false;
            }
            if (_fields != null && string.Equals(_fieldsTemplate, path, StringComparison.OrdinalIgnoreCase)) return true;
            this.Cursor = Cursors.WaitCursor;
            try
            {
                string printer = _cmbPrinter.SelectedItem == null ? null : _cmbPrinter.SelectedItem.ToString();
                _fields = SchemeAutomation.Open(path, printer) ?? new List<TemplateField>();
                _fieldsTemplate = path;
                return true;
            }
            catch (Exception ex)
            {
                _fields = null;
                if (showErrors) Localization.ShowMessageBox(this, "读取模板字段失败：" + ex.Message, "模板", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
            finally { this.Cursor = Cursors.Default; }
        }

        private void TestAndAutoMap()
        {
            if (!EnsureData()) return;
            if (!EnsureTemplateFields(true)) return;
            bool changed = SchemeService.AutoMap(_settings, _data, _fields);
            _settings.TemplatePath = _txtTemplate.Text.Trim();
            UpdateMappingLabel();
            _lblFooterStatus.Text = "字段匹配完成；保存后会写入方案并重新校验。";
        }

        private void UpdateMappingLabel()
        {
            if (_fields == null || _data == null)
            {
                _lblMapping.Text = "字段映射：尚未加载数据或模板";
                _lblMapping.ForeColor = ManagerTheme.TextMuted;
                return;
            }
            Dictionary<string, string> map = _settings.GetMapping(_txtTemplate.Text.Trim());
            int required = 0, mapped = 0;
            List<string> missing = new List<string>();
            foreach (TemplateField f in _fields)
            {
                if (!f.Used || string.IsNullOrEmpty(f.Name)) continue;
                required++;
                string col;
                bool ok = map.TryGetValue(f.Name, out col) && !string.IsNullOrEmpty(col);
                if (ok)
                {
                    ok = false;
                    foreach (string c in _data.Columns) if (string.Equals(c, col, StringComparison.OrdinalIgnoreCase)) { ok = true; break; }
                }
                if (ok) mapped++; else missing.Add(f.Name);
            }
            _lblMapping.Text = "字段映射：" + mapped + " / " + required + " 已匹配" + (missing.Count > 0 ? "    ·    未匹配：" + string.Join("、", missing.ToArray()) : "");
            _lblMapping.ForeColor = missing.Count == 0 ? ManagerTheme.Success : ManagerTheme.Warning;
        }

        private void OpenMapping()
        {
            if (!EnsureData()) return;
            if (!EnsureTemplateFields(true)) return;
            List<string> names = new List<string>();
            foreach (TemplateField f in _fields) names.Add(f.Name);
            Dictionary<string, string> current = _settings.GetMapping(_txtTemplate.Text.Trim());
            using (MappingForm f = new MappingForm(names, _data.Columns, current, UnusedFieldNames()))
            {
                if (f.ShowDialog(this) == DialogResult.OK)
                {
                    _settings.Mappings[_txtTemplate.Text.Trim()] = f.Mapping;
                    UpdateMappingLabel();
                    _lblFooterStatus.Text = "字段映射已修改；保存后生效。";
                }
            }
        }

        private void OpenMappingDetail()
        {
            if (!EnsureData()) return;
            if (!EnsureTemplateFields(true)) return;
            List<string> names = new List<string>();
            foreach (TemplateField f in _fields) names.Add(f.Name);
            using (MappingDetailForm f = new MappingDetailForm(_txtTemplate.Text.Trim(), names, _settings.GetMapping(_txtTemplate.Text.Trim()), _data.Columns, UnusedFieldNames()))
                f.ShowDialog(this);
        }

        private void OpenColumnSettings()
        {
            if (!EnsureData()) return;
            List<string> names = new List<string>(_data.Columns);
            using (ColumnLayoutEditorForm f = new ColumnLayoutEditorForm(names, _settings.ColumnLayout))
            {
                if (f.ShowDialog(this) == DialogResult.OK)
                {
                    _settings.ColumnLayout = f.GetLayout();
                    _lblFooterStatus.Text = "列顺序、宽度、隐藏和冻结设置已修改；保存后生效。";
                }
            }
        }

        private void SaveScheme()
        {
            string name = _txtName.Text.Trim();
            if (name.Length == 0)
            {
                Localization.ShowMessageBox(this, "请填写标签方案名称。", "保存", MessageBoxButtons.OK, MessageBoxIcon.Information);
                _txtName.Focus();
                return;
            }
            string excel = _txtExcel.Text.Trim();
            string template = _txtTemplate.Text.Trim();
            if (excel.Length > 0 && !File.Exists(excel))
            {
                Localization.ShowMessageBox(this, "Excel 数据库路径不存在，请重新选择。", "保存", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _txtExcel.Focus();
                return;
            }
            if (template.Length > 0 && !File.Exists(template))
            {
                Localization.ShowMessageBox(this, "BarTender 模板路径不存在，请重新选择。", "保存", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _txtTemplate.Focus();
                return;
            }
            if (_chkEnabled.Checked && (excel.Length == 0 || template.Length == 0))
            {
                DialogResult dr = Localization.ShowMessageBox(this, "尚未选择 Excel 或模板，启用后方案将处于异常状态。\r\n仍要保存吗？", "保存",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (dr != DialogResult.Yes) return;
            }
            // A warm BarTender bridge makes a real re-validation cheap, but an
            // edit that only changes the name, group, notes, favorite/default
            // flag or print-behaviour does not need to reopen Excel and the
            // template at all.  Reuse the previous validation in that case.
            bool wasEnabled = _scheme.Enabled;
            string oldStatus = _scheme.LastStatus ?? "";
            string oldReason = _scheme.LastStatusReason ?? "";
            DateTime oldUpdated = _scheme.UpdatedAt;
            AppSettings oldSettings = null;
            if (!_isNew)
            {
                try { oldSettings = ManagerStore.LoadSchemeSettings(_scheme); } catch { }
            }
            this.Cursor = Cursors.WaitCursor;
            this.Enabled = false;
            try
            {
                _settings.ExcelPath = excel;
                _settings.SheetName = _cmbSheet.Text.Trim();
                _settings.TemplatePath = template;
                _settings.PrinterName = _cmbPrinter.SelectedItem == null ? "" : _cmbPrinter.SelectedItem.ToString();
                _settings.PrintSpeed = _txtSpeed.Text.Trim();
                _settings.PrintDensity = _txtDensity.Text.Trim();
                _settings.DefaultCopiesEnabled = _chkDefaultCopies.Checked;
                _settings.SelectionMode = _cmbSelection.SelectedIndex == 1 ? "Multi" : "Single";
                _settings.PrintPopupMode = _cmbPopup.SelectedIndex == 0 ? "None" : (_cmbPopup.SelectedIndex == 1 ? "Confirm" : "All");

                _scheme.Group = SchemeGrouping.Register(_customer, _cmbGroup.Text);
                _scheme.CommonGroup = CommonTagGrouping.Register(_cmbCommonGroup.Text);
                _scheme.Name = name;
                _scheme.Notes = _txtNotes.Text.Trim();
                _scheme.Enabled = _chkEnabled.Checked;
                _scheme.IsDefault = _chkDefault.Checked;
                _scheme.Favorite = _chkFavorite.Checked;
                _scheme.CustomerId = _customer.Id;
                if (_isNew && ManagerStore.Data.FindScheme(_scheme.Id) == null) ManagerStore.Data.Schemes.Add(_scheme);
                if (_scheme.IsDefault)
                {
                    foreach (SchemeRecord s in ManagerStore.Data.SchemesFor(_customer.Id))
                        if (s != _scheme) s.IsDefault = false;
                }
                _lblFooterStatus.Text = "正在校验绑定，请稍候…";
                this.Refresh();
                bool reuseValidation = !_isNew && wasEnabled && _chkEnabled.Checked && oldSettings != null &&
                    string.Equals(oldStatus, "正常", StringComparison.Ordinal) &&
                    BindingUnchanged(oldSettings, _settings) && !BindingFilesNewer(_settings, oldUpdated);
                SchemeValidationResult r;
                if (reuseValidation)
                {
                    r = new SchemeValidationResult();
                    r.Status = oldStatus;
                    r.Reason = oldReason;
                }
                else
                {
                    try
                    {
                        string oldThumb = ManagerStore.ThumbnailPath(_scheme.Id);
                        if (File.Exists(oldThumb)) File.Delete(oldThumb);
                    }
                    catch { }
                    r = SchemeService.Validate(_scheme, _settings);
                }
                _scheme.LastStatus = r.Status;
                _scheme.LastStatusReason = r.Reason ?? "";
                ManagerStore.SaveSchemeSettings(_scheme, _settings, false);
                if (!reuseValidation && ManagerStore.IsNormalStatus(r.Status))
                {
                    string thumbError;
                    SchemeThumbnailService.Generate(_scheme, _settings, r, out thumbError);
                }
                ManagerStore.Save();
                SavedStatus = r.Status;
                SavedStatusReason = r.Reason;
                DialogResult = DialogResult.OK;
                this.Close();
            }
            catch (Exception ex)
            {
                Localization.ShowMessageBox(this, "保存方案失败：" + ex.Message, "保存", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                this.Enabled = true;
                this.Cursor = Cursors.Default;
            }
        }

        private static bool BindingUnchanged(AppSettings oldSettings, AppSettings current)
        {
            if (oldSettings == null || current == null) return false;
            if (!string.Equals((oldSettings.ExcelPath ?? "").Trim(), (current.ExcelPath ?? "").Trim(), StringComparison.OrdinalIgnoreCase)) return false;
            if (!string.Equals((oldSettings.TemplatePath ?? "").Trim(), (current.TemplatePath ?? "").Trim(), StringComparison.OrdinalIgnoreCase)) return false;
            if (!string.Equals((oldSettings.SheetName ?? "").Trim(), (current.SheetName ?? "").Trim(), StringComparison.OrdinalIgnoreCase)) return false;
            string template = current.TemplatePath ?? "";
            Dictionary<string, string> before = oldSettings.GetMapping(template);
            Dictionary<string, string> after = current.GetMapping(template);
            if (before.Count != after.Count) return false;
            foreach (KeyValuePair<string, string> kv in before)
            {
                string v;
                if (!after.TryGetValue(kv.Key, out v)) return false;
                if (!string.Equals((kv.Value ?? "").Trim(), (v ?? "").Trim(), StringComparison.OrdinalIgnoreCase)) return false;
            }
            return true;
        }

        private static bool BindingFilesNewer(AppSettings settings, DateTime validatedAt)
        {
            if (settings == null || validatedAt == DateTime.MinValue) return true;
            DateTime cutoff = validatedAt.ToUniversalTime().AddSeconds(1);
            foreach (string path in new string[] { settings.ExcelPath, settings.TemplatePath })
            {
                if (string.IsNullOrEmpty(path) || !File.Exists(path)) return true;
                try { if (File.GetLastWriteTimeUtc(path) > cutoff) return true; } catch { return true; }
            }
            return false;
        }
    }
}
