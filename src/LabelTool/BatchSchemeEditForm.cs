using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Printing;
using System.Windows.Forms;

namespace LabelTool
{
    /// <summary>Batch-edit grouping, enabled state and default printer of schemes.</summary>
    public class BatchSchemeEditForm : Form
    {
        private class BatchSchemeItem
        {
            public readonly SchemeRecord Scheme;
            public BatchSchemeItem(SchemeRecord scheme) { Scheme = scheme; }
            public string DisplayText
            {
                get
                {
                    if (Scheme == null) return "";
                    string text = Scheme.Name ?? "";
                    if (!Scheme.Enabled) text += "（已停用）";
                    return text;
                }
            }
            public override string ToString() { return DisplayText; }
        }

        private readonly CustomerRecord _customer;
        private CheckedListBox _list;
        private ComboBox _cmbGroup;
        private ComboBox _cmbCommonGroup;
        private ComboBox _cmbEnabled;
        private ComboBox _cmbPrinter;

        public readonly List<SchemeRecord> CheckedSchemes = new List<SchemeRecord>();
        public bool ChangeGroup;
        public string GroupValue = "";
        public bool ChangeCommonGroup;
        public string CommonGroupValue = "";
        public bool ChangeEnabled;
        public bool EnabledValue = true;
        public bool ChangePrinter;
        public string PrinterValue = "";

        public BatchSchemeEditForm(CustomerRecord customer, List<SchemeRecord> schemes)
            : this(customer, schemes, null)
        {
        }

        public BatchSchemeEditForm(CustomerRecord customer, List<SchemeRecord> schemes, List<SchemeRecord> preselect)
        {
            _customer = customer;
            this.Text = "批量设置方案";
            this.ClientSize = new Size(560, 570);
            this.StartPosition = FormStartPosition.CenterParent;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MinimizeBox = false;
            this.MaximizeBox = false;
            this.ShowInTaskbar = false;
            this.Font = ManagerTheme.FontNormal;
            this.BackColor = Color.White;
            try { this.Icon = AppIcon.Get(); } catch { }
            Label hint = ManagerTheme.MakeLabel("勾选要批量修改的方案，然后选择要修改的项目；没有选择“不修改”的项目才会被更新。", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            hint.Location = new Point(16, 14);
            hint.AutoSize = true;
            this.Controls.Add(hint);
            _list = new CheckedListBox();
            _list.Location = new Point(16, 42);
            _list.Size = new Size(528, 204);
            _list.CheckOnClick = true;
            _list.IntegralHeight = false;
            _list.DisplayMember = "DisplayText";
            foreach (SchemeRecord s in schemes) _list.Items.Add(new BatchSchemeItem(s));
            if (preselect != null && preselect.Count > 0)
            {
                for (int i = 0; i < _list.Items.Count; i++)
                {
                    SchemeRecord item = ((BatchSchemeItem)_list.Items[i]).Scheme;
                    if (preselect.Contains(item)) _list.SetItemChecked(i, true);
                }
            }
            this.Controls.Add(_list);
            Button all = ManagerTheme.MakeButton("全选", false);
            all.Size = new Size(72, 28);
            all.Location = new Point(16, 252);
            all.Click += delegate { for (int i = 0; i < _list.Items.Count; i++) _list.SetItemChecked(i, true); };
            this.Controls.Add(all);
            Button none = ManagerTheme.MakeButton("全不选", false);
            none.Size = new Size(80, 28);
            none.Location = new Point(94, 252);
            none.Click += delegate { for (int i = 0; i < _list.Items.Count; i++) _list.SetItemChecked(i, false); };
            this.Controls.Add(none);

            Label dummyLabel;
            _cmbGroup = AddField("客户分组", 292, out dummyLabel);
            _cmbGroup.Items.Add(Localization.Translate("（不修改）"));
            _cmbGroup.Items.Add(Localization.Translate("未分组"));
            foreach (string g in SchemeGrouping.GetGroups(_customer)) _cmbGroup.Items.Add(g);
            _cmbGroup.SelectedIndex = 0;

            _cmbCommonGroup = AddField("常用分组", 330, out dummyLabel);
            _cmbCommonGroup.Items.Add(Localization.Translate("（不修改）"));
            _cmbCommonGroup.Items.Add(Localization.Translate("未分组"));
            foreach (string g in CommonTagGrouping.GetGroups()) _cmbCommonGroup.Items.Add(g);
            _cmbCommonGroup.SelectedIndex = 0;

            _cmbEnabled = AddField("状态", 368, out dummyLabel);
            _cmbEnabled.Items.Add(Localization.Translate("（不修改）"));
            _cmbEnabled.Items.Add(Localization.Translate("启用"));
            _cmbEnabled.Items.Add(Localization.Translate("停用"));
            _cmbEnabled.SelectedIndex = 0;

            _cmbPrinter = AddField("默认打印机", 406, out dummyLabel);
            _cmbPrinter.Items.Add(Localization.Translate("（不修改）"));
            _cmbPrinter.Items.Add(Localization.Translate("（清空默认，打印时选择）"));
            AddUniquePrinterNames(_cmbPrinter, schemes);
            _cmbPrinter.SelectedIndex = 0;

            Button ok = ManagerTheme.MakeButton("应用", true);
            ok.Size = new Size(100, 32);
            ok.Location = new Point(332, 472);
            ok.Click += delegate { ApplyAndClose(); };
            this.Controls.Add(ok);
            Button cancel = ManagerTheme.MakeButton("取消", false);
            cancel.Size = new Size(100, 32);
            cancel.Location = new Point(440, 472);
            cancel.Click += delegate { this.DialogResult = DialogResult.Cancel; this.Close(); };
            this.Controls.Add(cancel);
            this.AcceptButton = ok;
            this.CancelButton = cancel;
        }

        private ComboBox AddField(string caption, int y, out Label label)
        {
            label = ManagerTheme.MakeLabel(caption, ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            label.Location = new Point(18, y + 5);
            label.AutoSize = true;
            this.Controls.Add(label);
            ComboBox c = new ComboBox();
            c.DropDownStyle = ComboBoxStyle.DropDownList;
            c.Location = new Point(110, y);
            c.Size = new Size(432, 25);
            this.Controls.Add(c);
            return c;
        }

        private static void AddUniquePrinterNames(ComboBox combo, List<SchemeRecord> schemes)
        {
            List<string> names = new List<string>();
            try
            {
                foreach (string p in PrinterSettings.InstalledPrinters)
                    if (!string.IsNullOrEmpty(p) && !names.Contains(p)) names.Add(p);
            }
            catch { }
            foreach (SchemeRecord s in schemes)
                if (!string.IsNullOrEmpty(s.PrinterName) && !names.Contains(s.PrinterName)) names.Add(s.PrinterName);
            names.Sort(StringComparer.CurrentCultureIgnoreCase);
            foreach (string p in names) combo.Items.Add(p);
        }

        private void ApplyAndClose()
        {
            CheckedSchemes.Clear();
            for (int i = 0; i < _list.Items.Count; i++)
                if (_list.GetItemChecked(i)) CheckedSchemes.Add(((BatchSchemeItem)_list.Items[i]).Scheme);
            if (CheckedSchemes.Count == 0)
            {
                Localization.ShowMessageBox(this, "请先勾选要修改的方案。", "批量设置方案", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            ChangeGroup = _cmbGroup.SelectedIndex > 0;
            GroupValue = _cmbGroup.SelectedIndex <= 1 ? "" : Convert.ToString(_cmbGroup.SelectedItem);
            ChangeCommonGroup = _cmbCommonGroup.SelectedIndex > 0;
            CommonGroupValue = _cmbCommonGroup.SelectedIndex <= 1 ? "" : Convert.ToString(_cmbCommonGroup.SelectedItem);
            ChangeEnabled = _cmbEnabled.SelectedIndex > 0;
            EnabledValue = _cmbEnabled.SelectedIndex == 1;
            ChangePrinter = _cmbPrinter.SelectedIndex > 0;
            PrinterValue = _cmbPrinter.SelectedIndex <= 1 ? "" : Convert.ToString(_cmbPrinter.SelectedItem);
            if (!ChangeGroup && !ChangeCommonGroup && !ChangeEnabled && !ChangePrinter)
            {
                Localization.ShowMessageBox(this, "请至少选择一项要修改的内容。", "批量设置方案", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            this.DialogResult = DialogResult.OK;
            this.Close();
        }
    }
}
