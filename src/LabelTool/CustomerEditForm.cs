using System;
using System.Drawing;
using System.Windows.Forms;

namespace LabelTool
{
    public class CustomerEditForm : Form
    {
        private readonly CustomerRecord _customer;
        private readonly bool _isNew;
        private TextBox _txtCode;
        private TextBox _txtName;
        private TextBox _txtNotes;
        private CheckBox _chkEnabled;

        public CustomerEditForm(CustomerRecord customer, bool isNew)
        {
            _customer = customer;
            _isNew = isNew;
            this.Text = isNew ? "新增客户" : "编辑客户";
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.StartPosition = FormStartPosition.CenterParent;
            this.MinimizeBox = false;
            this.MaximizeBox = false;
            this.ShowInTaskbar = false;
            this.Font = ManagerTheme.FontNormal;
            this.ClientSize = new Size(500, 360);
            this.BackColor = ManagerTheme.PageBackground;
            try { this.Icon = AppIcon.Get(); } catch { }

            Label title = new Label();
            title.Text = this.Text;
            title.Font = ManagerTheme.FontTitle;
            title.ForeColor = ManagerTheme.TextPrimary;
            title.AutoSize = true;
            title.Location = new Point(20, 16);
            this.Controls.Add(title);

            int y = 66;
            AddLabel("客户编码", y);
            _txtCode = new TextBox();
            _txtCode.Location = new Point(112, y - 4);
            _txtCode.Size = new Size(352, 26);
            this.Controls.Add(_txtCode);
            y += 48;
            AddLabel("客户名称", y);
            _txtName = new TextBox();
            _txtName.Location = new Point(112, y - 4);
            _txtName.Size = new Size(352, 26);
            this.Controls.Add(_txtName);
            y += 48;
            AddLabel("备注", y);
            _txtNotes = new TextBox();
            _txtNotes.Multiline = true;
            _txtNotes.ScrollBars = ScrollBars.Vertical;
            _txtNotes.Location = new Point(112, y - 4);
            _txtNotes.Size = new Size(352, 78);
            this.Controls.Add(_txtNotes);
            _chkEnabled = new CheckBox();
            _chkEnabled.Text = "启用该客户";
            _chkEnabled.AutoSize = true;
            _chkEnabled.ForeColor = ManagerTheme.TextPrimary;
            _chkEnabled.Location = new Point(112, 272);
            _chkEnabled.Checked = _customer.Enabled;
            this.Controls.Add(_chkEnabled);

            Button ok = ManagerTheme.MakeButton(isNew ? "新增" : "保存", true);
            ok.Size = new Size(86, 32);
            ok.Location = new Point(288, 308);
            ok.Click += new EventHandler(OnOk);
            this.Controls.Add(ok);
            Button cancel = ManagerTheme.MakeButton("取消", false);
            cancel.Size = new Size(86, 32);
            cancel.Location = new Point(380, 308);
            cancel.DialogResult = DialogResult.Cancel;
            this.Controls.Add(cancel);
            this.AcceptButton = ok;
            this.CancelButton = cancel;

            _txtCode.Text = _customer.Code ?? "";
            _txtName.Text = _customer.Name ?? "";
            _txtNotes.Text = _customer.Notes ?? "";
            this.Shown += delegate { _txtCode.Focus(); _txtCode.SelectAll(); };
        }

        private void AddLabel(string text, int y)
        {
            Label l = new Label();
            l.Text = text;
            l.ForeColor = ManagerTheme.TextMuted;
            l.AutoSize = true;
            l.Location = new Point(22, y);
            this.Controls.Add(l);
        }

        private void OnOk(object sender, EventArgs e)
        {
            string code = _txtCode.Text.Trim();
            string name = _txtName.Text.Trim();
            if (code.Length == 0)
            {
                Localization.ShowMessageBox(this, "请填写客户编码。", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                _txtCode.Focus();
                return;
            }
            if (name.Length == 0)
            {
                Localization.ShowMessageBox(this, "请填写客户名称。", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                _txtName.Focus();
                return;
            }
            foreach (CustomerRecord c in ManagerStore.Data.Customers)
            {
                if (c == _customer) continue;
                if (string.Equals(c.Code, code, StringComparison.OrdinalIgnoreCase))
                {
                    Localization.ShowMessageBox(this, "客户编码已存在，请使用唯一编码。", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    _txtCode.Focus();
                    return;
                }
                if (string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase))
                {
                    Localization.ShowMessageBox(this, "客户名称已存在，请确认是否重复。", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    _txtName.Focus();
                    return;
                }
            }
            _customer.Code = code;
            _customer.Name = name;
            _customer.Notes = _txtNotes.Text.Trim();
            _customer.Enabled = _chkEnabled.Checked;
            _customer.UpdatedAt = DateTime.Now;
            DialogResult = DialogResult.OK;
            this.Close();
        }
    }
}
