using System;
using System.Drawing;
using System.Windows.Forms;

namespace LabelTool
{
    /// <summary>Right-click editor used to assign one scheme to a customer group.</summary>
    public class SchemeGroupPickerForm : Form
    {
        private readonly ComboBox _cmb;
        public string SelectedGroup { get { return SchemeGrouping.Normalize(_cmb.Text); } }

        public SchemeGroupPickerForm(CustomerRecord customer, SchemeRecord scheme)
        {
            this.Text = "设置客户分组";
            this.ClientSize = new Size(430, 194);
            this.StartPosition = FormStartPosition.CenterParent;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MinimizeBox = false;
            this.MaximizeBox = false;
            this.ShowInTaskbar = false;
            this.Font = ManagerTheme.FontNormal;
            this.BackColor = Color.White;
            try { this.Icon = AppIcon.Get(); } catch { }
            Label lab = ManagerTheme.MakeLabel("客户分组", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            lab.Location = new Point(18, 24);
            this.Controls.Add(lab);
            _cmb = new ComboBox();
            _cmb.DropDownStyle = ComboBoxStyle.DropDown;
            _cmb.Location = new Point(90, 20);
            _cmb.Size = new Size(318, 25);
            _cmb.Items.Add("");
            foreach (string g in SchemeGrouping.GetGroups(customer)) _cmb.Items.Add(g);
            _cmb.Text = scheme == null ? "" : (scheme.Group ?? "");
            this.Controls.Add(_cmb);
            Label hint = ManagerTheme.MakeLabel("选择已有分组，或直接输入新分组名；留空表示“未分组”。保存后立即生效。", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            hint.AutoSize = false;
            hint.Location = new Point(90, 56);
            hint.Size = new Size(318, 42);
            this.Controls.Add(hint);
            Button ok = ManagerTheme.MakeButton("确定", true);
            ok.Size = new Size(96, 30);
            ok.Location = new Point(216, 136);
            ok.Click += delegate { this.DialogResult = DialogResult.OK; this.Close(); };
            this.Controls.Add(ok);
            Button cancel = ManagerTheme.MakeButton("取消", false);
            cancel.Size = new Size(96, 30);
            cancel.Location = new Point(316, 136);
            cancel.Click += delegate { this.DialogResult = DialogResult.Cancel; this.Close(); };
            this.Controls.Add(cancel);
            this.AcceptButton = ok;
            this.CancelButton = cancel;
        }
    }
}
