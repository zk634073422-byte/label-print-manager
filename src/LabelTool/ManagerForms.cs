using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;

namespace LabelTool
{
    public class ManagerHelpForm : Form
    {
        private Image _qrImage;

        public ManagerHelpForm()
        {
            this.Text = "帮助说明";
            this.StartPosition = FormStartPosition.CenterParent;
            this.FormBorderStyle = FormBorderStyle.Sizable;
            this.ShowInTaskbar = false;
            this.Font = ManagerTheme.FontNormal;
            this.ClientSize = new Size(980, 680);
            this.MinimumSize = new Size(760, 500);
            this.BackColor = ManagerTheme.PageBackground;
            try { this.Icon = AppIcon.Get(); } catch { }

            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 2;
            root.RowCount = 3;
            root.BackColor = ManagerTheme.PageBackground;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 254F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 58F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 54F));
            this.Controls.Add(root);

            Panel helpHeader = new Panel();
            helpHeader.Dock = DockStyle.Fill;
            helpHeader.BackColor = ManagerTheme.PageBackground;
            Label title = new Label();
            title.Text = "标签打印管理系统使用帮助";
            title.Font = ManagerTheme.FontTitle;
            title.ForeColor = ManagerTheme.TextPrimary;
            title.AutoSize = true;
            title.Location = new Point(20, 16);
            helpHeader.Controls.Add(title);
            root.Controls.Add(helpHeader, 0, 0);
            root.SetColumnSpan(helpHeader, 2);

            RichTextBox text = new RichTextBox();
            text.Dock = DockStyle.Fill;
            text.BorderStyle = BorderStyle.None;
            text.BackColor = Color.White;
            text.Font = ManagerTheme.FontNormal;
            text.ReadOnly = true;
            text.DetectUrls = false;
            text.Padding = new Padding(0);
            text.Margin = new Padding(0);
            text.Text = Localization.T("help.manager.body");
            text.Select(0, 0);
            Panel holder = new Panel();
            holder.Dock = DockStyle.Fill;
            holder.BackColor = Color.White;
            holder.Padding = new Padding(24, 4, 10, 8);
            holder.Controls.Add(text);
            root.Controls.Add(holder, 0, 1);

            FlowLayoutPanel contact = BuildContactPanel();
            contact.Dock = DockStyle.Fill;
            contact.Margin = new Padding(0);
            root.Controls.Add(contact, 1, 1);

            Panel helpFooter = new Panel();
            helpFooter.Dock = DockStyle.Fill;
            helpFooter.BackColor = ManagerTheme.PageBackground;
            root.Controls.Add(helpFooter, 0, 2);
            root.SetColumnSpan(helpFooter, 2);
            Button close = ManagerTheme.MakeButton("关闭", true);
            close.Size = new Size(90, 32);
            close.Location = new Point(helpFooter.Width - 106, 11);
            close.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            close.Click += delegate { this.Close(); };
            helpFooter.Controls.Add(close);
            this.CancelButton = close;
            helpFooter.Resize += delegate { close.Location = new Point(helpFooter.ClientSize.Width - 106, 11); };
        }

        private FlowLayoutPanel BuildContactPanel()
        {
            FlowLayoutPanel p = new FlowLayoutPanel();
            p.FlowDirection = FlowDirection.TopDown;
            p.WrapContents = false;
            p.AutoScroll = true;
            p.BackColor = Color.White;
            p.Padding = new Padding(14, 12, 14, 12);
            p.Margin = new Padding(0);

            Label title = new Label();
            title.Text = "联系方式";
            title.AutoSize = true;
            title.Font = new Font(this.Font.FontFamily, 12F, FontStyle.Bold);
            title.ForeColor = Color.FromArgb(40, 47, 57);
            title.Margin = new Padding(0, 0, 0, 4);
            p.Controls.Add(title);

            Label intro = new Label();
            intro.Text = "激活、换机、售后支持请联系：";
            intro.AutoSize = true;
            intro.ForeColor = Color.FromArgb(105, 114, 126);
            intro.Margin = new Padding(0, 0, 0, 10);
            p.Controls.Add(intro);

            Label emailCaption = new Label();
            emailCaption.Text = "邮箱";
            emailCaption.AutoSize = true;
            emailCaption.ForeColor = Color.FromArgb(105, 114, 126);
            emailCaption.Margin = new Padding(0);
            p.Controls.Add(emailCaption);

            LinkLabel emailLink = new LinkLabel();
            emailLink.Text = "your-email@example.com";
            emailLink.AutoSize = true;
            emailLink.Font = new Font(this.Font.FontFamily, 10.5F, FontStyle.Bold);
            emailLink.LinkColor = Color.FromArgb(0, 112, 204);
            emailLink.ActiveLinkColor = Color.FromArgb(0, 80, 160);
            emailLink.Margin = new Padding(0, 2, 0, 10);
            emailLink.LinkClicked += delegate(object sender, LinkLabelLinkClickedEventArgs e)
            {
                try
                {
                    ProcessStartInfo psi = new ProcessStartInfo();
                    psi.FileName = "mailto:your-email@example.com";
                    psi.UseShellExecute = true;
                    Process.Start(psi);
                }
                catch { }
            };
            p.Controls.Add(emailLink);

            Label wechatCaption = new Label();
            wechatCaption.Text = "微信";
            wechatCaption.AutoSize = true;
            wechatCaption.ForeColor = Color.FromArgb(105, 114, 126);
            wechatCaption.Margin = new Padding(0);
            p.Controls.Add(wechatCaption);

            Label copyHint = new Label();
            copyHint.AutoSize = false;
            copyHint.Size = new Size(210, 18);
            copyHint.Text = "点击微信号可复制";
            copyHint.ForeColor = Color.FromArgb(145, 153, 164);
            copyHint.Font = new Font(this.Font.FontFamily, 8F, FontStyle.Regular);
            copyHint.Margin = new Padding(0, 2, 0, 8);

            LinkLabel wechatLink = new LinkLabel();
            wechatLink.Text = "YourWeChatID";
            wechatLink.AutoSize = true;
            wechatLink.Font = new Font(this.Font.FontFamily, 12F, FontStyle.Bold);
            wechatLink.LinkColor = Color.FromArgb(0, 112, 204);
            wechatLink.ActiveLinkColor = Color.FromArgb(0, 80, 160);
            wechatLink.Margin = new Padding(0, 2, 0, 2);
            wechatLink.LinkClicked += delegate(object sender, LinkLabelLinkClickedEventArgs e)
            {
                try
                {
                    Clipboard.SetText("YourWeChatID");
                    copyHint.Text = "微信号 YourWeChatID 已复制";
                }
                catch { }
            };
            p.Controls.Add(wechatLink);
            p.Controls.Add(copyHint);

            _qrImage = LoadContactQr();
            if (_qrImage != null)
            {
                PictureBox qr = new PictureBox();
                qr.Size = new Size(200, 200);
                qr.SizeMode = PictureBoxSizeMode.Zoom;
                qr.BorderStyle = BorderStyle.FixedSingle;
                qr.BackColor = Color.White;
                qr.Image = _qrImage;
                qr.Margin = new Padding(0, 6, 0, 4);
                p.Controls.Add(qr);

                Label qrCaption = new Label();
                qrCaption.Text = "微信扫码添加";
                qrCaption.AutoSize = true;
                qrCaption.ForeColor = Color.FromArgb(105, 114, 126);
                qrCaption.Margin = new Padding(0);
                p.Controls.Add(qrCaption);
            }
            else
            {
                Label qrMissing = new Label();
                qrMissing.Text = "二维码资源未加载，请直接添加以上微信。";
                qrMissing.AutoSize = false;
                qrMissing.Size = new Size(210, 44);
                qrMissing.ForeColor = Color.FromArgb(170, 80, 30);
                qrMissing.Margin = new Padding(0, 10, 0, 0);
                p.Controls.Add(qrMissing);
            }
            return p;
        }

        private static Image LoadContactQr()
        {
            try
            {
                using (Stream s = ResourceUtil.Open("LabelTool.ContactQr.png", ".ContactQr.png"))
                {
                    if (s == null) return null;
                    using (Image img = Image.FromStream(s))
                    {
                        return new Bitmap(img);
                    }
                }
            }
            catch { return null; }
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            base.OnFormClosed(e);
            if (_qrImage != null)
            {
                try { _qrImage.Dispose(); } catch { }
                _qrImage = null;
            }
        }
    }

    public class ManagerSettingsForm : Form
    {
        private readonly ManagerShellForm _host;
        private ComboBox _cmbLanguage;

        public ManagerSettingsForm(ManagerShellForm host)
        {
            _host = host;
            this.Text = Localization.T("settings.title");
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.StartPosition = FormStartPosition.CenterParent;
            this.MinimizeBox = false;
            this.MaximizeBox = false;
            this.ShowInTaskbar = false;
            this.Font = ManagerTheme.FontNormal;
            this.ClientSize = new Size(600, 580);
            this.BackColor = ManagerTheme.PageBackground;
            try { this.Icon = AppIcon.Get(); } catch { }

            Label title = new Label();
            title.Text = Localization.T("settings.title");
            title.Font = ManagerTheme.FontTitle;
            title.ForeColor = ManagerTheme.TextPrimary;
            title.AutoSize = true;
            title.Location = new Point(20, 16);
            this.Controls.Add(title);
            Label sub = new Label();
            sub.Text = Localization.T("settings.subtitle");
            sub.ForeColor = ManagerTheme.TextMuted;
            sub.Font = ManagerTheme.FontSmall;
            sub.AutoSize = true;
            sub.Location = new Point(22, 50);
            this.Controls.Add(sub);

            Panel card = new Panel();
            card.BackColor = Color.White;
            card.BorderStyle = BorderStyle.FixedSingle;
            card.Location = new Point(20, 84);
            card.Size = new Size(560, 270);
            this.Controls.Add(card);

            int y = 16;
            AddRow(card, Localization.T("settings.software_name"), Localization.T("settings.software_name_value"), ref y);
            AddRow(card, Localization.T("settings.version_date"), AppInfo.Version + "  /  " + AppInfo.BuildDate, ref y);
            AddRow(card, Localization.T("settings.config_dir"), AppPaths.ConfigDir, ref y);
            AddRow(card, Localization.T("settings.business_data"), Localization.T("settings.business_data_value"), ref y);
            AddRow(card, Localization.T("settings.auto_backup"), Localization.T("settings.auto_backup_value"), ref y);
            TrialStatus tr = TrialService.GetStatus();
            string licenseText = tr.Activated
                ? (tr.License.Expiry.HasValue ? Localization.Format("shell.auth_activated_until", tr.License.Expiry.Value.ToString("yyyy-MM-dd")) : Localization.T("shell.auth_activated_forever"))
                : (tr.TrialActive ? Localization.Format("shell.auth_trial_until", tr.LastTrialDay.ToString("yyyy-MM-dd"), tr.DaysLeft) : Localization.T("shell.auth_trial_ended"));
            AddRow(card, Localization.T("settings.license_status"), licenseText, ref y);
            AddRow(card, Localization.T("settings.trial_start"), Localization.Format("settings.trial_start_value", tr.TrialStart.ToString("yyyy-MM-dd")), ref y);
            AddRow(card, Localization.T("settings.license_method"), Localization.T("settings.license_method_value"), ref y);

            Label langLabel = new Label();
            langLabel.Text = Localization.T("settings.language");
            langLabel.ForeColor = ManagerTheme.TextMuted;
            langLabel.AutoSize = true;
            langLabel.Location = new Point(22, 374);
            this.Controls.Add(langLabel);
            _cmbLanguage = new ComboBox();
            _cmbLanguage.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbLanguage.Location = new Point(130, 369);
            _cmbLanguage.Size = new Size(150, 27);
            _cmbLanguage.Items.Add("简体中文");
            _cmbLanguage.Items.Add("English");
            _cmbLanguage.SelectedIndex = Localization.IsEnglish ? 1 : 0;
            _cmbLanguage.SelectedIndexChanged += new EventHandler(OnLanguageChanged);
            this.Controls.Add(_cmbLanguage);
            Label langHint = new Label();
            langHint.Text = Localization.T("settings.language_hint");
            langHint.ForeColor = ManagerTheme.TextMuted;
            langHint.Font = ManagerTheme.FontSmall;
            langHint.AutoSize = false;
            langHint.Location = new Point(296, 369);
            langHint.Size = new Size(284, 36);
            this.Controls.Add(langHint);

            int buttonY = 430;
            int buttonX = 20;
            Button activate = ManagerTheme.MakeButton(Localization.T("settings.btn_activate"), true);
            activate.Location = new Point(buttonX, buttonY);
            activate.Size = new Size(Math.Max(110, TextRenderer.MeasureText(activate.Text, activate.Font).Width + 24), 34);
            activate.Click += delegate { _host.OpenActivation(); };
            this.Controls.Add(activate);
            buttonX += activate.Width + 8;
            Button openConfig = ManagerTheme.MakeButton(Localization.T("settings.btn_open_config"), false);
            openConfig.Location = new Point(buttonX, buttonY);
            openConfig.Size = new Size(Math.Max(122, TextRenderer.MeasureText(openConfig.Text, openConfig.Font).Width + 24), 34);
            openConfig.Click += delegate { try { Process.Start("explorer.exe", AppPaths.ConfigDir); } catch (Exception ex) { Localization.ShowMessageBox(this, ex.Message); } };
            this.Controls.Add(openConfig);
            buttonX += openConfig.Width + 8;
            Button backup = ManagerTheme.MakeButton(Localization.T("settings.btn_backup"), false);
            backup.Location = new Point(buttonX, buttonY);
            backup.Size = new Size(Math.Max(142, TextRenderer.MeasureText(backup.Text, backup.Font).Width + 24), 34);
            backup.Click += delegate { this.Close(); _host.Navigate("backup"); };
            this.Controls.Add(backup);
            Button close = ManagerTheme.MakeButton(Localization.T("settings.btn_close"), false);
            close.Location = new Point(480, buttonY);
            close.Size = new Size(100, 34);
            close.DialogResult = DialogResult.Cancel;
            this.Controls.Add(close);
            this.CancelButton = close;
            Label note = new Label();
            note.Text = Localization.T("settings.note");
            note.ForeColor = ManagerTheme.TextMuted;
            note.Font = ManagerTheme.FontSmall;
            note.AutoSize = false;
            note.Location = new Point(22, 480);
            note.Size = new Size(556, 70);
            this.Controls.Add(note);
        }

        private void OnLanguageChanged(object sender, EventArgs e)
        {
            if (_cmbLanguage == null) return;
            string language = _cmbLanguage.SelectedIndex == 1 ? Localization.English : Localization.Chinese;
            if (Localization.Normalize(ManagerStore.Data.Options.Language) == language) return;
            ManagerStore.Data.Options.Language = language;
            try { ManagerStore.Save(); }
            catch (Exception ex)
            {
                Localization.ShowMessageBox(this, ex.Message, Localization.T("settings.language_title"),
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            Localization.ShowMessageBox(this, Localization.T("settings.language_changed"), Localization.T("settings.language_title"),
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void AddRow(Panel parent, string label, string value, ref int y)
        {
            Label l = new Label();
            l.Text = label;
            l.ForeColor = ManagerTheme.TextMuted;
            l.AutoSize = true;
            l.Location = new Point(18, y);
            parent.Controls.Add(l);
            Label v = new Label();
            v.Text = value;
            v.ForeColor = ManagerTheme.TextPrimary;
            v.AutoSize = false;
            v.AutoEllipsis = true;
            v.Location = new Point(120, y);
            v.Size = new Size(420, 21);
            parent.Controls.Add(v);
            y += 32;
        }
    }
}
