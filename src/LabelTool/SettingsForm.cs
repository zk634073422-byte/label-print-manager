using System;
using System.Drawing;
using System.Windows.Forms;

namespace LabelTool
{
    public class SettingsForm : Form
    {
        private RadioButton _rbSingle;
        private RadioButton _rbMulti;
        private RadioButton _rbPopupNone;
        private RadioButton _rbPopupConfirm;
        private RadioButton _rbPopupAll;
        private CheckBox _chkShowDefaultCopies;

        public bool MultiSelect { get; private set; }
        public int PopupIndex { get; private set; }
        public bool ShowDefaultCopiesSetting { get; private set; }

        public SettingsForm(bool multiSelect, int popupIndex, bool showDefaultCopies)
        {
            this.Text = "设置";
            this.ClientSize = new Size(480, 470);
            this.StartPosition = FormStartPosition.CenterParent;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MinimizeBox = false;
            this.MaximizeBox = false;
            this.ShowInTaskbar = false;
            this.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular, GraphicsUnit.Point);
            this.BackColor = Color.FromArgb(244, 246, 249);
            try { this.Icon = AppIcon.Get(); } catch { }

            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 3;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 76F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 58F));
            root.Margin = new Padding(0);
            root.Padding = new Padding(0);
            root.BackColor = Color.FromArgb(244, 246, 249);
            this.Controls.Add(root);

            Panel header = new Panel();
            header.Dock = DockStyle.Fill;
            header.BackColor = Color.White;
            root.Controls.Add(header, 0, 0);
            Label title = new Label();
            title.Text = "打印设置";
            title.Font = new Font("Microsoft YaHei UI", 13F, FontStyle.Bold, GraphicsUnit.Point);
            title.ForeColor = Color.FromArgb(36, 43, 53);
            title.AutoSize = true;
            title.Location = new Point(18, 10);
            header.Controls.Add(title);
            Label subtitle = new Label();
            subtitle.Text = "设置会保存，下次打开程序时继续生效。";
            subtitle.ForeColor = Color.FromArgb(105, 114, 126);
            subtitle.AutoSize = true;
            subtitle.Location = new Point(19, 41);
            header.Controls.Add(subtitle);

            Panel content = new Panel();
            content.Dock = DockStyle.Fill;
            content.BackColor = Color.FromArgb(244, 246, 249);
            content.Padding = new Padding(14, 12, 14, 8);
            root.Controls.Add(content, 0, 1);
            Panel card = new Panel();
            card.Dock = DockStyle.Fill;
            card.BackColor = Color.White;
            card.BorderStyle = BorderStyle.FixedSingle;
            content.Controls.Add(card);

            Label section1 = new Label();
            section1.Text = "勾选模式";
            section1.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold, GraphicsUnit.Point);
            section1.ForeColor = Color.FromArgb(40, 47, 57);
            section1.AutoSize = true;
            section1.Location = new Point(20, 14);
            card.Controls.Add(section1);

            Label hint1 = new Label();
            hint1.Text = "单选最多保留 1 行；多选可同时勾选多行，打印成功后自动清空。";
            hint1.Font = new Font("Microsoft YaHei UI", 8.5F, FontStyle.Regular, GraphicsUnit.Point);
            hint1.ForeColor = Color.FromArgb(110, 118, 128);
            hint1.AutoSize = true;
            hint1.Location = new Point(20, 40);
            card.Controls.Add(hint1);

            Panel modePanel = new Panel();
            modePanel.BackColor = Color.White;
            modePanel.Location = new Point(14, 64);
            modePanel.Size = new Size(400, 30);
            card.Controls.Add(modePanel);

            _rbSingle = new RadioButton();
            _rbSingle.Text = "单选";
            _rbSingle.AutoSize = true;
            _rbSingle.Location = new Point(6, 0);
            modePanel.Controls.Add(_rbSingle);

            _rbMulti = new RadioButton();
            _rbMulti.Text = "多选";
            _rbMulti.AutoSize = true;
            _rbMulti.Location = new Point(96, 0);
            modePanel.Controls.Add(_rbMulti);
            _rbMulti.Checked = multiSelect;
            _rbSingle.Checked = !multiSelect;

            Label section2 = new Label();
            section2.Text = "弹窗设置";
            section2.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold, GraphicsUnit.Point);
            section2.ForeColor = Color.FromArgb(40, 47, 57);
            section2.AutoSize = true;
            section2.Location = new Point(20, 112);
            card.Controls.Add(section2);

            Label hint2 = new Label();
            hint2.Text = "只影响打印流程，不影响预览和勾选。";
            hint2.Font = new Font("Microsoft YaHei UI", 8.5F, FontStyle.Regular, GraphicsUnit.Point);
            hint2.ForeColor = Color.FromArgb(110, 118, 128);
            hint2.AutoSize = true;
            hint2.Location = new Point(20, 138);
            card.Controls.Add(hint2);

            Panel popupPanel = new Panel();
            popupPanel.BackColor = Color.White;
            popupPanel.Location = new Point(14, 162);
            popupPanel.Size = new Size(410, 30);
            card.Controls.Add(popupPanel);

            _rbPopupNone = new RadioButton();
            _rbPopupNone.Text = "无弹窗";
            _rbPopupNone.AutoSize = true;
            _rbPopupNone.Location = new Point(6, 0);
            popupPanel.Controls.Add(_rbPopupNone);

            _rbPopupConfirm = new RadioButton();
            _rbPopupConfirm.Text = "确认打印";
            _rbPopupConfirm.AutoSize = true;
            _rbPopupConfirm.Location = new Point(106, 0);
            popupPanel.Controls.Add(_rbPopupConfirm);

            _rbPopupAll = new RadioButton();
            _rbPopupAll.Text = "全部弹窗";
            _rbPopupAll.AutoSize = true;
            _rbPopupAll.Location = new Point(221, 0);
            popupPanel.Controls.Add(_rbPopupAll);
            _rbPopupNone.Checked = popupIndex == 0;
            _rbPopupConfirm.Checked = popupIndex == 1;
            _rbPopupAll.Checked = popupIndex == 2 || (popupIndex != 0 && popupIndex != 1);

            Label section3 = new Label();
            section3.Text = "主界面显示";
            section3.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold, GraphicsUnit.Point);
            section3.ForeColor = Color.FromArgb(40, 47, 57);
            section3.AutoSize = true;
            section3.Location = new Point(20, 210);
            card.Controls.Add(section3);

            _chkShowDefaultCopies = new CheckBox();
            _chkShowDefaultCopies.Text = "显示默认打印份数设置";
            _chkShowDefaultCopies.AutoSize = true;
            _chkShowDefaultCopies.Location = new Point(20, 237);
            _chkShowDefaultCopies.Checked = showDefaultCopies;
            card.Controls.Add(_chkShowDefaultCopies);

            Label hint3 = new Label();
            hint3.Text = "关闭后，主界面不显示默认打印份数及启停按钮。";
            hint3.Font = new Font("Microsoft YaHei UI", 8.5F, FontStyle.Regular, GraphicsUnit.Point);
            hint3.ForeColor = Color.FromArgb(110, 118, 128);
            hint3.AutoSize = true;
            hint3.Location = new Point(20, 266);
            card.Controls.Add(hint3);

            TableLayoutPanel footer = new TableLayoutPanel();
            footer.Dock = DockStyle.Fill;
            footer.ColumnCount = 3;
            footer.RowCount = 1;
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 92F));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 92F));
            footer.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            footer.Margin = new Padding(0);
            footer.Padding = new Padding(0, 10, 12, 10);
            footer.BackColor = Color.White;
            root.Controls.Add(footer, 0, 2);

            Button cancel = MakeButton("取消");
            cancel.Dock = DockStyle.Fill;
            cancel.Margin = new Padding(0, 0, 8, 0);
            cancel.Click += delegate
            {
                this.DialogResult = DialogResult.Cancel;
                this.Close();
            };
            footer.Controls.Add(cancel, 1, 0);

            Button save = MakeButton("保存");
            save.Dock = DockStyle.Fill;
            save.Margin = new Padding(0);
            save.BackColor = Color.FromArgb(0, 112, 204);
            save.ForeColor = Color.White;
            save.FlatAppearance.BorderSize = 0;
            save.Click += delegate
            {
                this.MultiSelect = _rbMulti.Checked;
                this.PopupIndex = _rbPopupNone.Checked ? 0 : (_rbPopupConfirm.Checked ? 1 : 2);
                this.ShowDefaultCopiesSetting = _chkShowDefaultCopies.Checked;
                this.DialogResult = DialogResult.OK;
                this.Close();
            };
            footer.Controls.Add(save, 2, 0);

            this.AcceptButton = save;
            this.CancelButton = cancel;
        }

        private static Button MakeButton(string text)
        {
            Button b = new Button();
            b.Text = text;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderColor = Color.FromArgb(206, 214, 224);
            b.BackColor = Color.White;
            b.ForeColor = Color.FromArgb(42, 49, 59);
            b.UseVisualStyleBackColor = false;
            b.Cursor = Cursors.Hand;
            return b;
        }
    }
}
