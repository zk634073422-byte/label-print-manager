using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Windows.Forms;

namespace LabelTool
{
    public class BackupPage : ManagerPageBase
    {
        private Label _lblInfo;
        private Label _lblResult;
        private Label _lblLastBackup;
        private ListView _list;

        public BackupPage(ManagerShellForm host) : base(host)
        {
            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 4;
            root.BackColor = ManagerTheme.PageBackground;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 64F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 112F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 128F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            this.Controls.Add(root);

            Panel header = new Panel();
            header.Dock = DockStyle.Fill;
            header.BackColor = ManagerTheme.PageBackground;
            Label title = ManagerTheme.MakeLabel("配置备份 / 恢复", ManagerTheme.FontTitle, ManagerTheme.TextPrimary);
            title.Location = new Point(2, 2);
            header.Controls.Add(title);
            Label sub = ManagerTheme.MakeLabel("配置由软件自动创建和维护；保存时自动保留上一版。导出文件不包含 Excel、BarTender 模板、授权文件和试用记录。", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            sub.Location = new Point(4, 40);
            header.Controls.Add(sub);
            root.Controls.Add(header, 0, 0);

            RoundedPanel info = new RoundedPanel();
            info.Dock = DockStyle.Fill;
            info.Margin = new Padding(0, 0, 0, 12);
            info.FillColor = Color.White;
            info.BorderColor = ManagerTheme.Border;
            root.Controls.Add(info, 0, 1);
            Label it = ManagerTheme.MakeLabel("配置位置", ManagerTheme.FontSection, ManagerTheme.TextPrimary);
            it.Location = new Point(18, 12);
            info.Controls.Add(it);
            _lblInfo = new Label();
            _lblInfo.AutoSize = false;
            _lblInfo.AutoEllipsis = true;
            _lblInfo.Location = new Point(20, 44);
            _lblInfo.Size = new Size(860, 22);
            _lblInfo.ForeColor = ManagerTheme.TextPrimary;
            _lblInfo.Text = AppPaths.ConfigDir;
            info.Controls.Add(_lblInfo);
            _lblLastBackup = new Label();
            _lblLastBackup.AutoSize = false;
            _lblLastBackup.AutoEllipsis = true;
            _lblLastBackup.Location = new Point(20, 72);
            _lblLastBackup.Size = new Size(1000, 20);
            _lblLastBackup.ForeColor = ManagerTheme.TextMuted;
            _lblLastBackup.Font = ManagerTheme.FontSmall;
            info.Controls.Add(_lblLastBackup);
            info.Resize += delegate
            {
                _lblInfo.Width = Math.Max(200, info.ClientSize.Width - 40);
                _lblLastBackup.Width = Math.Max(200, info.ClientSize.Width - 40);
            };

            RoundedPanel actions = new RoundedPanel();
            actions.Dock = DockStyle.Fill;
            actions.Margin = new Padding(0, 0, 0, 12);
            actions.FillColor = Color.White;
            actions.BorderColor = ManagerTheme.Border;
            root.Controls.Add(actions, 0, 2);
            Label at = ManagerTheme.MakeLabel("配置导出与恢复", ManagerTheme.FontSection, ManagerTheme.TextPrimary);
            at.Location = new Point(18, 12);
            actions.Controls.Add(at);
            Button exp = ManagerTheme.MakeButton("导出配置备份…", true);
            exp.Location = new Point(20, 48);
            exp.Size = new Size(156, 38);
            exp.Click += delegate { ExportBackup(); };
            actions.Controls.Add(exp);
            Button imp = ManagerTheme.MakeButton("导入配置备份…", false);
            imp.Location = new Point(188, 48);
            imp.Size = new Size(156, 38);
            imp.Click += delegate { ImportBackup(); };
            actions.Controls.Add(imp);
            Button open = ManagerTheme.MakeButton("打开配置目录", false);
            open.Location = new Point(356, 48);
            open.Size = new Size(122, 38);
            open.Click += delegate { try { System.Diagnostics.Process.Start("explorer.exe", AppPaths.ConfigDir); } catch (Exception ex) { Localization.ShowMessageBox(this, ex.Message); } };
            actions.Controls.Add(open);
            _lblResult = ManagerTheme.MakeLabel("", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblResult.Location = new Point(494, 60);
            _lblResult.AutoSize = false;
            _lblResult.AutoEllipsis = true;
            _lblResult.Size = new Size(680, 22);
            actions.Controls.Add(_lblResult);
            actions.Resize += delegate { _lblResult.Width = Math.Max(100, actions.ClientSize.Width - 512); };

            Panel history = new Panel();
            history.Dock = DockStyle.Fill;
            history.BackColor = ManagerTheme.PageBackground;
            Label ht = ManagerTheme.MakeLabel("自动备份", ManagerTheme.FontSection, ManagerTheme.TextPrimary);
            ht.Location = new Point(2, 4);
            history.Controls.Add(ht);
            _list = new ListView();
            _list.Dock = DockStyle.Fill;
            _list.View = View.Details;
            _list.FullRowSelect = true;
            _list.HideSelection = false;
            _list.GridLines = false;
            _list.BorderStyle = BorderStyle.FixedSingle;
            _list.BackColor = Color.White;
            _list.Font = ManagerTheme.FontNormal;
            _list.Columns.Add("说明", 230);
            _list.Columns.Add("备份文件", 270);
            _list.Columns.Add("类型", 70);
            _list.Columns.Add("修改时间", 150);
            _list.Columns.Add("大小", 90);
            _list.Padding = new Padding(0, 30, 0, 0);
            // leave a little gap for the section heading above the list
            Panel listHost = new Panel();
            listHost.Dock = DockStyle.Fill;
            listHost.Padding = new Padding(0, 34, 0, 0);
            listHost.BackColor = ManagerTheme.PageBackground;
            listHost.Controls.Add(_list);
            history.Controls.Add(listHost);
            root.Controls.Add(history, 0, 3);
            this.Load += delegate { RefreshPage(); };
        }

        public override void RefreshPage()
        {
            if (_list == null) return;
            int customers = ManagerStore.Data.Customers.Count;
            int schemes = ManagerStore.Data.Schemes.Count;
            _lblInfo.Text = AppPaths.ConfigDir + "    ·    " + customers + " 个客户 / " + schemes + " 个方案";
            _list.Items.Clear();
            try
            {
                if (Directory.Exists(ManagerStore.BackupsDir))
                {
                    FileInfo[] files = new DirectoryInfo(ManagerStore.BackupsDir).GetFiles();
                    Array.Sort(files, delegate(FileInfo a, FileInfo b) { return b.LastWriteTime.CompareTo(a.LastWriteTime); });
                    for (int i = 0; i < files.Length && i < ManagerStore.MaxAutoBackups; i++)
                    {
                        ListViewItem li = new ListViewItem(FriendlyBackupName(files[i].Name));
                        li.SubItems.Add(files[i].Name);
                        li.SubItems.Add(files[i].Extension.TrimStart('.').ToUpperInvariant());
                        li.SubItems.Add(files[i].LastWriteTime.ToString("yyyy-MM-dd HH:mm:ss"));
                        li.SubItems.Add(FormatSize(files[i].Length));
                        _list.Items.Add(li);
                    }
                }
            }
            catch { }
            _lblLastBackup.Text = "保存配置时自动保留上一版；自动备份最多保留 " + ManagerStore.MaxAutoBackups + " 个，当前 " + _list.Items.Count + " 个，超出后自动删除最旧的。";
        }

        private static string FormatSize(long bytes)
        {
            if (bytes < 1024) return bytes + " B";
            if (bytes < 1024 * 1024) return (bytes / 1024.0).ToString("0.0") + " KB";
            return (bytes / 1024.0 / 1024.0).ToString("0.0") + " MB";
        }

        private static string FriendlyBackupName(string fileName)
        {
            if (string.Equals(fileName, "manager_previous.xml", StringComparison.OrdinalIgnoreCase))
                return "主配置 · 上一版";
            if (!fileName.StartsWith("scheme_", StringComparison.OrdinalIgnoreCase) ||
                !fileName.EndsWith("_previous.xml", StringComparison.OrdinalIgnoreCase))
                return "自动备份";
            int len = fileName.Length - "scheme_".Length - "_previous.xml".Length;
            if (len <= 0) return "方案 · 上一版";
            string id = fileName.Substring("scheme_".Length, len);
            SchemeRecord s = ManagerStore.Data == null ? null : ManagerStore.Data.FindScheme(id);
            return s == null ? "已删除方案 · 上一版" : "方案：" + s.Name + " · 上一版";
        }

        private void ExportBackup()
        {
            using (SaveFileDialog d = new SaveFileDialog())
            {
                d.Title = "导出配置备份";
                d.Filter = "配置备份 (*.zip)|*.zip";
                d.FileName = "标签打印管理系统_配置备份_" + DateTime.Now.ToString("yyyyMMdd_HHmm") + ".zip";
                if (d.ShowDialog(this) != DialogResult.OK) return;
                string stage = Path.Combine(AppPaths.TmpDir, "backup_" + Guid.NewGuid().ToString("N"));
                this.Cursor = Cursors.WaitCursor;
                try
                {
                    Directory.CreateDirectory(stage);
                    if (File.Exists(ManagerStore.DataFile)) File.Copy(ManagerStore.DataFile, Path.Combine(stage, "manager.xml"), true);
                    string freePrintSettings = Path.Combine(AppPaths.ConfigDir, "free_print.xml");
                    if (File.Exists(freePrintSettings)) File.Copy(freePrintSettings, Path.Combine(stage, "free_print.xml"), true);
                    if (Directory.Exists(ManagerStore.SchemesDir))
                    {
                        Directory.CreateDirectory(Path.Combine(stage, "Schemes"));
                        foreach (string f in Directory.GetFiles(ManagerStore.SchemesDir))
                            File.Copy(f, Path.Combine(stage, "Schemes", Path.GetFileName(f)), true);
                    }
                    if (File.Exists(d.FileName)) File.Delete(d.FileName);
                    ZipFile.CreateFromDirectory(stage, d.FileName, CompressionLevel.Optimal, false);
                    _lblResult.Text = "已导出配置备份：" + d.FileName;
                    _lblResult.ForeColor = ManagerTheme.Success;
                    Host.SetOperation("已导出配置备份。");
                }
                catch (Exception ex)
                {
                    _lblResult.Text = "导出失败：" + ex.Message;
                    _lblResult.ForeColor = ManagerTheme.Danger;
                    Localization.ShowMessageBox(this, "导出配置备份失败：" + ex.Message, "导出", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    this.Cursor = Cursors.Default;
                    try { if (Directory.Exists(stage)) Directory.Delete(stage, true); } catch { }
                }
            }
        }

        private void ImportBackup()
        {
            using (OpenFileDialog d = new OpenFileDialog())
            {
                d.Title = "选择配置备份";
                d.Filter = "配置备份 (*.zip)|*.zip|所有文件 (*.*)|*.*";
                if (d.ShowDialog(this) != DialogResult.OK) return;
                DialogResult r = Localization.ShowMessageBox(this,
                    "导入将替换当前的客户、模板方案和打印设置配置。\r\n不会删除或修改 Excel、模板等业务文件。\r\n\r\n当前配置会先自动备份。确定继续吗？",
                    "导入配置", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (r != DialogResult.Yes) return;
                string stage = Path.Combine(AppPaths.TmpDir, "import_" + Guid.NewGuid().ToString("N"));
                this.Cursor = Cursors.WaitCursor;
                try
                {
                    ZipFile.ExtractToDirectory(d.FileName, stage);
                    string importedData = Path.Combine(stage, "manager.xml");
                    if (!File.Exists(importedData)) throw new Exception("压缩包中缺少 manager.xml，不是有效的配置备份。");
                    Directory.CreateDirectory(ManagerStore.BackupsDir);
                    string pre = Path.Combine(ManagerStore.BackupsDir, "pre_import_" + DateTime.Now.ToString("yyyyMMdd_HHmmss"));
                    Directory.CreateDirectory(pre);
                    if (File.Exists(ManagerStore.DataFile)) File.Copy(ManagerStore.DataFile, Path.Combine(pre, "manager.xml"), true);
                    string currentFreeSettings = Path.Combine(AppPaths.ConfigDir, "free_print.xml");
                    if (File.Exists(currentFreeSettings)) File.Copy(currentFreeSettings, Path.Combine(pre, "free_print.xml"), true);
                    if (Directory.Exists(ManagerStore.SchemesDir)) CopyDirectory(ManagerStore.SchemesDir, Path.Combine(pre, "Schemes"), true);
                    File.Copy(importedData, ManagerStore.DataFile, true);
                    string importedFreeSettings = Path.Combine(stage, "free_print.xml");
                    if (File.Exists(importedFreeSettings))
                        File.Copy(importedFreeSettings, Path.Combine(AppPaths.ConfigDir, "free_print.xml"), true);
                    if (Directory.Exists(ManagerStore.SchemesDir)) Directory.Delete(ManagerStore.SchemesDir, true);
                    Directory.CreateDirectory(ManagerStore.SchemesDir);
                    string importedSchemes = Path.Combine(stage, "Schemes");
                    if (Directory.Exists(importedSchemes)) CopyDirectory(importedSchemes, ManagerStore.SchemesDir, false);
                    ManagerStore.Reload();
                    Host.RefreshQuickCustomers();
                    Host.RefreshSystemStatus();
                    Host.RefreshTrialStatus();
                    _lblResult.Text = "已导入配置备份；导入前配置已保留在 " + pre;
                    _lblResult.ForeColor = ManagerTheme.Success;
                    Host.SetOperation("已导入配置备份。");
                    RefreshPage();
                }
                catch (Exception ex)
                {
                    _lblResult.Text = "导入失败：" + ex.Message;
                    _lblResult.ForeColor = ManagerTheme.Danger;
                    Localization.ShowMessageBox(this, "导入配置备份失败：" + ex.Message, "导入", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    this.Cursor = Cursors.Default;
                    try { if (Directory.Exists(stage)) Directory.Delete(stage, true); } catch { }
                }
            }
        }

        private static void CopyDirectory(string from, string to, bool overwrite)
        {
            Directory.CreateDirectory(to);
            foreach (string f in Directory.GetFiles(from))
                File.Copy(f, Path.Combine(to, Path.GetFileName(f)), overwrite);
            foreach (string d in Directory.GetDirectories(from))
                CopyDirectory(d, Path.Combine(to, Path.GetFileName(d)), overwrite);
        }
    }
}
