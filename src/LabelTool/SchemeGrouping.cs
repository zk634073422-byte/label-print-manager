using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace LabelTool
{
    public class GroupFilterOption
    {
        public string Label = "";
        public string Value = "";
        public GroupFilterOption(string label, string value) { Label = label; Value = value; }
        public override string ToString() { return Label; }
    }

    /// <summary>
    /// Per-customer scheme groups.  A group name is free text and is also
    /// stored on CustomerRecord.Groups so an empty group survives until a
    /// scheme is assigned to it.  SchemeRecord.Group stores the assignment.
    /// </summary>
    public static class SchemeGrouping
    {
        public const string AllGroups = "\u0001ALL";

        public static string Normalize(string value)
        {
            return (value ?? "").Trim();
        }

        public static bool Same(string a, string b)
        {
            return string.Equals(Normalize(a), Normalize(b), StringComparison.OrdinalIgnoreCase);
        }

        public static List<string> GetGroups(CustomerRecord customer)
        {
            List<string> list = new List<string>();
            if (customer == null) return list;
            if (customer.Groups != null)
            {
                foreach (string g in customer.Groups)
                {
                    string name = Normalize(g);
                    if (name.Length > 0 && !Contains(list, name)) list.Add(name);
                }
            }
            if (ManagerStore.Data != null)
            {
                foreach (SchemeRecord s in ManagerStore.Data.SchemesFor(customer.Id))
                {
                    string name = Normalize(s.Group);
                    if (name.Length > 0 && !Contains(list, name)) list.Add(name);
                }
            }
            return list;
        }

        public static bool Contains(List<string> groups, string name)
        {
            if (groups == null) return false;
            foreach (string g in groups) if (Same(g, name)) return true;
            return false;
        }

        public static void EnsureGroupsRegistered(CustomerRecord customer)
        {
            if (customer == null) return;
            if (customer.Groups == null) customer.Groups = new List<string>();
            foreach (string g in GetGroups(customer))
            {
                if (!Contains(customer.Groups, g)) customer.Groups.Add(g);
            }
        }

        public static string Register(CustomerRecord customer, string rawName)
        {
            string name = Normalize(rawName);
            if (customer == null || name.Length == 0) return name;
            if (customer.Groups == null) customer.Groups = new List<string>();
            foreach (string g in customer.Groups)
                if (Same(g, name)) return g;
            foreach (string g in GetGroups(customer))
                if (Same(g, name)) { if (!Contains(customer.Groups, g)) customer.Groups.Add(g); return g; }
            customer.Groups.Add(name);
            return name;
        }

        public static void Rename(CustomerRecord customer, string oldName, string newName)
        {
            if (customer == null) return;
            oldName = Normalize(oldName);
            newName = Normalize(newName);
            if (oldName.Length == 0 || newName.Length == 0) return;
            if (customer.Groups == null) customer.Groups = new List<string>();
            for (int i = 0; i < customer.Groups.Count; i++)
                if (Same(customer.Groups[i], oldName)) customer.Groups[i] = newName;
            if (!Contains(customer.Groups, newName)) customer.Groups.Add(newName);
            // Remove duplicate spellings left by a rename.
            for (int i = customer.Groups.Count - 1; i >= 0; i--)
            {
                if (!Same(customer.Groups[i], newName)) continue;
                bool seen = false;
                for (int j = 0; j < i; j++) if (Same(customer.Groups[j], newName)) { seen = true; break; }
                if (seen) customer.Groups.RemoveAt(i);
            }
            if (ManagerStore.Data == null) return;
            foreach (SchemeRecord s in ManagerStore.Data.SchemesFor(customer.Id))
                if (Same(s.Group, oldName)) s.Group = newName;
        }

        public static void Delete(CustomerRecord customer, string name)
        {
            if (customer == null) return;
            name = Normalize(name);
            if (customer.Groups != null) customer.Groups.RemoveAll(delegate(string g) { return Same(g, name); });
            if (ManagerStore.Data == null) return;
            foreach (SchemeRecord s in ManagerStore.Data.SchemesFor(customer.Id))
                if (Same(s.Group, name)) s.Group = "";
        }

        public static int CountInGroup(CustomerRecord customer, string name)
        {
            if (customer == null || ManagerStore.Data == null) return 0;
            int n = 0;
            foreach (SchemeRecord s in ManagerStore.Data.SchemesFor(customer.Id))
                if (Same(s.Group, name)) n++;
            return n;
        }
    }

    /// <summary>Compact group selector for the manager's card areas.</summary>
    public class SchemeGroupFilter : FlowLayoutPanel
    {
        private readonly ComboBox _combo;
        private readonly Button _manage;
        private bool _loading;

        public event EventHandler FilterChanged;
        public event EventHandler ManageRequested;

        public string SelectedValue
        {
            get
            {
                GroupFilterOption opt = _combo.SelectedItem as GroupFilterOption;
                return opt == null ? SchemeGrouping.AllGroups : opt.Value;
            }
        }

        public bool IsAll { get { return SelectedValue == SchemeGrouping.AllGroups; } }

        public SchemeGroupFilter()
        {
            this.BackColor = Color.Transparent;
            this.WrapContents = false;
            this.AutoScroll = false;
            this.AutoSize = false;
            this.Height = 34;
            this.Margin = new Padding(0);
            this.Padding = new Padding(0);
            Label lbl = ManagerTheme.MakeLabel("分组", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            lbl.Margin = new Padding(0, 9, 4, 0);
            this.Controls.Add(lbl);
            _combo = new ComboBox();
            _combo.DropDownStyle = ComboBoxStyle.DropDownList;
            _combo.Font = ManagerTheme.FontNormal;
            _combo.Width = 130;
            _combo.Margin = new Padding(0, 4, 6, 0);
            _combo.SelectedIndexChanged += delegate
            {
                if (_loading) return;
                EventHandler h = FilterChanged;
                if (h != null) h(this, EventArgs.Empty);
            };
            this.Controls.Add(_combo);
            _manage = ManagerTheme.MakeButton("管理/新增分组", false);
            _manage.Size = new Size(108, 28);
            _manage.Font = new Font("Microsoft YaHei UI", 8.25F, FontStyle.Regular, GraphicsUnit.Point);
            _manage.Margin = new Padding(0, 3, 4, 0);
            _manage.Click += delegate
            {
                EventHandler h = ManageRequested;
                if (h != null) h(this, EventArgs.Empty);
            };
            this.Controls.Add(_manage);
        }

        public void Reload(CustomerRecord customer)
        {
            List<string> groups = SchemeGrouping.GetGroups(customer);
            if (OptionsMatch(groups)) return;
            ReloadOptions(groups);
        }

        public void ReloadForCommonTags()
        {
            List<string> groups = CommonTagGrouping.GetGroups();
            if (OptionsMatch(groups)) return;
            ReloadOptions(groups);
        }

        private bool OptionsMatch(List<string> groups)
        {
            if (_combo.Items.Count != groups.Count + 2) return false;
            for (int i = 2; i < _combo.Items.Count; i++)
            {
                GroupFilterOption opt = _combo.Items[i] as GroupFilterOption;
                if (opt == null || opt.Value != groups[i - 2]) return false;
            }
            return true;
        }

        private void ReloadOptions(List<string> groups)
        {
            string previous = SelectedValue;
            _loading = true;
            try
            {
                _combo.Items.Clear();
                _combo.Items.Add(new GroupFilterOption(Localization.Translate("全部分组"), SchemeGrouping.AllGroups));
                _combo.Items.Add(new GroupFilterOption(Localization.Translate("未分组"), ""));
                foreach (string g in groups)
                    _combo.Items.Add(new GroupFilterOption(g, g));
                int selected = 0;
                for (int i = 0; i < _combo.Items.Count; i++)
                {
                    GroupFilterOption opt = _combo.Items[i] as GroupFilterOption;
                    if (opt != null && opt.Value == previous) { selected = i; break; }
                }
                _combo.SelectedIndex = selected;
            }
            finally { _loading = false; }
        }

        public void RefreshGroups(CustomerRecord customer)
        {
            Reload(customer);
        }
    }

    /// <summary>Add, rename and delete the custom groups of one customer.</summary>
    public class SchemeGroupManagerForm : Form
    {
        private readonly CustomerRecord _customer;
        private ListBox _list;
        private TextBox _txt;

        public SchemeGroupManagerForm(CustomerRecord customer)
        {
            _customer = customer;
            this.Text = "分组管理";
            this.ClientSize = new Size(510, 414);
            this.StartPosition = FormStartPosition.CenterParent;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MinimizeBox = false;
            this.MaximizeBox = false;
            this.ShowInTaskbar = false;
            this.Font = ManagerTheme.FontNormal;
            this.BackColor = Color.White;
            try { this.Icon = AppIcon.Get(); } catch { }
            BuildUi();
            ReloadList(null);
        }

        private void BuildUi()
        {
            Label hint = ManagerTheme.MakeLabel(
                "分组名称可以自定义，例如：成品、配件。\r\n" +
                "重命名或删除分组会应用到当前客户的所有标签方案；删除分组后方案变为“未分组”。",
                ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            hint.AutoSize = false;
            hint.Location = new Point(16, 12);
            hint.Size = new Size(478, 40);
            this.Controls.Add(hint);
            _list = new ListBox();
            _list.IntegralHeight = false;
            _list.Location = new Point(16, 58);
            _list.Size = new Size(478, 204);
            _list.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Regular, GraphicsUnit.Point);
            _list.SelectedIndexChanged += delegate
            {
                if (_list.SelectedItem != null) _txt.Text = Convert.ToString(_list.SelectedItem);
            };
            this.Controls.Add(_list);
            Label ln = ManagerTheme.MakeLabel("分组名称", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            ln.Location = new Point(16, 280);
            this.Controls.Add(ln);
            _txt = new TextBox();
            _txt.Location = new Point(92, 276);
            _txt.Size = new Size(246, 25);
            this.Controls.Add(_txt);
            Button add = ManagerTheme.MakeButton("新增", true);
            add.Size = new Size(96, 30);
            add.Location = new Point(356, 274);
            add.Click += delegate { AddGroup(); };
            this.Controls.Add(add);
            Button rename = ManagerTheme.MakeButton("重命名", false);
            rename.Size = new Size(90, 30);
            rename.Location = new Point(16, 324);
            rename.Click += delegate { RenameGroup(); };
            this.Controls.Add(rename);
            Button delete = ManagerTheme.MakeButton("删除分组", false);
            delete.Size = new Size(96, 30);
            delete.Location = new Point(112, 324);
            delete.ForeColor = ManagerTheme.Danger;
            delete.Click += delegate { DeleteGroup(); };
            this.Controls.Add(delete);
            Button up = ManagerTheme.MakeButton("↑ 上移", false);
            up.Size = new Size(64, 30);
            up.Location = new Point(214, 324);
            up.Click += delegate { MoveGroup(-1); };
            this.Controls.Add(up);
            Button down = ManagerTheme.MakeButton("↓ 下移", false);
            down.Size = new Size(64, 30);
            down.Location = new Point(284, 324);
            down.Click += delegate { MoveGroup(1); };
            this.Controls.Add(down);
            Button close = ManagerTheme.MakeButton("关闭", false);
            close.Size = new Size(96, 30);
            close.Location = new Point(398, 324);
            close.Click += delegate { this.Close(); };
            this.Controls.Add(close);
            this.CancelButton = close;
        }

        private void ReloadList(string select)
        {
            SchemeGrouping.EnsureGroupsRegistered(_customer);
            _list.Items.Clear();
            foreach (string g in SchemeGrouping.GetGroups(_customer)) _list.Items.Add(g);
            if (select != null)
            {
                for (int i = 0; i < _list.Items.Count; i++)
                    if (SchemeGrouping.Same(Convert.ToString(_list.Items[i]), select)) { _list.SelectedIndex = i; break; }
            }
            else if (_list.Items.Count > 0) _list.SelectedIndex = 0;
            else _txt.Text = "";
        }

        private bool CheckName(string name, string except)
        {
            if (name.Length == 0) { Localization.ShowMessageBox(this, "请输入分组名称。", "分组管理", MessageBoxButtons.OK, MessageBoxIcon.Information); return false; }
            List<string> groups = SchemeGrouping.GetGroups(_customer);
            foreach (string g in groups)
                if (SchemeGrouping.Same(g, name) && !SchemeGrouping.Same(g, except))
                {
                    Localization.ShowMessageBox(this, "分组名称“" + name + "”已经存在。", "分组管理", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return false;
                }
            return true;
        }

        private void AddGroup()
        {
            string name = SchemeGrouping.Normalize(_txt.Text);
            if (!CheckName(name, null)) return;
            string stored = SchemeGrouping.Register(_customer, name);
            try { ManagerStore.Save(); } catch (Exception ex) { Localization.ShowMessageBox(this, "保存分组失败：" + ex.Message, "分组管理", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            ReloadList(stored);
        }

        private void RenameGroup()
        {
            string oldName = _list.SelectedItem == null ? "" : Convert.ToString(_list.SelectedItem);
            if (oldName.Length == 0) { Localization.ShowMessageBox(this, "请先选择要重命名的分组。", "分组管理", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
            string name = SchemeGrouping.Normalize(_txt.Text);
            if (!CheckName(name, oldName)) return;
            if (SchemeGrouping.Same(oldName, name)) return;
            SchemeGrouping.Rename(_customer, oldName, name);
            try { ManagerStore.Save(); } catch (Exception ex) { Localization.ShowMessageBox(this, "保存分组失败：" + ex.Message, "分组管理", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            ReloadList(name);
        }

        private void DeleteGroup()
        {
            string name = _list.SelectedItem == null ? "" : Convert.ToString(_list.SelectedItem);
            if (name.Length == 0) { Localization.ShowMessageBox(this, "请先选择要删除的分组。", "分组管理", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
            int count = SchemeGrouping.CountInGroup(_customer, name);
            if (Localization.ShowMessageBox(this, "删除分组“" + name + "”后，" + count + " 个方案将变为“未分组”。\r\n不会删除方案、Excel 或模板。确定继续吗？",
                    "分组管理", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            SchemeGrouping.Delete(_customer, name);
            try { ManagerStore.Save(); } catch (Exception ex) { Localization.ShowMessageBox(this, "保存分组失败：" + ex.Message, "分组管理", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            ReloadList(null);
        }

        private void MoveGroup(int delta)
        {
            string selected = _list.SelectedItem == null ? "" : Convert.ToString(_list.SelectedItem);
            if (selected.Length == 0) { Localization.ShowMessageBox(this, "请先选择要调整顺序的分组。", "分组管理", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
            SchemeGrouping.EnsureGroupsRegistered(_customer);
            List<string> groups = SchemeGrouping.GetGroups(_customer);
            int index = -1;
            for (int i = 0; i < groups.Count; i++) if (SchemeGrouping.Same(groups[i], selected)) { index = i; break; }
            int next = index + delta;
            if (index < 0 || next < 0 || next >= groups.Count) return;
            string tmp = groups[index];
            groups[index] = groups[next];
            groups[next] = tmp;
            _customer.Groups = new List<string>(groups);
            try { ManagerStore.Save(); } catch (Exception ex) { Localization.ShowMessageBox(this, "保存分组顺序失败：" + ex.Message, "分组管理", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            ReloadList(selected);
        }
    }

    /// <summary>
    /// Favorite/common-tag groups are global (a favorite may belong to any
    /// customer).  They are deliberately separate from per-customer scheme
    /// groups so the same scheme can be "成品" for its customer and
    /// "高频配件" on the common-tags page.
    /// </summary>
    public static class CommonTagGrouping
    {
        public static List<string> GetGroups()
        {
            List<string> list = new List<string>();
            if (ManagerStore.Data == null) return list;
            if (ManagerStore.Data.CommonGroups != null)
                foreach (string g in ManagerStore.Data.CommonGroups)
                {
                    string name = SchemeGrouping.Normalize(g);
                    if (name.Length > 0 && !SchemeGrouping.Contains(list, name)) list.Add(name);
                }
            foreach (SchemeRecord s in ManagerStore.Data.Schemes)
            {
                string name = SchemeGrouping.Normalize(s.CommonGroup);
                if (name.Length > 0 && !SchemeGrouping.Contains(list, name)) list.Add(name);
            }
            return list;
        }

        public static string Register(string rawName)
        {
            if (ManagerStore.Data == null) return SchemeGrouping.Normalize(rawName);
            string name = SchemeGrouping.Normalize(rawName);
            if (name.Length == 0) return name;
            if (ManagerStore.Data.CommonGroups == null) ManagerStore.Data.CommonGroups = new List<string>();
            foreach (string g in GetGroups())
            {
                if (SchemeGrouping.Same(g, name))
                {
                    if (!SchemeGrouping.Contains(ManagerStore.Data.CommonGroups, g)) ManagerStore.Data.CommonGroups.Add(g);
                    return g;
                }
            }
            ManagerStore.Data.CommonGroups.Add(name);
            return name;
        }

        public static void Rename(string oldName, string newName)
        {
            if (ManagerStore.Data == null) return;
            oldName = SchemeGrouping.Normalize(oldName);
            newName = SchemeGrouping.Normalize(newName);
            if (oldName.Length == 0 || newName.Length == 0) return;
            if (ManagerStore.Data.CommonGroups == null) ManagerStore.Data.CommonGroups = new List<string>();
            for (int i = 0; i < ManagerStore.Data.CommonGroups.Count; i++)
                if (SchemeGrouping.Same(ManagerStore.Data.CommonGroups[i], oldName)) ManagerStore.Data.CommonGroups[i] = newName;
            if (!SchemeGrouping.Contains(ManagerStore.Data.CommonGroups, newName)) ManagerStore.Data.CommonGroups.Add(newName);
            for (int i = ManagerStore.Data.CommonGroups.Count - 1; i >= 0; i--)
            {
                if (!SchemeGrouping.Same(ManagerStore.Data.CommonGroups[i], newName)) continue;
                bool seen = false;
                for (int j = 0; j < i; j++) if (SchemeGrouping.Same(ManagerStore.Data.CommonGroups[j], newName)) { seen = true; break; }
                if (seen) ManagerStore.Data.CommonGroups.RemoveAt(i);
            }
            foreach (SchemeRecord s in ManagerStore.Data.Schemes)
                if (SchemeGrouping.Same(s.CommonGroup, oldName)) s.CommonGroup = newName;
        }

        public static void Delete(string name)
        {
            if (ManagerStore.Data == null) return;
            name = SchemeGrouping.Normalize(name);
            if (ManagerStore.Data.CommonGroups != null)
                ManagerStore.Data.CommonGroups.RemoveAll(delegate(string g) { return SchemeGrouping.Same(g, name); });
            foreach (SchemeRecord s in ManagerStore.Data.Schemes)
                if (SchemeGrouping.Same(s.CommonGroup, name)) s.CommonGroup = "";
        }

        public static int Count(string name)
        {
            int n = 0;
            if (ManagerStore.Data == null) return 0;
            foreach (SchemeRecord s in ManagerStore.Data.Schemes) if (SchemeGrouping.Same(s.CommonGroup, name)) n++;
            return n;
        }
    }

    /// <summary>Add, rename and delete common-tag groups.</summary>
    public class CommonTagGroupManagerForm : Form
    {
        private ListBox _list;
        private TextBox _txt;

        public CommonTagGroupManagerForm()
        {
            this.Text = "常用标签分组管理";
            this.ClientSize = new Size(510, 414);
            this.StartPosition = FormStartPosition.CenterParent;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MinimizeBox = false;
            this.MaximizeBox = false;
            this.ShowInTaskbar = false;
            this.Font = ManagerTheme.FontNormal;
            this.BackColor = Color.White;
            try { this.Icon = AppIcon.Get(); } catch { }
            Label hint = ManagerTheme.MakeLabel(
                "常用标签可以自定义分组，例如：高频、焊枪、配件。\r\n" +
                "这里的常用分组独立于客户方案分组；重命名或删除会作用于所有常用标签。",
                ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            hint.AutoSize = false;
            hint.Location = new Point(16, 12);
            hint.Size = new Size(478, 40);
            this.Controls.Add(hint);
            _list = new ListBox();
            _list.IntegralHeight = false;
            _list.Location = new Point(16, 58);
            _list.Size = new Size(478, 204);
            _list.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Regular, GraphicsUnit.Point);
            _list.SelectedIndexChanged += delegate
            {
                if (_list.SelectedItem != null) _txt.Text = Convert.ToString(_list.SelectedItem);
            };
            this.Controls.Add(_list);
            Label ln = ManagerTheme.MakeLabel("分组名称", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            ln.Location = new Point(16, 280);
            this.Controls.Add(ln);
            _txt = new TextBox();
            _txt.Location = new Point(92, 276);
            _txt.Size = new Size(246, 25);
            this.Controls.Add(_txt);
            Button add = ManagerTheme.MakeButton("新增", true);
            add.Size = new Size(96, 30);
            add.Location = new Point(356, 274);
            add.Click += delegate { AddGroup(); };
            this.Controls.Add(add);
            Button rename = ManagerTheme.MakeButton("重命名", false);
            rename.Size = new Size(90, 30);
            rename.Location = new Point(16, 324);
            rename.Click += delegate { RenameGroup(); };
            this.Controls.Add(rename);
            Button delete = ManagerTheme.MakeButton("删除分组", false);
            delete.Size = new Size(96, 30);
            delete.Location = new Point(112, 324);
            delete.ForeColor = ManagerTheme.Danger;
            delete.Click += delegate { DeleteGroup(); };
            this.Controls.Add(delete);
            Button up = ManagerTheme.MakeButton("↑ 上移", false);
            up.Size = new Size(64, 30);
            up.Location = new Point(214, 324);
            up.Click += delegate { MoveGroup(-1); };
            this.Controls.Add(up);
            Button down = ManagerTheme.MakeButton("↓ 下移", false);
            down.Size = new Size(64, 30);
            down.Location = new Point(284, 324);
            down.Click += delegate { MoveGroup(1); };
            this.Controls.Add(down);
            Button close = ManagerTheme.MakeButton("关闭", false);
            close.Size = new Size(96, 30);
            close.Location = new Point(398, 324);
            close.Click += delegate { this.Close(); };
            this.Controls.Add(close);
            this.CancelButton = close;
            ReloadList(null);
        }

        private void ReloadList(string select)
        {
            foreach (string g in CommonTagGrouping.GetGroups())
                if (ManagerStore.Data.CommonGroups != null && !SchemeGrouping.Contains(ManagerStore.Data.CommonGroups, g))
                    ManagerStore.Data.CommonGroups.Add(g);
            _list.Items.Clear();
            foreach (string g in CommonTagGrouping.GetGroups()) _list.Items.Add(g);
            if (select != null)
            {
                for (int i = 0; i < _list.Items.Count; i++)
                    if (SchemeGrouping.Same(Convert.ToString(_list.Items[i]), select)) { _list.SelectedIndex = i; break; }
            }
            else if (_list.Items.Count > 0) _list.SelectedIndex = 0;
            else _txt.Text = "";
        }

        private bool CheckName(string name, string except)
        {
            if (name.Length == 0) { Localization.ShowMessageBox(this, "请输入分组名称。", "常用标签分组管理", MessageBoxButtons.OK, MessageBoxIcon.Information); return false; }
            foreach (string g in CommonTagGrouping.GetGroups())
                if (SchemeGrouping.Same(g, name) && !SchemeGrouping.Same(g, except))
                {
                    Localization.ShowMessageBox(this, "分组名称“" + name + "”已经存在。", "常用标签分组管理", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return false;
                }
            return true;
        }

        private void AddGroup()
        {
            string name = SchemeGrouping.Normalize(_txt.Text);
            if (!CheckName(name, null)) return;
            string stored = CommonTagGrouping.Register(name);
            try { ManagerStore.Save(); } catch (Exception ex) { Localization.ShowMessageBox(this, "保存分组失败：" + ex.Message, "常用标签分组管理", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            ReloadList(stored);
        }

        private void RenameGroup()
        {
            string oldName = _list.SelectedItem == null ? "" : Convert.ToString(_list.SelectedItem);
            if (oldName.Length == 0) { Localization.ShowMessageBox(this, "请先选择要重命名的分组。", "常用标签分组管理", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
            string name = SchemeGrouping.Normalize(_txt.Text);
            if (!CheckName(name, oldName)) return;
            if (SchemeGrouping.Same(oldName, name)) return;
            CommonTagGrouping.Rename(oldName, name);
            try { ManagerStore.Save(); } catch (Exception ex) { Localization.ShowMessageBox(this, "保存分组失败：" + ex.Message, "常用标签分组管理", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            ReloadList(name);
        }

        private void DeleteGroup()
        {
            string name = _list.SelectedItem == null ? "" : Convert.ToString(_list.SelectedItem);
            if (name.Length == 0) { Localization.ShowMessageBox(this, "请先选择要删除的分组。", "常用标签分组管理", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
            int count = CommonTagGrouping.Count(name);
            if (Localization.ShowMessageBox(this, "删除常用分组“" + name + "”后，" + count + " 个标签将变为“未分组”。\r\n不会删除方案、收藏、Excel 或模板。确定继续吗？",
                    "常用标签分组管理", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            CommonTagGrouping.Delete(name);
            try { ManagerStore.Save(); } catch (Exception ex) { Localization.ShowMessageBox(this, "保存分组失败：" + ex.Message, "常用标签分组管理", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            ReloadList(null);
        }

        private void MoveGroup(int delta)
        {
            string selected = _list.SelectedItem == null ? "" : Convert.ToString(_list.SelectedItem);
            if (selected.Length == 0) { Localization.ShowMessageBox(this, "请先选择要调整顺序的分组。", "常用标签分组管理", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
            List<string> groups = CommonTagGrouping.GetGroups();
            int index = -1;
            for (int i = 0; i < groups.Count; i++) if (SchemeGrouping.Same(groups[i], selected)) { index = i; break; }
            int next = index + delta;
            if (index < 0 || next < 0 || next >= groups.Count) return;
            string tmp = groups[index];
            groups[index] = groups[next];
            groups[next] = tmp;
            ManagerStore.Data.CommonGroups = new List<string>(groups);
            try { ManagerStore.Save(); } catch (Exception ex) { Localization.ShowMessageBox(this, "保存分组顺序失败：" + ex.Message, "常用标签分组管理", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            ReloadList(selected);
        }
    }

    /// <summary>Right-click editor used by the common-tags page.</summary>
    public class CommonTagGroupPickerForm : Form
    {
        private readonly ComboBox _cmb;
        public string SelectedGroup { get { return SchemeGrouping.Normalize(_cmb.Text); } }

        public CommonTagGroupPickerForm(SchemeRecord scheme)
        {
            this.Text = "设置常用分组";
            this.ClientSize = new Size(430, 186);
            this.StartPosition = FormStartPosition.CenterParent;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MinimizeBox = false;
            this.MaximizeBox = false;
            this.ShowInTaskbar = false;
            this.Font = ManagerTheme.FontNormal;
            this.BackColor = Color.White;
            try { this.Icon = AppIcon.Get(); } catch { }
            Label lab = ManagerTheme.MakeLabel("常用分组", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            lab.Location = new Point(18, 24);
            this.Controls.Add(lab);
            _cmb = new ComboBox();
            _cmb.DropDownStyle = ComboBoxStyle.DropDown;
            _cmb.Location = new Point(90, 20);
            _cmb.Size = new Size(318, 25);
            _cmb.Items.Add("");
            foreach (string g in CommonTagGrouping.GetGroups()) _cmb.Items.Add(g);
            _cmb.Text = scheme == null ? "" : (scheme.CommonGroup ?? "");
            this.Controls.Add(_cmb);
            Label hint = ManagerTheme.MakeLabel("可选择已有分组，也可直接输入新分组名；留空表示“未分组”。", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            hint.AutoSize = false;
            hint.Location = new Point(90, 56);
            hint.Size = new Size(318, 38);
            this.Controls.Add(hint);
            Button ok = ManagerTheme.MakeButton("确定", true);
            ok.Size = new Size(96, 30);
            ok.Location = new Point(216, 130);
            ok.Click += delegate { this.DialogResult = DialogResult.OK; this.Close(); };
            this.Controls.Add(ok);
            Button cancel = ManagerTheme.MakeButton("取消", false);
            cancel.Size = new Size(96, 30);
            cancel.Location = new Point(316, 130);
            cancel.Click += delegate { this.DialogResult = DialogResult.Cancel; this.Close(); };
            this.Controls.Add(cancel);
            this.AcceptButton = ok;
            this.CancelButton = cancel;
        }
    }
}
