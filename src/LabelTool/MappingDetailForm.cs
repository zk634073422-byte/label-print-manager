using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace LabelTool
{
    public class MappingDetailForm : Form
    {
        public MappingDetailForm(string templatePath, IList<string> templateFields,
                                 Dictionary<string, string> mapping, string[] dataColumns,
                                 ICollection<string> unusedFields = null)
        {
            this.Text = "字段映射明细";
            this.ClientSize = new Size(760, 520);
            this.StartPosition = FormStartPosition.CenterParent;
            this.MinimumSize = new Size(620, 380);
            this.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular, GraphicsUnit.Point);
            this.BackColor = Color.White;
            try { this.Icon = AppIcon.Get(); } catch { }

            Label top = new Label();
            top.Dock = DockStyle.Top;
            top.Height = 54;
            top.Padding = new Padding(12, 10, 12, 4);
            top.ForeColor = Color.FromArgb(70, 78, 90);
            top.Text = "模板字段与 Excel 列的对应关系。未匹配的已使用字段用红色显示，模板未使用字段用灰色显示。\r\n模板：" +
                       (string.IsNullOrEmpty(templatePath) ? "(未选择)" : templatePath);
            top.AutoEllipsis = true;
            this.Controls.Add(top);

            HashSet<string> available = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (dataColumns != null)
            {
                for (int i = 0; i < dataColumns.Length; i++)
                {
                    if (!string.IsNullOrEmpty(dataColumns[i])) available.Add(dataColumns[i]);
                }
            }

            DataGridView grid = new DataGridView();
            grid.Tag = "uiHeaders";
            grid.Dock = DockStyle.Fill;
            grid.ReadOnly = true;
            grid.AllowUserToAddRows = false;
            grid.AllowUserToDeleteRows = false;
            grid.AllowUserToResizeRows = false;
            grid.RowHeadersVisible = false;
            grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            grid.MultiSelect = false;
            grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            grid.BackgroundColor = Color.White;
            grid.BorderStyle = BorderStyle.FixedSingle;
            grid.EnableHeadersVisualStyles = false;
            grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(242, 245, 249);
            grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(52, 61, 72);
            grid.ColumnHeadersDefaultCellStyle.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold, GraphicsUnit.Point);
            grid.DefaultCellStyle.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular, GraphicsUnit.Point);
            grid.RowTemplate.Height = 28;

            DataGridViewTextBoxColumn colField = new DataGridViewTextBoxColumn();
            colField.HeaderText = "模板字段";
            colField.FillWeight = 38F;
            grid.Columns.Add(colField);
            DataGridViewTextBoxColumn colExcel = new DataGridViewTextBoxColumn();
            colExcel.HeaderText = "对应 Excel 列";
            colExcel.FillWeight = 42F;
            grid.Columns.Add(colExcel);
            DataGridViewTextBoxColumn colState = new DataGridViewTextBoxColumn();
            colState.HeaderText = "状态";
            colState.FillWeight = 20F;
            grid.Columns.Add(colState);

            if (templateFields == null || templateFields.Count == 0)
            {
                int r = grid.Rows.Add("(模板没有命名字段)", "—", "无需映射");
                grid.Rows[r].DefaultCellStyle.ForeColor = Color.FromArgb(90, 98, 108);
            }
            else
            {
                Dictionary<string, string> map = mapping ?? new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < templateFields.Count; i++)
                {
                    string field = templateFields[i] ?? "";
                    string mapped = "";
                    try { map.TryGetValue(field, out mapped); } catch { }
                    mapped = mapped ?? "";
                    bool unused = unusedFields != null && unusedFields.Contains(field);
                    if (unused)
                    {
                        int ur = grid.Rows.Add(DisplayFieldName(field), mapped.Length == 0 ? "—" : mapped, "模板未使用");
                        grid.Rows[ur].DefaultCellStyle.ForeColor = Color.FromArgb(125, 130, 136);
                        grid.Rows[ur].DefaultCellStyle.SelectionForeColor = Color.FromArgb(125, 130, 136);
                        continue;
                    }
                    bool matched = mapped.Length > 0 && available.Contains(mapped);
                    string state = matched ? "已匹配" : (mapped.Length == 0 ? "未匹配" : "Excel 中无此列");
                    int r = grid.Rows.Add(DisplayFieldName(field), mapped.Length == 0 ? "—" : mapped, state);
                    if (!matched)
                    {
                        grid.Rows[r].DefaultCellStyle.ForeColor = Color.FromArgb(190, 45, 45);
                        grid.Rows[r].DefaultCellStyle.SelectionForeColor = Color.FromArgb(190, 45, 45);
                    }
                }
            }
            grid.ClearSelection();
            this.Controls.Add(grid);
            grid.BringToFront();

            TableLayoutPanel footer = new TableLayoutPanel();
            footer.Dock = DockStyle.Bottom;
            footer.Height = 48;
            footer.ColumnCount = 2;
            footer.RowCount = 1;
            footer.Padding = new Padding(8, 7, 10, 7);
            footer.BackColor = Color.FromArgb(246, 248, 251);
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 96F));
            this.Controls.Add(footer);

            Button close = new Button();
            close.Text = "关闭";
            close.Dock = DockStyle.Fill;
            close.FlatStyle = FlatStyle.Flat;
            close.FlatAppearance.BorderColor = Color.FromArgb(206, 214, 224);
            close.BackColor = Color.White;
            close.UseVisualStyleBackColor = false;
            close.Click += delegate { this.Close(); };
            footer.Controls.Add(close, 1, 0);
            this.CancelButton = close;

            top.SendToBack();
        }

        private static string DisplayFieldName(string field)
        {
            if (field == null) return "";
            return field.Replace("\r\n", " / ").Replace("\r", " / ").Replace("\n", " / ");
        }
    }
}
