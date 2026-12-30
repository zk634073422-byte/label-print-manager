using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace LabelTool
{
    public class SchemePreviewForm : Form
    {
        private readonly SchemeRecord _scheme;
        private readonly AppSettings _settings;
        private readonly List<TemplateField> _templateFields = new List<TemplateField>();
        private SheetData _data;
        private int _rowIndex;
        private Bitmap _image;
        private double _zoom = 1.0;
        private Panel _viewport;
        private PictureBox _pic;
        private Label _lblSub;
        private Label _lblPaths;
        private Label _lblInfo;
        private Label _lblMessage;
        private Button _btnPrev;
        private Button _btnNext;
        private Label _lblPage;
        private string _error = "";

        private SchemePreviewForm(SchemeRecord scheme, AppSettings settings)
        {
            _scheme = scheme;
            _settings = settings;
            this.Text = "预览 · " + scheme.Name;
            this.Font = ManagerTheme.FontNormal;
            this.StartPosition = FormStartPosition.CenterParent;
            this.ClientSize = new Size(1000, 760);
            this.MinimumSize = new Size(960, 600);
            this.BackColor = ManagerTheme.PageBackground;
            try { this.Icon = AppIcon.Get(); } catch { }
            BuildUi();
            this.Shown += delegate { LoadForScheme(); };
            this.Resize += delegate { ApplyZoom(false); };
        }

        private void BuildUi()
        {
            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 5;
            root.BackColor = ManagerTheme.PageBackground;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 62F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 40F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 26F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 52F));
            this.Controls.Add(root);

            Panel header = new Panel();
            header.Dock = DockStyle.Fill;
            header.BackColor = ManagerTheme.PageBackground;
            Label title = ManagerTheme.MakeLabel(_scheme.Name, ManagerTheme.FontTitle, ManagerTheme.TextPrimary);
            title.Location = new Point(16, 6);
            header.Controls.Add(title);
            _lblSub = ManagerTheme.MakeLabel("模板预览 · 正在校验配置", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblSub.Location = new Point(18, 38);
            header.Controls.Add(_lblSub);
            root.Controls.Add(header, 0, 0);
            _lblPaths = new Label();
            _lblPaths.Dock = DockStyle.Fill;
            _lblPaths.ForeColor = ManagerTheme.TextMuted;
            _lblPaths.Font = ManagerTheme.FontSmall;
            _lblPaths.TextAlign = ContentAlignment.MiddleLeft;
            _lblPaths.Padding = new Padding(16, 0, 16, 0);
            root.Controls.Add(_lblPaths, 0, 1);
            _lblInfo = new Label();
            _lblInfo.Dock = DockStyle.Fill;
            _lblInfo.ForeColor = ManagerTheme.TextMuted;
            _lblInfo.Font = ManagerTheme.FontSmall;
            _lblInfo.TextAlign = ContentAlignment.MiddleLeft;
            _lblInfo.Padding = new Padding(16, 0, 16, 0);
            root.Controls.Add(_lblInfo, 0, 2);

            _viewport = new Panel();
            _viewport.Dock = DockStyle.Fill;
            _viewport.BackColor = ManagerTheme.Surface;
            _viewport.AutoScroll = true;
            _viewport.Margin = new Padding(16, 4, 16, 8);
            _viewport.Paint += delegate(object s, PaintEventArgs e)
            {
                using (Pen p = new Pen(ManagerTheme.Border)) e.Graphics.DrawRectangle(p, 0, 0, _viewport.Width - 1, _viewport.Height - 1);
            };
            _pic = new PictureBox();
            _pic.SizeMode = PictureBoxSizeMode.StretchImage;
            _pic.BackColor = Color.White;
            _pic.Location = new Point(20, 20);
            _viewport.Controls.Add(_pic);
            _pic.Click += delegate { ApplyZoom(true); };
            root.Controls.Add(_viewport, 0, 3);

            _lblMessage = new Label();
            _lblMessage.Dock = DockStyle.Fill;
            _lblMessage.TextAlign = ContentAlignment.MiddleCenter;
            _lblMessage.ForeColor = ManagerTheme.Danger;
            _lblMessage.BackColor = Color.White;
            _lblMessage.Visible = false;
            _viewport.Controls.Add(_lblMessage);
            _lblMessage.BringToFront();

            Panel footer = new Panel();
            footer.Dock = DockStyle.Fill;
            footer.BackColor = ManagerTheme.PageBackground;
            _btnPrev = ManagerTheme.MakeButton("◀ 上一行", false);
            _btnPrev.Size = new Size(98, 32);
            _btnPrev.Location = new Point(16, 10);
            _btnPrev.Click += delegate { MoveRow(-1); };
            footer.Controls.Add(_btnPrev);
            _lblPage = ManagerTheme.MakeLabel("", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblPage.Location = new Point(120, 17);
            footer.Controls.Add(_lblPage);
            _btnNext = ManagerTheme.MakeButton("下一行 ▶", false);
            _btnNext.Size = new Size(98, 32);
            _btnNext.Location = new Point(230, 10);
            _btnNext.Click += delegate { MoveRow(1); };
            footer.Controls.Add(_btnNext);
            Button zoomOut = ManagerTheme.MakeButton("－ 缩小", false);
            zoomOut.Size = new Size(80, 32);
            zoomOut.Location = new Point(346, 10);
            zoomOut.Click += delegate { _zoom = Math.Max(0.25, _zoom * 0.85); ApplyZoom(false); };
            footer.Controls.Add(zoomOut);
            Button zoomIn = ManagerTheme.MakeButton("＋ 放大", false);
            zoomIn.Size = new Size(80, 32);
            zoomIn.Location = new Point(432, 10);
            zoomIn.Click += delegate { _zoom = Math.Min(3.0, _zoom * 1.18); ApplyZoom(false); };
            footer.Controls.Add(zoomIn);
            Button fit = ManagerTheme.MakeButton("适应窗口", false);
            fit.Size = new Size(94, 32);
            fit.Location = new Point(518, 10);
            fit.Click += delegate { ApplyZoom(true); };
            footer.Controls.Add(fit);
            Button png = ManagerTheme.MakeButton("导出 PNG", true);
            png.Size = new Size(100, 32);
            png.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            png.Click += delegate { ExportPng(); };
            footer.Controls.Add(png);
            Button pdf = ManagerTheme.MakeButton("导出 PDF", false);
            pdf.Size = new Size(100, 32);
            pdf.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            pdf.Click += delegate { ExportPdf(); };
            footer.Controls.Add(pdf);
            Button close = ManagerTheme.MakeButton("关闭", false);
            close.Size = new Size(84, 32);
            close.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            close.DialogResult = DialogResult.Cancel;
            footer.Controls.Add(close);
            footer.Resize += delegate
            {
                close.Location = new Point(footer.ClientSize.Width - 84 - 16, 10);
                png.Location = new Point(close.Left - 110, 10);
                pdf.Location = new Point(png.Left - 110, 10);
            };
            this.CancelButton = close;
            root.Controls.Add(footer, 0, 4);
        }

        public static void ShowPreview(IWin32Window owner, SchemeRecord scheme)
        {
            if (scheme == null) return;
            AppSettings settings = ManagerStore.LoadSchemeSettings(scheme);
            using (SchemePreviewForm f = new SchemePreviewForm(scheme, settings))
            {
                f._prevalidated = null;
                f.ShowDialog(owner);
            }
        }

        private SchemeValidationResult _prevalidated;

        private void LoadForScheme()
        {
            this.Cursor = Cursors.WaitCursor;
            try
            {
                _prevalidated = SchemeService.Validate(_scheme, _settings);
                _scheme.LastStatus = _prevalidated.Status;
                _scheme.LastStatusReason = _prevalidated.Reason ?? "";
                try { ManagerStore.SaveSchemeSettings(_scheme, _settings, false); ManagerStore.Save(); } catch { }
                _data = _prevalidated.Data;
                _templateFields.Clear();
                if (_prevalidated.TemplateFields != null) _templateFields.AddRange(_prevalidated.TemplateFields);
                string sheetForDisplay = _settings.SheetName ?? "";
                if (_data != null && !string.IsNullOrEmpty(_data.SheetName)) sheetForDisplay = _data.SheetName;
                _lblPaths.Text = "模板：" + (_settings.TemplatePath ?? "") +
                                 "\r\n数据库：" + (_settings.ExcelPath ?? "") + "    ·    工作表：" + sheetForDisplay;
                _lblSub.Text = "模板预览 · 字段映射 " + _prevalidated.MappedFields + " / " + _prevalidated.RequiredFields +
                               (_prevalidated.MissingFields != null && _prevalidated.MissingFields.Count > 0 ? "（有未匹配字段）" : " 已匹配") +
                               " · 共 " + (_data == null ? 0 : _data.Rows.Count) + " 行";
                if (!ManagerStore.IsNormalStatus(_prevalidated.Status)) _lblSub.Text = "模板预览 · 状态：" + _prevalidated.Status;
                if (!ManagerStore.IsNormalStatus(_prevalidated.Status))
                {
                    _error = string.IsNullOrEmpty(_prevalidated.Reason) ? "当前方案状态异常，无法生成预览。" : _prevalidated.Reason;
                    _lblMessage.Text = "无法生成预览\r\n\r\n" + _error;
                    _lblMessage.Visible = true;
                    _lblMessage.BringToFront();
                    _btnPrev.Enabled = false;
                    _btnNext.Enabled = false;
                    _lblPage.Text = "—";
                    _lblInfo.Text = _error;
                    return;
                }
                if (_data == null || _data.Rows.Count == 0)
                {
                    _error = "Excel 数据库没有可预览的数据行。";
                    _lblMessage.Text = _error;
                    _lblMessage.Visible = true;
                    _lblMessage.BringToFront();
                    return;
                }
                _rowIndex = 0;
                RenderCurrent();
            }
            catch (Exception ex)
            {
                _error = ex.Message;
                _lblMessage.Text = "预览失败\r\n\r\n" + _error;
                _lblMessage.Visible = true;
                _lblMessage.BringToFront();
            }
            finally { this.Cursor = Cursors.Default; }
        }

        private void MoveRow(int delta)
        {
            if (_data == null || _data.Rows.Count == 0) return;
            int ni = _rowIndex + delta;
            if (ni < 0 || ni >= _data.Rows.Count) return;
            _rowIndex = ni;
            RenderCurrent();
        }

        private List<TemplateField> BuildFields(RowData row)
        {
            List<TemplateField> fields = new List<TemplateField>();
            Dictionary<string, string> map = _settings.GetMapping(_settings.TemplatePath);
            for (int i = 0; i < _templateFields.Count; i++)
            {
                TemplateField tf = _templateFields[i];
                string col;
                if (!map.TryGetValue(tf.Name, out col) || string.IsNullOrEmpty(col)) continue;
                int ci = -1;
                for (int c = 0; c < _data.Columns.Length; c++)
                    if (string.Equals(_data.Columns[c], col, StringComparison.OrdinalIgnoreCase)) { ci = c; break; }
                if (ci < 0) continue;
                TemplateField nf = new TemplateField();
                nf.Name = tf.Name;
                nf.Value = (row.Values != null && ci < row.Values.Length) ? (row.Values[ci] ?? "") : "";
                fields.Add(nf);
            }
            return fields;
        }

        private int FindColumn(params string[] names)
        {
            if (_data == null) return -1;
            foreach (string n in names)
            {
                string target = SchemeService.NormalizeFieldName(n);
                for (int i = 0; i < _data.Columns.Length; i++)
                    if (SchemeService.NormalizeFieldName(_data.Columns[i]) == target) return i;
            }
            return -1;
        }

        private void RenderCurrent()
        {
            if (_data == null || _data.Rows.Count == 0) return;
            RowData row = _data.Rows[_rowIndex];
            _lblMessage.Visible = false;
            this.Cursor = Cursors.WaitCursor;
            try
            {
                string outPath = Path.Combine(AppPaths.BridgeDir, "manager_preview_" + Guid.NewGuid().ToString("N") + ".png");
                try { if (File.Exists(outPath)) File.Delete(outPath); } catch { }
                List<TemplateField> fields = BuildFields(row);
                SchemeAutomation.Preview(_settings.TemplatePath, _settings.PrinterName ?? "", fields, outPath);
                Bitmap bmp;
                if (!File.Exists(outPath)) throw new Exception("BarTender 没有生成预览图片。");
                using (FileStream fs = new FileStream(outPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (Image img = Image.FromStream(fs)) bmp = new Bitmap(img);
                try { File.Delete(outPath); } catch { }
                if (_image != null) _image.Dispose();
                _image = bmp;
                _pic.Image = _image;
                if (_rowIndex == 0) SchemeThumbnailService.SaveThumbnailFromImage(_scheme, _image);
                _pic.Visible = true;
                _pic.BringToFront();
                _zoom = 1.0;
                ApplyZoom(true);
                int custCol = FindColumn("客户编码");
                int invCol = FindColumn("存货编码");
                string cust = custCol >= 0 && row.Values != null && custCol < row.Values.Length ? (row.Values[custCol] ?? "") : "";
                string inv = invCol >= 0 && row.Values != null && invCol < row.Values.Length ? (row.Values[invCol] ?? "") : "";
                string copies = "1";
                int copyCol = FindColumn("打印份数");
                if (copyCol >= 0 && row.Values != null && copyCol < row.Values.Length)
                {
                    int n;
                    if (int.TryParse((row.Values[copyCol] ?? "").Trim(), out n) && n > 0) copies = n.ToString();
                    else if (!_settings.DefaultCopiesEnabled) copies = "未填写（默认份数未启用）";
                }
                _lblInfo.Text = "客户：" + (_scheme.CustomerId == null ? "" : (_findCustomerName() + " / " + _findCustomerCode())) +
                                "    ·  Excel 第 " + row.SourceRowIndex.ToString() + " 行    ·  客户编码：" + (cust.Length == 0 ? "—" : cust) +
                                "    ·  存货编码：" + (inv.Length == 0 ? "—" : inv) + "    ·  实际份数：" + copies;
                _lblPage.Text = "第 " + (_rowIndex + 1) + " / " + _data.Rows.Count + " 行";
                _btnPrev.Enabled = _rowIndex > 0;
                _btnNext.Enabled = _rowIndex < _data.Rows.Count - 1;
            }
            catch (Exception ex)
            {
                _error = ex.Message;
                _lblMessage.Text = "预览生成失败\r\n\r\n" + _error;
                _lblMessage.Visible = true;
                _lblMessage.BringToFront();
                _pic.Visible = false;
                _lblInfo.Text = _error;
            }
            finally { this.Cursor = Cursors.Default; }
        }

        private string _findCustomerName()
        {
            CustomerRecord c = ManagerStore.Data.FindCustomer(_scheme.CustomerId);
            return c == null ? "" : c.Name;
        }

        private string _findCustomerCode()
        {
            CustomerRecord c = ManagerStore.Data.FindCustomer(_scheme.CustomerId);
            return c == null ? "" : c.Code;
        }

        private void ApplyZoom(bool fit)
        {
            if (_image == null) return;
            if (fit)
            {
                int availW = Math.Max(100, _viewport.ClientSize.Width - 50);
                int availH = Math.Max(100, _viewport.ClientSize.Height - 50);
                _zoom = Math.Min((double)availW / _image.Width, (double)availH / _image.Height);
                _zoom = Math.Max(0.2, Math.Min(_zoom, 3.0));
            }
            _pic.Size = new Size(Math.Max(20, (int)(_image.Width * _zoom)), Math.Max(20, (int)(_image.Height * _zoom)));
            try { _viewport.AutoScrollMinSize = new Size(_pic.Width + 40, _pic.Height + 40); } catch { }
        }

        private void ExportPng()
        {
            if (_image == null) return;
            using (SaveFileDialog d = new SaveFileDialog())
            {
                d.Title = "导出预览图片";
                d.Filter = "PNG 图片 (*.png)|*.png";
                d.FileName = _scheme.Name + "_预览.png";
                if (d.ShowDialog(this) == DialogResult.OK)
                {
                    _image.Save(d.FileName, System.Drawing.Imaging.ImageFormat.Png);
                    Localization.ShowMessageBox(this, "已导出：" + d.FileName, "导出 PNG", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }

        private void ExportPdf()
        {
            if (_image == null) return;
            using (SaveFileDialog d = new SaveFileDialog())
            {
                d.Title = "导出预览 PDF（测试打印 / 校对）";
                d.Filter = "PDF 文档 (*.pdf)|*.pdf";
                d.FileName = _scheme.Name + "_预览.pdf";
                if (d.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    PdfImageWriter.Save(_image, d.FileName, _settings.TemplatePath);
                    Localization.ShowMessageBox(this, "已导出 PDF：" + d.FileName, "导出 PDF", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    Localization.ShowMessageBox(this, "导出 PDF 失败：" + ex.Message, "导出 PDF", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }
    }
}
