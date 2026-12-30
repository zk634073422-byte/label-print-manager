using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace LabelTool
{
    public static class ManagerTheme
    {
        // Two elegant slate grays taken from the alternating workspace table
        // headers: RGB 84,99,113 (dark) and RGB 102,118,133 (light).
        public static readonly Color Primary = Color.FromArgb(84, 99, 113);
        public static readonly Color TopBar = Color.FromArgb(70, 84, 97);
        public static readonly Color NavBackground = Color.FromArgb(231, 235, 239);
        public static readonly Color NavActive = Color.FromArgb(205, 214, 222);
        public static readonly Color NavHover = Color.FromArgb(217, 224, 230);
        public static readonly Color NavStatusBackground = Color.FromArgb(217, 224, 230);
        public static readonly Color NavText = Color.FromArgb(58, 72, 85);
        public static readonly Color NavTextMuted = Color.FromArgb(101, 114, 126);
        public static readonly Color NavTextActive = Color.FromArgb(29, 42, 54);
        public static readonly Color PrimaryDark = Color.FromArgb(61, 75, 88);
        public static readonly Color PrimaryLight = Color.FromArgb(102, 118, 133);
        public static readonly Color Accent = Color.FromArgb(32, 143, 178);
        public static readonly Color AccentSoft = Color.FromArgb(226, 242, 247);
        public static readonly Color PageBackground = Color.FromArgb(243, 246, 248);
        public static readonly Color Surface = Color.White;
        public static readonly Color Border = Color.FromArgb(217, 226, 233);
        public static readonly Color TextPrimary = Color.FromArgb(24, 38, 50);
        public static readonly Color TextMuted = Color.FromArgb(103, 117, 130);
        public static readonly Color TextOnDark = Color.FromArgb(235, 244, 248);
        public static readonly Color TextOnDarkMuted = Color.FromArgb(164, 188, 200);
        public static readonly Color Success = Color.FromArgb(42, 145, 99);
        public static readonly Color SuccessSoft = Color.FromArgb(231, 245, 238);
        public static readonly Color Warning = Color.FromArgb(201, 126, 25);
        public static readonly Color WarningSoft = Color.FromArgb(253, 243, 226);
        public static readonly Color Danger = Color.FromArgb(194, 67, 64);
        public static readonly Color DangerSoft = Color.FromArgb(252, 234, 234);
        public static readonly Color PaleGreenRow = Color.FromArgb(232, 245, 236);
        public static readonly Color PalePinkCell = Color.FromArgb(252, 232, 233);
        public static readonly Color TableHeader = Color.FromArgb(238, 243, 247);
        public static readonly Color TableHeaderAlt = Color.FromArgb(246, 249, 251);

        public static readonly Font FontNormal = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular, GraphicsUnit.Point);
        public static readonly Font FontSmall = new Font("Microsoft YaHei UI", 8.5F, FontStyle.Regular, GraphicsUnit.Point);
        public static readonly Font FontBold = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold, GraphicsUnit.Point);
        public static readonly Font FontTitle = new Font("Microsoft YaHei UI", 16F, FontStyle.Bold, GraphicsUnit.Point);
        public static readonly Font FontSection = new Font("Microsoft YaHei UI", 11F, FontStyle.Bold, GraphicsUnit.Point);
        public static readonly Font FontHero = new Font("Microsoft YaHei UI", 21F, FontStyle.Bold, GraphicsUnit.Point);

        public static Button MakeButton(string text, bool primary)
        {
            Button b = new Button();
            b.Text = text;
            b.Font = primary ? FontBold : FontNormal;
            b.AutoSize = false;
            b.Height = 32;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderSize = primary ? 0 : 1;
            b.FlatAppearance.BorderColor = Border;
            b.BackColor = primary ? Primary : Surface;
            b.ForeColor = primary ? Color.White : TextPrimary;
            b.Margin = new Padding(4, 3, 4, 3);
            b.Cursor = Cursors.Hand;
            b.UseVisualStyleBackColor = false;
            return b;
        }

        public static Button MakeSmallButton(string text, bool primary)
        {
            Button b = MakeButton(text, primary);
            b.Font = new Font("Microsoft YaHei UI", 8.25F, primary ? FontStyle.Bold : FontStyle.Regular, GraphicsUnit.Point);
            b.Height = 28;
            b.Margin = new Padding(3, 2, 3, 2);
            return b;
        }

        public static Label MakeLabel(string text, Font font, Color color)
        {
            Label l = new Label();
            l.Text = text;
            l.Font = font;
            l.ForeColor = color;
            l.AutoSize = true;
            l.BackColor = Color.Transparent;
            l.UseMnemonic = false;
            return l;
        }

        public static void StyleGrid(DataGridView grid)
        {
            grid.BackgroundColor = Surface;
            grid.BorderStyle = BorderStyle.None;
            grid.EnableHeadersVisualStyles = false;
            grid.ColumnHeadersDefaultCellStyle.BackColor = TableHeader;
            grid.ColumnHeadersDefaultCellStyle.ForeColor = TextPrimary;
            grid.ColumnHeadersDefaultCellStyle.Font = FontBold;
            grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = TableHeader;
            grid.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None;
            grid.DefaultCellStyle.Font = FontNormal;
            grid.DefaultCellStyle.ForeColor = TextPrimary;
            grid.DefaultCellStyle.BackColor = Surface;
            grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(218, 238, 246);
            grid.DefaultCellStyle.SelectionForeColor = TextPrimary;
            grid.RowHeadersVisible = false;
            grid.GridColor = Color.FromArgb(232, 237, 242);
            grid.RowTemplate.Height = 30;
            grid.AllowUserToAddRows = false;
            grid.AllowUserToDeleteRows = false;
            grid.AllowUserToResizeRows = false;
            grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            grid.MultiSelect = false;
        }

        public static string FormatRelativeTime(DateTime t)
        {
            if (t == DateTime.MinValue || t.Year < 2000) return "从未使用";
            return t.ToString("yyyy-MM-dd HH:mm");
        }
    }

    /// <summary>A white card with a subtle rounded border used by the new manager pages.</summary>
    public class RoundedPanel : Panel
    {
        private int _radius = 8;
        private Color _fill = Color.White;
        private Color _border = Color.FromArgb(217, 226, 233);
        public int Radius { get { return _radius; } set { _radius = value; Invalidate(); } }
        public Color FillColor { get { return _fill; } set { _fill = value; Invalidate(); } }
        public Color BorderColor { get { return _border; } set { _border = value; Invalidate(); } }

        public RoundedPanel()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            BackColor = Color.Transparent;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            Rectangle r = new Rectangle(0, 0, Width - 1, Height - 1);
            int d = Math.Min(_radius * 2, Math.Min(r.Width, r.Height));
            using (GraphicsPath path = new GraphicsPath())
            {
                if (d > 0)
                {
                    path.AddArc(r.X, r.Y, d, d, 180, 90);
                    path.AddArc(r.Right - d, r.Y, d, d, 270, 90);
                    path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
                    path.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
                    path.CloseFigure();
                }
                else
                {
                    path.AddRectangle(r);
                }
                using (SolidBrush b = new SolidBrush(_fill)) e.Graphics.FillPath(b, path);
                using (Pen p = new Pen(_border)) e.Graphics.DrawPath(p, path);
            }
            base.OnPaint(e);
        }
    }
}
