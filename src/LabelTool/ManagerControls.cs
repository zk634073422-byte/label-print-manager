using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace LabelTool
{
    public class NavButton : Control
    {
        public string Glyph = "";
        public bool Active;
        public bool IsAdminItem;
        private bool _hover;

        public NavButton(string text, string glyph)
        {
            Text = text;
            Glyph = glyph;
            Height = 48;
            Dock = DockStyle.Top;
            Cursor = Cursors.Hand;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.ResizeRedraw | ControlStyles.UserPaint |
                     ControlStyles.SupportsTransparentBackColor, true);
            BackColor = ManagerTheme.NavBackground;
            ForeColor = ManagerTheme.NavText;
            Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Regular, GraphicsUnit.Point);
            TabStop = false;
        }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; Invalidate(); base.OnMouseLeave(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            Color bg = Active ? ManagerTheme.NavActive : (_hover ? ManagerTheme.NavHover : ManagerTheme.NavBackground);
            using (SolidBrush b = new SolidBrush(bg)) e.Graphics.FillRectangle(b, ClientRectangle);
            if (Active)
            {
                using (SolidBrush b = new SolidBrush(ManagerTheme.Accent))
                    e.Graphics.FillRectangle(b, new Rectangle(0, 0, 4, Height));
                using (SolidBrush b = new SolidBrush(ManagerTheme.Accent))
                    e.Graphics.FillRectangle(b, new Rectangle(18, Height - 1, Width - 36, 1));
            }
            Font iconFont = new Font("Segoe MDL2 Assets", 14F, FontStyle.Regular, GraphicsUnit.Point);
            try
            {
                using (SolidBrush b = new SolidBrush(Active || _hover ? ManagerTheme.NavTextActive : ManagerTheme.NavTextMuted))
                    e.Graphics.DrawString(Glyph ?? "", iconFont, b, 20, (Height - 26) / 2F);
                using (Font textFont = new Font("Microsoft YaHei UI", 10F, Active ? FontStyle.Bold : FontStyle.Regular, GraphicsUnit.Point))
                using (SolidBrush b = new SolidBrush(Active || _hover ? ManagerTheme.NavTextActive : ManagerTheme.NavText))
                    e.Graphics.DrawString(Text ?? "", textFont, b, 54, (Height - 25) / 2F);
            }
            finally
            {
                iconFont.Dispose();
            }
        }
    }

    public class PillLabel : Control
    {
        public Color FillColor = ManagerTheme.SuccessSoft;
        public Color BorderColor = Color.Transparent;
        public Color TextColor = ManagerTheme.Success;
        public int CornerRadius = 9;

        public PillLabel(string text, Color fill, Color textColor)
        {
            Text = text;
            FillColor = fill;
            TextColor = textColor;
            Font = new Font("Microsoft YaHei UI", 8.25F, FontStyle.Bold, GraphicsUnit.Point);
            Height = 22;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.ResizeRedraw | ControlStyles.UserPaint |
                     ControlStyles.SupportsTransparentBackColor, true);
            BackColor = Color.Transparent;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            Rectangle r = new Rectangle(0, 0, Width - 1, Height - 1);
            using (GraphicsPath path = new GraphicsPath())
            {
                int d = Math.Min(CornerRadius * 2, Height - 1);
                path.AddArc(r.X, r.Y, d, d, 180, 90);
                path.AddArc(r.Right - d, r.Y, d, d, 270, 90);
                path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
                path.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
                path.CloseFigure();
                using (SolidBrush b = new SolidBrush(FillColor)) e.Graphics.FillPath(b, path);
                if (BorderColor != Color.Transparent)
                    using (Pen p = new Pen(BorderColor)) e.Graphics.DrawPath(p, path);
            }
            TextRenderer.DrawText(e.Graphics, Text ?? "", Font, r, TextColor,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        }
    }

    internal static class ControlLayout
    {
        public static void SetBounds(Control c, int x, int y, int w, int h)
        {
            c.Location = new Point(x, y);
            c.Size = new Size(w, h);
        }

        public static void Fill(Control c)
        {
            c.Dock = DockStyle.Fill;
        }
    }
}
