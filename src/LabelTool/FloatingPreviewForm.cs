using System;
using System.Drawing;
using System.Windows.Forms;

namespace LabelTool
{
    /// <summary>
    /// Borderless always-on-top preview window.  It remains draggable through
    /// the preview header and exposes standard resize handles on all four
    /// edges/corners so the operator can choose the viewing size.
    /// </summary>
    public class FloatingPreviewForm : Form
    {
        private const int WM_NCHITTEST = 0x84;
        private const int ResizeBorder = 7;

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_NCHITTEST)
            {
                base.WndProc(ref m);
                if ((int)m.Result == 1) // HTCLIENT
                {
                    Point p = PointToClient(Cursor.Position);
                    int w = ClientSize.Width;
                    int h = ClientSize.Height;
                    bool left = p.X <= ResizeBorder;
                    bool right = p.X >= w - ResizeBorder;
                    bool top = p.Y <= ResizeBorder;
                    bool bottom = p.Y >= h - ResizeBorder;
                    if (top && left) m.Result = (IntPtr)13;       // HTTOPLEFT
                    else if (top && right) m.Result = (IntPtr)14; // HTTOPRIGHT
                    else if (bottom && left) m.Result = (IntPtr)16; // HTBOTTOMLEFT
                    else if (bottom && right) m.Result = (IntPtr)17; // HTBOTTOMRIGHT
                    else if (left) m.Result = (IntPtr)10;         // HTLEFT
                    else if (right) m.Result = (IntPtr)11;        // HTRIGHT
                    else if (top) m.Result = (IntPtr)12;          // HTTOP
                    else if (bottom) m.Result = (IntPtr)15;       // HTBOTTOM
                }
                return;
            }
            base.WndProc(ref m);
        }
    }
}
