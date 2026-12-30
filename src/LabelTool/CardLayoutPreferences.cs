using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace LabelTool
{
    /// <summary>
    /// Shared, persistent card-size preference for the manager's template-card
    /// views.  Levels 0..3 request 6, 5, 4 or 3 columns respectively; the
    /// actual card width is calculated from the current viewport so the
    /// chosen column count is honoured on 1080p, 2K and wider screens.
    /// </summary>
    public static class CardLayoutPreferences
    {
        [DllImport("user32.dll")]
        private static extern bool ShowScrollBar(IntPtr hWnd, int wBar, bool bShow);
        [DllImport("user32.dll")]
        private static extern int GetWindowLong(IntPtr hWnd, int nIndex);

        /// <summary>Force the horizontal scrollbar off on FlowLayoutPanels whose
        /// wrapped children already fit the viewport (WinForms can leave a
        /// stale horizontal scrollbar after clearing and rebuilding cards).</summary>
        public static void HideHorizontalScroll(FlowLayoutPanel cards)
        {
            if (cards == null || !cards.IsHandleCreated) return;
            try
            {
                int style = GetWindowLong(cards.Handle, -16);
                if ((style & 0x00100000) != 0) ShowScrollBar(cards.Handle, 0, false);
            }
            catch { }
        }

        public const int MinLevel = 0;
        public const int MaxLevel = 3;
        public const int DefaultLevel = 1;

        public static int Level
        {
            get
            {
                if (ManagerStore.Data == null || ManagerStore.Data.Options == null) return DefaultLevel;
                int level = ManagerStore.Data.Options.CardSizeLevel;
                if (level < MinLevel || level > MaxLevel) level = DefaultLevel;
                return level;
            }
        }

        public static int DesiredColumns(int level)
        {
            if (level <= 0) return 6;
            if (level == 1) return 5;
            if (level == 2) return 4;
            return 3;
        }

        /// <summary>
        /// The FlowLayoutPanel puts an 8px margin on both sides of every card.
        /// availableWidth should be the usable width of the cards viewport.
        /// </summary>
        public static int ComputeCardWidth(int availableWidth, int level)
        {
            int columns = DesiredColumns(level);
            int usable = Math.Max(0, availableWidth);
            int width = (usable - columns * 16) / columns;
            if (width < 180) width = 180;
            if (width > 600) width = 600;
            return width;
        }

        public static int ThumbnailHeightForWidth(int cardWidth)
        {
            int h = (int)Math.Round(cardWidth * 0.36);
            if (h < 68) h = 68;
            if (h > 200) h = 200;
            return h;
        }

        public static bool IsCompact(int cardWidth)
        {
            return cardWidth < 250;
        }

        public static Label MakeGroupHeader(string title, int cardsClientWidth)
        {
            Label l = new Label();
            l.AutoSize = false;
            l.Width = Math.Max(200, cardsClientWidth - 44);
            l.Height = 30;
            l.Text = title ?? "";
            l.Font = new Font("Microsoft YaHei UI", 11F, FontStyle.Bold, GraphicsUnit.Point);
            l.ForeColor = ManagerTheme.TextPrimary;
            l.BackColor = ManagerTheme.PageBackground;
            l.TextAlign = ContentAlignment.MiddleLeft;
            l.AutoEllipsis = true;
            l.Margin = new Padding(8, 16, 8, 4);
            return l;
        }

        public static int UsableCardsWidth(FlowLayoutPanel cards)
        {
            if (cards == null) return 0;
            // Always reserve space for a vertical scrollbar, even before it is
            // shown. This keeps card widths and group headers stable when many
            // schemes make the scrollbar appear, so no horizontal scrollbar is
            // triggered by the viewport shrinking by 17px.
            return Math.Max(0, cards.ClientSize.Width - SystemInformation.VerticalScrollBarWidth - 2);
        }

        public static void UpdatePerRow(FlowLayoutPanel cards, CardSizeBar bar)
        {
            if (cards == null || bar == null) return;
            cards.PerformLayout();
            int cardWidth = -1;
            foreach (Control c in cards.Controls)
            {
                SchemeCard card = c as SchemeCard;
                if (card == null || !card.Visible) continue;
                cardWidth = card.Width;
                break;
            }
            if (cardWidth <= 0) return;
            // With group section headers the first row can belong to a group
            // that has only one or two schemes.  Report the viewport capacity,
            // not the population of that particular group.
              int usable = UsableCardsWidth(cards);
            int count = Math.Max(1, usable / (cardWidth + 16));
            bar.SetPerRow(count);
        }
    }

    /// <summary>
    /// The compact "缩略图 小 [trackbar] 大 — 每行 N 个" control used above
    /// card views.  Changing it persists immediately to manager.xml.
    /// </summary>
    public class CardSizeBar : Panel
    {
        private readonly TrackBar _track;
        private readonly Label _lblHint;
        private readonly Panel _leftHost;
        private readonly Label _lblCaption;
        private readonly Label _lblSmall;
        private readonly Label _lblBig;
        private readonly Label _lblPerRow;

        public event EventHandler LevelChanged;
        public Panel LeftHost { get { return _leftHost; } }

        public int Level
        {
            get { return _track.Value; }
            set
            {
                int v = Math.Max(CardLayoutPreferences.MinLevel, Math.Min(CardLayoutPreferences.MaxLevel, value));
                if (_track.Value != v) _track.Value = v;
            }
        }

        public CardSizeBar(string hintText)
        {
            this.Height = 34;
            this.Margin = new Padding(0);
            this.BackColor = ManagerTheme.PageBackground;

            _lblHint = ManagerTheme.MakeLabel(hintText ?? "", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblHint.AutoSize = false;
            _lblHint.AutoEllipsis = true;
            _lblHint.TextAlign = ContentAlignment.MiddleLeft;
            _lblHint.Visible = !string.IsNullOrEmpty(hintText);
            _leftHost = new Panel();
            _leftHost.BackColor = Color.Transparent;
            this.Controls.Add(_leftHost);
            _leftHost.Controls.Add(_lblHint);

            _lblCaption = ManagerTheme.MakeLabel("缩略图", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblCaption.AutoSize = true;
            this.Controls.Add(_lblCaption);
            _lblSmall = ManagerTheme.MakeLabel("小", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblSmall.AutoSize = true;
            this.Controls.Add(_lblSmall);
            _lblBig = ManagerTheme.MakeLabel("大", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblBig.AutoSize = true;
            this.Controls.Add(_lblBig);

            _track = new TrackBar();
            _track.Minimum = CardLayoutPreferences.MinLevel;
            _track.Maximum = CardLayoutPreferences.MaxLevel;
            _track.TickFrequency = 1;
            _track.SmallChange = 1;
            _track.LargeChange = 1;
            _track.TickStyle = TickStyle.None;
            _track.AutoSize = false;
            _track.Width = 104;
            _track.Height = 24;
            _track.BackColor = ManagerTheme.PageBackground;
            _track.AccessibleName = "缩略图大小";
            _track.AccessibleDescription = "向左缩略图更小、每行更多；向右缩略图更大、每行更少。修改后立即保存。";
            _track.Value = CardLayoutPreferences.Level;
            _lblPerRow = ManagerTheme.MakeLabel("每行 — 个", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblPerRow.AutoSize = false;
            _lblPerRow.TextAlign = ContentAlignment.MiddleRight;
            this.Controls.Add(_track);
            this.Controls.Add(_lblPerRow);

            _track.ValueChanged += delegate
            {
                int level = Math.Max(CardLayoutPreferences.MinLevel, Math.Min(CardLayoutPreferences.MaxLevel, _track.Value));
                if (ManagerStore.Data != null && ManagerStore.Data.Options != null)
                {
                    try
                    {
                        ManagerStore.Data.Options.CardSizeLevel = level;
                        ManagerStore.Save();
                    }
                    catch { }
                }
                EventHandler h = LevelChanged;
                if (h != null) h(this, EventArgs.Empty);
            };
            this.Resize += delegate { LayoutControls(); };
            LayoutControls();
        }

        public void SetPerRow(int count)
        {
            _lblPerRow.Text = count <= 0 ? "每行 — 个" : ("每行 " + count + " 个");
        }

        private void LayoutControls()
        {
            if (_track == null || _lblPerRow == null) return;
            int right = Math.Max(0, this.ClientSize.Width - 2);
            _lblPerRow.Size = new Size(84, 22);
            _lblPerRow.Location = new Point(right - 84, 6);
            right = _lblPerRow.Left - 2;
            _lblBig.Location = new Point(right - _lblBig.PreferredWidth, 9);
            right = _lblBig.Left - 1;
            _track.Location = new Point(right - _track.Width, 5);
            right = _track.Left - 1;
            _lblSmall.Location = new Point(right - _lblSmall.PreferredWidth, 9);
            right = _lblSmall.Left - 4;
            _lblCaption.Location = new Point(right - _lblCaption.PreferredWidth, 9);
            right = _lblCaption.Left - 6;
            if (_lblHint.Visible)
            {
                _lblHint.Location = new Point(0, 8);
                _lblHint.Size = new Size(Math.Max(0, right - 12), 18);
            }
            _leftHost.Location = new Point(4, 0);
            _leftHost.Size = new Size(Math.Max(0, right - 12), this.Height);
        }
    }
}
