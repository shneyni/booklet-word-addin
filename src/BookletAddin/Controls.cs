using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace BookletAddin
{
    internal enum ButtonKind { Subtle, Accent, Icon }

    /// <summary>כפתור שטוח עם פינות מעוגלות, בסגנון Fluent.</summary>
    internal class FlatButton : Control
    {
        private static readonly TextFormatFlags TF =
            TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix | TextFormatFlags.VerticalCenter |
            TextFormatFlags.Left | TextFormatFlags.SingleLine;

        public ButtonKind Kind = ButtonKind.Subtle;
        public string Glyph;          // אייקון בצד הימני של הטקסט (כיוון הקריאה בעברית)
        public string TrailingGlyph;  // אייקון בצד שמאל (למשל חץ של רשימה)
        public int Radius = 6;

        protected readonly Font IconFont = new Font(Theme.IconFont, 11f, GraphicsUnit.Point);
        protected readonly Font SmallIcon = new Font(Theme.IconFont, 8f, GraphicsUnit.Point);
        private bool _hover, _down;

        public FlatButton()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            SetStyle(ControlStyles.Selectable, false); // הפוקוס נשאר על התצוגה, כדי שהחצים והגלגלת יעבדו
            Cursor = Cursors.Hand;
            BackColor = Theme.Bg;
            Font = Theme.Ui(10f);
            Size = new Size(Theme.S(96), Theme.S(36));
        }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; _down = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { if (e.Button == MouseButtons.Left) { _down = true; Invalidate(); } base.OnMouseDown(e); }
        protected override void OnMouseUp(MouseEventArgs e) { _down = false; Invalidate(); base.OnMouseUp(e); }
        protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }
        protected override void OnTextChanged(EventArgs e) { Invalidate(); base.OnTextChanged(e); }

        private void GetColors(out Color fill, out Color fore, out Color border)
        {
            border = Color.Transparent;
            if (Kind == ButtonKind.Accent)
            {
                fill = !Enabled ? Theme.Mix(Theme.Accent, Theme.Bg, 0.6f)
                     : _down ? Theme.AccentPressed : _hover ? Theme.AccentHover : Theme.Accent;
                fore = Theme.AccentText;
            }
            else
            {
                fill = !Enabled ? Theme.Bg : _down ? Theme.SurfacePressed : _hover ? Theme.SurfaceHover : Theme.Surface;
                fore = Enabled ? Theme.Text : Theme.Mix(Theme.SubText, Theme.Bg, 0.4f);
                border = Theme.Border;
            }
        }

        protected int MeasureW(string s, Font f, bool rtl)
        {
            var flags = TF | (rtl ? TextFormatFlags.RightToLeft : TextFormatFlags.Left);
            return TextRenderer.MeasureText(s, f, new Size(int.MaxValue, int.MaxValue), flags).Width;
        }

        /// <summary>רוחב טבעי לפי התוכן.</summary>
        protected int NaturalWidth()
        {
            int gap = Theme.S(8), w = 0, n = 0;
            if (!string.IsNullOrEmpty(TrailingGlyph)) { w += MeasureW(TrailingGlyph, SmallIcon, false); n++; }
            if (!string.IsNullOrEmpty(Text)) { w += MeasureW(Text, Font, true); n++; }
            if (!string.IsNullOrEmpty(Glyph)) { w += MeasureW(Glyph, IconFont, false); n++; }
            return w + gap * Math.Max(0, n - 1) + Theme.S(14) * 2;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : Theme.Bg);

            Color fill, fore, border;
            GetColors(out fill, out fore, out border);

            var rect = new Rectangle(0, 0, Width - 1, Height - 1);
            int radius = Kind == ButtonKind.Icon ? Height / 2 : Theme.S(Radius);
            using (var path = RoundRect(rect, radius))
            {
                using (var b = new SolidBrush(fill)) g.FillPath(b, path);
                if (border.A > 0) using (var p = new Pen(border)) g.DrawPath(p, path);
            }
            DrawContent(g, fore);
        }

        private void DrawContent(Graphics g, Color fore)
        {
            int pad = Theme.S(14), gap = Theme.S(8);
            bool hasT = !string.IsNullOrEmpty(TrailingGlyph);
            bool hasText = !string.IsNullOrEmpty(Text);
            bool hasG = !string.IsNullOrEmpty(Glyph);

            int tgw = hasT ? MeasureW(TrailingGlyph, SmallIcon, false) : 0;
            int gw = hasG ? MeasureW(Glyph, IconFont, false) : 0;
            int tw = hasText ? MeasureW(Text, Font, true) : 0;

            int n = (hasT ? 1 : 0) + (hasText ? 1 : 0) + (hasG ? 1 : 0);
            bool ellipsis = false;
            int avail = Width - 2 * pad - tgw - gw - gap * Math.Max(0, n - 1);
            if (hasText && avail > 0 && tw > avail) { tw = avail; ellipsis = true; }

            int total = tgw + tw + gw + gap * Math.Max(0, n - 1);
            int x = (Width - total) / 2;

            // משמאל לימין: [חץ] [טקסט] [אייקון]
            if (hasT)
            {
                TextRenderer.DrawText(g, TrailingGlyph, SmallIcon, new Rectangle(x, 0, tgw, Height), fore, TF);
                x += tgw + gap;
            }
            if (hasText)
            {
                var flags = TF | TextFormatFlags.RightToLeft | (ellipsis ? TextFormatFlags.EndEllipsis : 0);
                TextRenderer.DrawText(g, Text, Font, new Rectangle(x, 0, tw, Height), fore, flags);
                x += tw + gap;
            }
            if (hasG)
            {
                TextRenderer.DrawText(g, Glyph, IconFont, new Rectangle(x, 0, gw, Height), fore, TF);
            }
        }

        internal static GraphicsPath RoundRect(Rectangle r, int radius)
        {
            int d = Math.Max(1, Math.Min(radius * 2, Math.Min(r.Width, r.Height)));
            var p = new GraphicsPath();
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { IconFont.Dispose(); SmallIcon.Dispose(); }
            base.Dispose(disposing);
        }
    }

    /// <summary>כפתור שפותח רשימת בחירה (במקום ComboBox הישן).</summary>
    internal sealed class DropdownButton : FlatButton
    {
        public string Prefix = "";
        public int MaxWidth = 9999;
        private string[] _items = new string[0];
        private int _sel = -1;
        public event EventHandler SelectedIndexChanged;

        public DropdownButton() { TrailingGlyph = "\uE70D"; }

        public string[] Items
        {
            get { return _items; }
            set { _items = value ?? new string[0]; _sel = -1; UpdateText(); }
        }

        public int SelectedIndex
        {
            get { return _sel; }
            set
            {
                if (value == _sel) return;
                _sel = value;
                UpdateText();
                var h = SelectedIndexChanged;
                if (h != null) h(this, EventArgs.Empty);
            }
        }

        public string SelectedText { get { return _sel >= 0 && _sel < _items.Length ? _items[_sel] : null; } }

        private void UpdateText()
        {
            Text = Prefix + (SelectedText == null ? "" : ": " + SelectedText);
            Width = Math.Min(MaxWidth, Math.Max(Theme.S(90), NaturalWidth()));
        }

        protected override void OnClick(EventArgs e)
        {
            base.OnClick(e);
            ShowMenu();
        }

        private void ShowMenu()
        {
            var menu = new ContextMenuStrip
            {
                RightToLeft = RightToLeft.Yes,
                Renderer = new ToolStripProfessionalRenderer(new MenuColors()) { RoundedEdges = false },
                BackColor = Theme.Surface,
                ForeColor = Theme.Text,
                Font = Theme.Ui(10f),
                ShowImageMargin = false,
                ShowCheckMargin = true
            };
            for (int i = 0; i < _items.Length; i++)
            {
                var it = new ToolStripMenuItem(_items[i]) { Checked = i == _sel, Tag = i, ForeColor = Theme.Text, BackColor = Theme.Surface };
                it.Click += (s, a) => SelectedIndex = (int)((ToolStripMenuItem)s).Tag;
                menu.Items.Add(it);
            }
            menu.Closed += (s, a) => { try { BeginInvoke(new Action(menu.Dispose)); } catch { } };
            menu.Show(this, new Point(Width, Height + Theme.S(4)), ToolStripDropDownDirection.BelowLeft);
        }
    }

    internal sealed class MenuColors : ProfessionalColorTable
    {
        public MenuColors() { UseSystemColors = false; }
        public override Color ToolStripDropDownBackground { get { return Theme.Surface; } }
        public override Color ImageMarginGradientBegin { get { return Theme.Surface; } }
        public override Color ImageMarginGradientMiddle { get { return Theme.Surface; } }
        public override Color ImageMarginGradientEnd { get { return Theme.Surface; } }
        public override Color MenuBorder { get { return Theme.Border; } }
        public override Color MenuItemBorder { get { return Theme.SurfaceHover; } }
        public override Color MenuItemSelected { get { return Theme.SurfaceHover; } }
        public override Color MenuItemSelectedGradientBegin { get { return Theme.SurfaceHover; } }
        public override Color MenuItemSelectedGradientEnd { get { return Theme.SurfaceHover; } }
        public override Color MenuItemPressedGradientBegin { get { return Theme.SurfacePressed; } }
        public override Color MenuItemPressedGradientMiddle { get { return Theme.SurfacePressed; } }
        public override Color MenuItemPressedGradientEnd { get { return Theme.SurfacePressed; } }
        public override Color CheckBackground { get { return Theme.Accent; } }
        public override Color CheckSelectedBackground { get { return Theme.Accent; } }
        public override Color CheckPressedBackground { get { return Theme.Accent; } }
        public override Color SeparatorDark { get { return Theme.Border; } }
    }

    /// <summary>שתי שורות טקסט ממורכזות (כותרת + שורת משנה).</summary>
    internal sealed class CenterText : Control
    {
        public string Title = "", Sub = "";
        private readonly Font _f1 = Theme.Ui(11.5f, FontStyle.Bold);
        private readonly Font _f2 = Theme.Ui(9f);
        private const TextFormatFlags Flags =
            TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding |
            TextFormatFlags.NoPrefix | TextFormatFlags.RightToLeft | TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine;

        public CenterText()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);
            BackColor = Theme.Bg;
        }

        public void Set(string title, string sub) { Title = title; Sub = sub; Invalidate(); }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.Clear(Parent != null ? Parent.BackColor : Theme.Bg);
            int mid = Height / 2;
            TextRenderer.DrawText(e.Graphics, Title ?? "", _f1, new Rectangle(0, mid - Theme.S(24), Width, Theme.S(24)), Theme.Text, Flags);
            TextRenderer.DrawText(e.Graphics, Sub ?? "", _f2, new Rectangle(0, mid + Theme.S(2), Width, Theme.S(20)), Theme.SubText, Flags);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { _f1.Dispose(); _f2.Dispose(); }
            base.Dispose(disposing);
        }
    }
}
