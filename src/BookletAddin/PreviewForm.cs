using System;
using System.Drawing;
using System.Drawing.Printing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace BookletAddin
{
    public sealed class PreviewForm : Form
    {
        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);

        private readonly PdfSource _pdf;
        private BookControl _book;
        private DropdownButton _paper, _flip, _printer, _copies;
        private FlatButton _print, _close, _prev, _next;
        private CenterText _info;
        private Panel _top, _nav;
        private readonly ToolTip _tips = new ToolTip();

        public PreviewForm(PdfSource pdf)
        {
            _pdf = pdf;
            Text = "הדפס חוברת";
            AutoScaleMode = AutoScaleMode.None;
            BackColor = Theme.Bg;
            ForeColor = Theme.Text;
            Font = Theme.Ui(10f);
            ShowIcon = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(Theme.S(1180), Theme.S(800));
            MinimumSize = new Size(Theme.S(1060), Theme.S(620));

            BuildUi();
            LoadSettings();
            AttachHandlers();
            LayoutTop();
            LayoutNav();
            UpdateNav();
        }

        // ---------- בניית הממשק ----------
        private void BuildUi()
        {
            _top = new Panel { Dock = DockStyle.Top, Height = Theme.S(72), BackColor = Theme.Bg };
            _nav = new Panel { Dock = DockStyle.Bottom, Height = Theme.S(84), BackColor = Theme.Bg };
            _book = new BookControl(_pdf) { Dock = DockStyle.Fill };

            int h = Theme.S(38);
            _paper = new DropdownButton { Prefix = "נייר", Height = h, Items = Papers.All.Select(p => p.Label).ToArray() };
            _flip = new DropdownButton { Prefix = "דו-צדדי", Height = h, Items = new[] { "הפיכה בצד הקצר", "הפיכה בצד הארוך" } };
            _printer = new DropdownButton
            {
                Prefix = "מדפסת", Height = h, MaxWidth = Theme.S(300),
                Items = PrinterSettings.InstalledPrinters.Cast<string>().ToArray()
            };
            _copies = new DropdownButton { Prefix = "עותקים", Height = h, Items = Enumerable.Range(1, 20).Select(i => i.ToString()).ToArray() };

            _print = new FlatButton { Kind = ButtonKind.Accent, Text = "הדפס", Glyph = "\uE749", Height = h, Width = Theme.S(120) };
            _close = new FlatButton { Text = "סגור", Height = h, Width = Theme.S(84) };

            int nb = Theme.S(44);
            _prev = new FlatButton { Kind = ButtonKind.Icon, Glyph = "\uE76C", Size = new Size(nb, nb) }; // ›  קודם (ימין)
            _next = new FlatButton { Kind = ButtonKind.Icon, Glyph = "\uE76B", Size = new Size(nb, nb) }; // ‹  הבא (שמאל)
            _info = new CenterText();
            _tips.SetToolTip(_prev, "הפתיחה הקודמת");
            _tips.SetToolTip(_next, "הפתיחה הבאה");

            _top.Controls.AddRange(new Control[] { _paper, _flip, _printer, _copies, _print, _close });
            _nav.Controls.AddRange(new Control[] { _prev, _next, _info });

            Controls.Add(_book);
            Controls.Add(_nav);
            Controls.Add(_top);
        }

        private void LoadSettings()
        {
            _paper.SelectedIndex = Array.IndexOf(Papers.All, Papers.ByKey(Settings.Get("paper", "A4")));
            _flip.SelectedIndex = Settings.Get("flip", "short") == "long" ? 1 : 0;

            string def = new PrinterSettings().PrinterName;
            string saved = Settings.Get("printer", def);
            int i = Array.IndexOf(_printer.Items, saved);
            if (i < 0) i = Array.IndexOf(_printer.Items, def);
            if (i < 0 && _printer.Items.Length > 0) i = 0;
            _printer.SelectedIndex = i;
            _copies.SelectedIndex = 0;
            _book.Paper = SelectedPaper;
        }

        private void AttachHandlers()
        {
            _paper.SelectedIndexChanged += (s, e) => { Settings.Set("paper", SelectedPaper.Key); _book.Paper = SelectedPaper; UpdateNav(); };
            _flip.SelectedIndexChanged += (s, e) => Settings.Set("flip", ShortEdge ? "short" : "long");
            _printer.SelectedIndexChanged += (s, e) => Settings.Set("printer", _printer.SelectedText ?? "");

            foreach (var c in new Control[] { _paper, _flip, _printer, _copies }) c.SizeChanged += (s, e) => LayoutTop();
            _top.Resize += (s, e) => LayoutTop();
            _nav.Resize += (s, e) => LayoutNav();

            _prev.Click += (s, e) => _book.Prev();
            _next.Click += (s, e) => _book.Next();
            _book.SpreadChanged += (s, e) => UpdateNav();
            _print.Click += (s, e) => DoPrint();
            _close.Click += (s, e) => Close();
            Shown += (s, e) => _book.Focus();
        }

        private PaperInfo SelectedPaper { get { return Papers.All[Math.Max(0, _paper.SelectedIndex)]; } }
        private bool ShortEdge { get { return _flip.SelectedIndex != 1; } }

        // ---------- סידור ידני (פיזי, ימין לשמאל) ----------
        private void LayoutTop()
        {
            int pad = Theme.S(20), gap = Theme.S(8), h = Theme.S(38);
            int y = (_top.Height - h) / 2;
            int x = _top.Width - pad;
            foreach (var c in new Control[] { _paper, _flip, _printer, _copies })
            {
                c.Top = y;
                x -= c.Width;
                c.Left = x;
                x -= gap;
            }
            _print.SetBounds(pad, y, Theme.S(120), h);
            _close.SetBounds(pad + Theme.S(120) + gap, y, Theme.S(84), h);
        }

        private void LayoutNav()
        {
            int pad = Theme.S(32), b = _prev.Width;
            int y = (_nav.Height - b) / 2;
            _prev.SetBounds(_nav.Width - pad - b, y, b, b);
            _next.SetBounds(pad, y, b, b);
            int left = _next.Right + Theme.S(16), right = _prev.Left - Theme.S(16);
            _info.SetBounds(left, 0, Math.Max(10, right - left), _nav.Height);
        }

        private void UpdateNav()
        {
            _prev.Enabled = _book.CanPrev;
            _next.Enabled = _book.CanNext;
            int sheets = _book.PaddedPages / 4, blanks = _book.PaddedPages - _book.TotalPages;
            string sub = sheets + (sheets == 1 ? " גיליון" : " גיליונות") + " להדפסה" +
                         (blanks > 0 ? " · " + blanks + (blanks == 1 ? " עמוד ריק להשלמה" : " עמודים ריקים להשלמה") : "");
            _info.Set(_book.Describe(), sub);
        }

        // ---------- מקלדת ----------
        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            switch (keyData)
            {
                case Keys.Left: case Keys.PageDown: _book.Next(); return true;   // חוברת עברית: שמאל = קדימה
                case Keys.Right: case Keys.PageUp: _book.Prev(); return true;
                case Keys.Home: _book.Spread = 0; return true;
                case Keys.End: _book.Spread = _book.SpreadCount - 1; return true;
                case Keys.Escape: Close(); return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        // ---------- הדפסה ----------
        private void DoPrint()
        {
            if (string.IsNullOrEmpty(_printer.SelectedText)) { MessageBox.Show(this, "לא נבחרה מדפסת.", Text); return; }
            _print.Enabled = false;
            try
            {
                BookletPrinter.Print(_pdf, SelectedPaper, ShortEdge, _printer.SelectedText, _copies.SelectedIndex + 1, this);
            }
            catch (Exception ex)
            {
                Log.Write(ex);
                MessageBox.Show(this, "ההדפסה נכשלה:\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error,
                    MessageBoxDefaultButton.Button1, MessageBoxOptions.RtlReading | MessageBoxOptions.RightAlign);
            }
            finally { _print.Enabled = true; }
        }

        // ---------- מראה Windows 11 ----------
        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            try
            {
                int dark = Theme.Dark ? 1 : 0;
                DwmSetWindowAttribute(Handle, 20, ref dark, 4);       // שורת כותרת כהה
                int round = 2;
                DwmSetWindowAttribute(Handle, 33, ref round, 4);      // פינות מעוגלות
                int cap = Theme.Bg.R | (Theme.Bg.G << 8) | (Theme.Bg.B << 16);
                DwmSetWindowAttribute(Handle, 35, ref cap, 4);        // צבע שורת הכותרת = צבע הרקע
                int txt = Theme.Text.R | (Theme.Text.G << 8) | (Theme.Text.B << 16);
                DwmSetWindowAttribute(Handle, 36, ref txt, 4);
            }
            catch { }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) _tips.Dispose();
            base.Dispose(disposing);
        }
    }
}
