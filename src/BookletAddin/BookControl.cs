using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace BookletAddin
{
    /// <summary>
    /// חוברת פתוחה: כל "פתיחה" מציגה שני עמודים זה לצד זה (כריכה מימין, כמו חוברת בעברית).
    /// פתיחה 0 = הכריכה הקדמית (עמוד 1), האחרונה = הכריכה האחורית. עמודים מעבר לכמות האמיתית = ריקים (השלמה לכפולה של 4).
    /// </summary>
    internal sealed class BookControl : Control
    {
        private struct Geo { public float PageW, PageH, Top, Cx; }

        private readonly PdfSource _pdf;
        private readonly int _count;   // עמודים אמיתיים
        private readonly int _n;       // אחרי השלמה לכפולה של 4
        private int _spread;
        private PaperInfo _paper = Papers.All[0];

        private readonly Dictionary<int, Image> _cache = new Dictionary<int, Image>();
        private long _cacheKey;
        private CancellationTokenSource _cts;
        private Task _task;
        private readonly System.Windows.Forms.Timer _resizeTimer = new System.Windows.Forms.Timer { Interval = 120 };
        private readonly Font _numFont = Theme.Ui(9f);

        public event EventHandler SpreadChanged;

        public BookControl(PdfSource pdf)
        {
            _pdf = pdf;
            _count = pdf.PageCount;
            _n = (Math.Max(_count, 1) + 3) / 4 * 4;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
            TabStop = true;
            BackColor = Theme.Bg;
            _resizeTimer.Tick += (s, e) => { _resizeTimer.Stop(); Render(); };
        }

        public int SpreadCount { get { return _n / 2 + 1; } }
        public bool CanNext { get { return _spread < SpreadCount - 1; } }
        public bool CanPrev { get { return _spread > 0; } }
        public int TotalPages { get { return _count; } }
        public int PaddedPages { get { return _n; } }

        public int Spread
        {
            get { return _spread; }
            set
            {
                int v = Math.Max(0, Math.Min(SpreadCount - 1, value));
                if (v == _spread) return;
                _spread = v;
                Invalidate();
                Render();
                var h = SpreadChanged;
                if (h != null) h(this, EventArgs.Empty);
            }
        }

        public void Next() { Spread = _spread + 1; }
        public void Prev() { Spread = _spread - 1; }

        public PaperInfo Paper
        {
            set { _paper = value; ClearCache(); Invalidate(); Render(); }
        }

        /// <summary>right/left = מספרי עמודים בפתיחה (0 = אין).</summary>
        private void PagesOf(int s, out int right, out int left)
        {
            right = 0; left = 0;
            if (s == 0) right = 1;                      // כריכה קדמית
            else if (s == _n / 2) left = _n;            // כריכה אחורית
            else { right = 2 * s; left = 2 * s + 1; }   // בחוברת מימין לשמאל: הזוגי מימין
        }

        public string Describe()
        {
            int r, l; PagesOf(_spread, out r, out l);
            if (_spread == 0) return "הכריכה הקדמית";
            if (_spread == _n / 2) return "הכריכה האחורית";
            var real = new List<int>();
            if (l != 0 && l <= _count) real.Add(l);
            if (r != 0 && r <= _count) real.Add(r);
            real.Sort();
            if (real.Count == 0) return "עמודים ריקים (השלמה)";
            if (real.Count == 1) return "עמוד " + real[0] + " מתוך " + _count;
            return "עמודים " + real[0] + "–" + real[1] + " מתוך " + _count;
        }

        // ---------- גאומטריה ----------
        private Geo Compute()
        {
            float ratio = (float)((_paper.WidthMm / 2.0) / _paper.HeightMm); // עמוד = חצי גיליון
            float marginX = Theme.S(40), marginTop = Theme.S(16), labelH = Theme.S(30);
            float availW = Math.Max(10, Width - 2 * marginX);
            float availH = Math.Max(10, Height - marginTop - labelH);
            float h = Math.Min(availH, availW / 2f / ratio);
            return new Geo { PageH = h, PageW = h * ratio, Top = marginTop + (availH - h) / 2f, Cx = Width / 2f };
        }

        private RectangleF Inner(Geo geo, float x)
        {
            float pad = Imposition.PadMm * geo.PageW / (float)(_paper.WidthMm / 2.0);
            return new RectangleF(x + pad, geo.Top + pad, geo.PageW - 2 * pad, geo.PageH - 2 * pad);
        }

        private SizeF FitSize(int page, RectangleF inner)
        {
            var mm = _pdf.PageSizeMm(page - 1);
            float k = Math.Min(inner.Width / mm.Width, inner.Height / mm.Height);
            return new SizeF(mm.Width * k, mm.Height * k);
        }

        private static long KeyOf(Geo g) { return (long)(g.PageW * 10) * 100000L + (long)(g.PageH * 10); }

        // ---------- רינדור ברקע ----------
        private void ClearCache()
        {
            lock (_cache) { foreach (var im in _cache.Values) im.Dispose(); _cache.Clear(); _cacheKey = 0; }
        }

        private void Render()
        {
            if (!IsHandleCreated || Width < 100 || Height < 100 || _count == 0) return;
            var geo = Compute();
            long key = KeyOf(geo);

            var wanted = new List<int>();
            foreach (int s in new[] { _spread, _spread + 1, _spread - 1 })
            {
                if (s < 0 || s >= SpreadCount) continue;
                int r, l; PagesOf(s, out r, out l);
                if (r != 0 && r <= _count && !wanted.Contains(r)) wanted.Add(r);
                if (l != 0 && l <= _count && !wanted.Contains(l)) wanted.Add(l);
            }

            var jobs = new List<KeyValuePair<int, Size>>();
            lock (_cache)
            {
                if (key != _cacheKey) { foreach (var im in _cache.Values) im.Dispose(); _cache.Clear(); _cacheKey = key; }
                foreach (var k in _cache.Keys.Where(k => !wanted.Contains(k)).ToList()) { _cache[k].Dispose(); _cache.Remove(k); }
                foreach (int p in wanted)
                {
                    if (_cache.ContainsKey(p)) continue;
                    var fit = FitSize(p, Inner(geo, 0));
                    jobs.Add(new KeyValuePair<int, Size>(p, new Size(Math.Max(1, (int)Math.Round(fit.Width)), Math.Max(1, (int)Math.Round(fit.Height)))));
                }
            }
            if (jobs.Count == 0) return;

            if (_cts != null) _cts.Cancel();
            _cts = new CancellationTokenSource();
            var token = _cts.Token;

            _task = Task.Run(() =>
            {
                foreach (var j in jobs)
                {
                    if (token.IsCancellationRequested) return;
                    Image img;
                    try
                    {
                        float dpi = j.Value.Width / (_pdf.PageSizeMm(j.Key - 1).Width / 25.4f);
                        img = _pdf.Render(j.Key - 1, j.Value.Width, j.Value.Height, dpi);
                    }
                    catch { return; }

                    lock (_cache)
                    {
                        if (token.IsCancellationRequested || _cacheKey != key) { img.Dispose(); return; }
                        Image old;
                        if (_cache.TryGetValue(j.Key, out old)) old.Dispose();
                        _cache[j.Key] = img;
                    }
                    try { BeginInvoke((Action)(() => { if (!IsDisposed) Invalidate(); })); }
                    catch (InvalidOperationException) { return; }
                }
            }, token);
        }

        // ---------- ציור ----------
        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.Clear(Theme.Bg);
            if (Width < 100 || Height < 100) return;

            var geo = Compute();
            int r, l; PagesOf(_spread, out r, out l);
            if (r != 0 && l != 0)
            {
                DrawPage(g, geo, geo.Cx, r, +1);               // ימין: הכריכה (השדרה) בשמאל העמוד
                DrawPage(g, geo, geo.Cx - geo.PageW, l, -1);   // שמאל: השדרה בימין העמוד
            }
            else
            {
                DrawPage(g, geo, geo.Cx - geo.PageW / 2f, r != 0 ? r : l, 0);
            }
        }

        private void DrawPage(Graphics g, Geo geo, float x, int pageNo, int spine)
        {
            var page = new RectangleF(x, geo.Top, geo.PageW, geo.PageH);

            // צל רך
            for (int i = 10; i >= 1; i--)
            {
                using (var b = new SolidBrush(Color.FromArgb(Theme.Dark ? 16 : 9, 0, 0, 0)))
                {
                    var s = RectangleF.Inflate(page, i * 1.2f, i * 1.2f);
                    s.Offset(0, i * 0.9f);
                    g.FillRectangle(b, s);
                }
            }

            g.FillRectangle(Brushes.White, page);

            if (pageNo <= _count)
            {
                var inner = Inner(geo, x);
                var fit = FitSize(pageNo, inner);
                var dst = new RectangleF(inner.X + (inner.Width - fit.Width) / 2f, inner.Y + (inner.Height - fit.Height) / 2f, fit.Width, fit.Height);
                bool drawn = false;
                lock (_cache)
                {
                    Image img;
                    if (_cache.TryGetValue(pageNo, out img)) { g.DrawImage(img, dst); drawn = true; }
                }
                if (!drawn)
                    TextRenderer.DrawText(g, "…", _numFont, Rectangle.Round(page), Color.Gray,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            }

            // הצללה בקפל החוברת
            if (spine != 0)
            {
                float sw = Math.Max(4f, geo.PageW * 0.08f);
                var sr = spine > 0 ? new RectangleF(page.X, page.Y, sw, page.Height)
                                   : new RectangleF(page.Right - sw, page.Y, sw, page.Height);
                var c1 = Color.FromArgb(spine > 0 ? 70 : 0, 0, 0, 0);
                var c2 = Color.FromArgb(spine > 0 ? 0 : 70, 0, 0, 0);
                using (var lg = new LinearGradientBrush(sr, c1, c2, LinearGradientMode.Horizontal))
                    g.FillRectangle(lg, sr);
            }

            using (var pen = new Pen(Color.FromArgb(70, 128, 128, 128)))
                g.DrawRectangle(pen, page.X, page.Y, page.Width, page.Height);

            // מספר עמוד
            var label = new Rectangle((int)page.X, (int)(page.Bottom + Theme.S(8)), (int)page.Width, Theme.S(20));
            TextRenderer.DrawText(g, pageNo <= _count ? pageNo.ToString() : "ריק", _numFont, label, Theme.SubText,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.Top | TextFormatFlags.NoPadding | TextFormatFlags.RightToLeft);
        }

        // ---------- קלט ----------
        protected override void OnMouseMove(MouseEventArgs e)
        {
            bool forward = e.X < Width / 2;   // בחוברת עברית: שמאל = קדימה
            Cursor = (forward ? CanNext : CanPrev) ? Cursors.Hand : Cursors.Default;
            base.OnMouseMove(e);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            Focus();
            if (e.Button == MouseButtons.Left)
            {
                if (e.X < Width / 2) Next(); else Prev();
            }
            base.OnMouseDown(e);
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            if (e.Delta < 0) Next(); else if (e.Delta > 0) Prev();
            base.OnMouseWheel(e);
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            Invalidate();
            _resizeTimer.Stop();
            _resizeTimer.Start();
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            Render();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _resizeTimer.Stop();
                _resizeTimer.Dispose();
                if (_cts != null) _cts.Cancel();
                try { if (_task != null) _task.Wait(1500); } catch { }
                ClearCache();
                _numFont.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
