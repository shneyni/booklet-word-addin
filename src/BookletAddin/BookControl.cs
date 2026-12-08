using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace BookletAddin
{
    /// <summary>
    /// חוברת פתוחה מימין לשמאל (השדרה בימין). פתיחה s: עמוד 2s מימין ועמוד 2s+1 משמאל.
    /// פתיחה 0 = הכריכה הקדמית (עמוד 1 לבדו), האחרונה = הכריכה האחורית. עמודים מעבר לכמות האמיתית = ריקים (השלמה לכפולה של 4).
    /// מעבר בין פתיחות סמוכות מונפש כהפיכת דף.
    /// </summary>
    internal sealed class BookControl : Control
    {
        private struct Geo { public float PageW, PageH, Top, Cx; }

        private const int FlipMs = 650;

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
        private readonly System.Windows.Forms.Timer _animTimer = new System.Windows.Forms.Timer { Interval = 15 };
        private readonly Stopwatch _sw = new Stopwatch();
        private bool _animating;
        private int _animFrom, _animTo;
        private readonly Font _numFont = Theme.Ui(9f);

        private readonly FlatButton _btnPrev, _btnNext;
        private readonly ToolTip _tips = new ToolTip();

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

            int nb = Theme.S(44);
            _btnPrev = new FlatButton { Kind = ButtonKind.Icon, Glyph = "\uE76C", Size = new Size(nb, nb) }; // › קודם (ימין)
            _btnNext = new FlatButton { Kind = ButtonKind.Icon, Glyph = "\uE76B", Size = new Size(nb, nb) }; // ‹ הבא (שמאל)
            _btnPrev.Click += (s, e) => Prev();
            _btnNext.Click += (s, e) => Next();
            Controls.Add(_btnPrev);
            Controls.Add(_btnNext);
            _tips.SetToolTip(_btnPrev, "הפתיחה הקודמת");
            _tips.SetToolTip(_btnNext, "הפתיחה הבאה");

            _resizeTimer.Tick += (s, e) => { _resizeTimer.Stop(); Render(); };
            _animTimer.Tick += (s, e) =>
            {
                if (_sw.ElapsedMilliseconds >= FlipMs) StopAnim();
                Invalidate();
            };
            UpdateButtons();
        }

        public int SpreadCount { get { return _n / 2 + 1; } }
        public bool CanNext { get { return _spread < SpreadCount - 1; } }
        public bool CanPrev { get { return _spread > 0; } }
        public int TotalPages { get { return _count; } }
        public int PaddedPages { get { return _n; } }

        public int Spread
        {
            get { return _spread; }
            set { SetSpread(value); }
        }

        public void Next() { SetSpread(_spread + 1); }
        public void Prev() { SetSpread(_spread - 1); }

        public PaperInfo Paper
        {
            set { _paper = value; ClearCache(); PositionButtons(); Invalidate(); Render(); }
        }

        private void SetSpread(int value)
        {
            int v = Math.Max(0, Math.Min(SpreadCount - 1, value));
            if (v == _spread) return;

            StopAnim(); // לחיצה נוספת באמצע הפיכה: מסיימים אותה מיד
            int from = _spread;
            _spread = v;
            if (Math.Abs(v - from) == 1 && IsHandleCreated && Visible && Width > 100)
            {
                _animFrom = from; _animTo = v; _animating = true;
                _sw.Restart();
                _animTimer.Start();
            }
            UpdateButtons();
            Invalidate();
            Render();
            var h = SpreadChanged;
            if (h != null) h(this, EventArgs.Empty);
        }

        private void StopAnim()
        {
            _animating = false;
            _animTimer.Stop();
            _sw.Reset();
        }

        private void UpdateButtons()
        {
            _btnPrev.Enabled = CanPrev;
            _btnNext.Enabled = CanNext;
        }

        /// <summary>הכפתורים בשני צידי החוברת, באמצע גובה העמודים.</summary>
        private void PositionButtons()
        {
            if (Width < 100 || Height < 100) return;
            var geo = Compute();
            int b = _btnPrev.Width;
            int y = (int)Math.Round(geo.Top + geo.PageH / 2f - b / 2f);
            _btnPrev.Location = new Point(Width - Theme.S(24) - b, y);
            _btnNext.Location = new Point(Theme.S(24), y);
        }

        // עמוד ימני = 2s, עמוד שמאלי = 2s+1 (0 = אין)
        private void PagesOf(int s, out int right, out int left)
        {
            right = (2 * s >= 1 && 2 * s <= _n) ? 2 * s : 0;
            left = (2 * s + 1 <= _n) ? 2 * s + 1 : 0;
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
            float marginX = Theme.S(104), marginTop = Theme.S(16), labelH = Theme.S(30);
            float availW = Math.Max(10, Width - 2 * marginX);
            float availH = Math.Max(10, Height - marginTop - labelH);
            float h = Math.Min(availH, availW / 2f / ratio);
            return new Geo { PageH = h, PageW = h * ratio, Top = marginTop + (availH - h) / 2f, Cx = Width / 2f };
        }

        /// <summary>היסט אופקי: כריכה בודדת ממורכזת בתצוגה.</summary>
        private float OffsetOf(int s, Geo geo)
        {
            int r, l; PagesOf(s, out r, out l);
            if (l != 0 && r == 0) return geo.PageW / 2f;   // כריכה קדמית (משמאל לשדרה)
            if (r != 0 && l == 0) return -geo.PageW / 2f;  // כריכה אחורית (מימין לשדרה)
            return 0f;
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
            g.InterpolationMode = _animating ? InterpolationMode.HighQualityBilinear : InterpolationMode.HighQualityBicubic;
            g.Clear(Theme.Bg);
            if (Width < 100 || Height < 100) return;

            var geo = Compute();
            if (_animating) PaintAnimation(g, geo); else PaintStatic(g, geo);
        }

        private void PaintStatic(Graphics g, Geo geo)
        {
            int r, l; PagesOf(_spread, out r, out l);
            float cx = geo.Cx + OffsetOf(_spread, geo);
            bool both = r != 0 && l != 0;
            if (r != 0) DrawPageAt(g, geo, cx, r, both ? +1 : 0, true);
            if (l != 0) DrawPageAt(g, geo, cx - geo.PageW, l, both ? -1 : 0, true);
        }

        /// <summary>הפיכת דף: העלה מסתובב סביב השדרה (כיווץ אופקי), ואז מופיע גבו בצד השני.</summary>
        private void PaintAnimation(Graphics g, Geo geo)
        {
            double p = Math.Min(1.0, _sw.ElapsedMilliseconds / (double)FlipMs);
            float e = (float)(p * p * (3 - 2 * p)); // האצה והאטה
            bool next = _animTo > _animFrom;
            int s = _animFrom;

            float cx = geo.Cx + OffsetOf(_animFrom, geo) * (1 - e) + OffsetOf(_animTo, geo) * e;

            int face1, face2, baseL, baseR;
            if (next) { face1 = 2 * s + 1; face2 = 2 * s + 2; baseL = 2 * s + 3; baseR = 2 * s; }
            else      { face1 = 2 * s;     face2 = 2 * s - 1; baseL = 2 * s + 1; baseR = 2 * s - 2; }

            bool baseLExists = baseL >= 1 && baseL <= _n;
            bool baseRExists = baseR >= 1 && baseR <= _n;
            DrawPageAt(g, geo, cx - geo.PageW, baseL, baseRExists ? -1 : 0, true);
            DrawPageAt(g, geo, cx, baseR, baseLExists ? +1 : 0, true);

            float f = (float)Math.Abs(Math.Cos(Math.PI * e));
            bool firstHalf = e < 0.5f;
            bool onLeft = (next && firstHalf) || (!next && !firstHalf);
            int page = firstHalf ? face1 : face2;
            float x = onLeft ? cx - geo.PageW : cx;

            DrawLeafShadow(g, geo, cx, onLeft, f, onLeft ? baseLExists : baseRExists);

            if (f < 0.004f) return;
            var state = g.Save();
            g.TranslateTransform(cx, 0);
            g.ScaleTransform(f, 1f);
            g.TranslateTransform(-cx, 0);
            DrawPageAt(g, geo, x, page, onLeft ? -1 : +1, false);
            using (var shade = new SolidBrush(Color.FromArgb((int)(100 * (1f - f)), 0, 0, 0)))
                g.FillRectangle(shade, x, geo.Top, geo.PageW, geo.PageH);
            g.Restore(state);
        }

        private void DrawLeafShadow(Graphics g, Geo geo, float cx, bool onLeft, float f, bool baseExists)
        {
            if (!baseExists) return;
            float intensity = 4f * f * (1f - f);
            if (intensity <= 0.02f) return;
            float sw = geo.PageW * 0.22f;
            RectangleF region, basePage;
            if (onLeft)
            {
                float xe = cx - geo.PageW * f;
                region = new RectangleF(xe - sw, geo.Top, sw, geo.PageH);
                basePage = new RectangleF(cx - geo.PageW, geo.Top, geo.PageW, geo.PageH);
            }
            else
            {
                float xe = cx + geo.PageW * f;
                region = new RectangleF(xe, geo.Top, sw, geo.PageH);
                basePage = new RectangleF(cx, geo.Top, geo.PageW, geo.PageH);
            }
            var clip = RectangleF.Intersect(region, basePage);
            if (clip.Width < 1f) return;
            int a = (int)(95 * intensity);
            var c0 = Color.FromArgb(0, 0, 0, 0);
            var c1 = Color.FromArgb(a, 0, 0, 0);
            using (var lg = new LinearGradientBrush(region, onLeft ? c0 : c1, onLeft ? c1 : c0, LinearGradientMode.Horizontal))
                g.FillRectangle(lg, clip);
        }

        /// <param name="spine">+1: השדרה בשמאל העמוד; -1: בימין העמוד; 0: אין</param>
        private void DrawPageAt(Graphics g, Geo geo, float x, int pageNo, int spine, bool label)
        {
            if (pageNo < 1 || pageNo > _n) return;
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

            if (label)
            {
                var lab = new Rectangle((int)page.X, (int)(page.Bottom + Theme.S(8)), (int)page.Width, Theme.S(20));
                TextRenderer.DrawText(g, pageNo <= _count ? pageNo.ToString() : "ריק", _numFont, lab, Theme.SubText,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.Top | TextFormatFlags.NoPadding | TextFormatFlags.RightToLeft);
            }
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
            PositionButtons();
            Invalidate();
            _resizeTimer.Stop();
            _resizeTimer.Start();
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            PositionButtons();
            Render();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _resizeTimer.Stop(); _resizeTimer.Dispose();
                _animTimer.Stop(); _animTimer.Dispose();
                if (_cts != null) _cts.Cancel();
                try { if (_task != null) _task.Wait(1500); } catch { }
                ClearCache();
                _numFont.Dispose();
                _tips.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
