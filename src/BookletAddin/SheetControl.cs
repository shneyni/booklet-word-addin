using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace BookletAddin
{
    /// <summary>מצייר צד אחד של גיליון: שני עמודים זה לצד זה וקו קיפול באמצע.</summary>
    public sealed class SheetControl : Control
    {
        public const float PadMm = 4f; // שוליים בטוחים, כמו ב-PAD_MM בתוסף כרום

        private PaperInfo _paper = Papers.All[0];
        public BookletSide Side;
        public int PageCount;
        public Func<int, Bitmap> GetThumb; // אינדקס מבוסס 0, מחזיר null אם עוד לא מורנדר

        public SheetControl()
        {
            DoubleBuffered = true;
            ResizeRedraw = true;
            RightToLeft = RightToLeft.No; // הציור עצמו קובע מה שמאל ומה ימין
        }

        public PaperInfo Paper
        {
            get { return _paper; }
            set
            {
                _paper = value;
                Height = (int)Math.Round(Width * _paper.HeightMm / _paper.WidthMm);
                Invalidate();
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.InterpolationMode = InterpolationMode.HighQualityBilinear;
            g.Clear(Parent != null ? Parent.BackColor : SystemColors.Control);
            if (Side == null) return;

            var sheet = new RectangleF(0.5f, 0.5f, Width - 2, Height - 2);
            g.FillRectangle(Brushes.White, sheet);
            g.DrawRectangle(Pens.Gray, sheet.X, sheet.Y, sheet.Width, sheet.Height);

            float pxPerMm = sheet.Width / (float)_paper.WidthMm;
            float pad = PadMm * pxPerMm;
            float half = sheet.Width / 2f;

            DrawPage(g, Side.Left,  new RectangleF(sheet.X + pad,        sheet.Y + pad, half - 2 * pad, sheet.Height - 2 * pad));
            DrawPage(g, Side.Right, new RectangleF(sheet.X + half + pad, sheet.Y + pad, half - 2 * pad, sheet.Height - 2 * pad));

            using (var dash = new Pen(Color.Silver) { DashStyle = DashStyle.Dash })
                g.DrawLine(dash, sheet.X + half, sheet.Y, sheet.X + half, sheet.Bottom);
        }

        private void DrawPage(Graphics g, int pageNo, RectangleF cell)
        {
            if (pageNo > PageCount) return; // עמוד ריק (השלמה לכפולה של 4)

            var bmp = GetThumb == null ? null : GetThumb(pageNo - 1);
            if (bmp == null)
            {
                using (var f = new Font("Segoe UI", 9f))
                    g.DrawString("…", f, Brushes.Gray, cell.X + cell.Width / 2 - 6, cell.Y + cell.Height / 2 - 8);
                return;
            }

            float k = Math.Min(cell.Width / bmp.Width, cell.Height / bmp.Height);
            float w = bmp.Width * k, h = bmp.Height * k;
            var dst = new RectangleF(cell.X + (cell.Width - w) / 2, cell.Y + (cell.Height - h) / 2, w, h);
            g.DrawImage(bmp, dst);
            g.DrawRectangle(Pens.LightGray, dst.X, dst.Y, dst.Width, dst.Height);

            using (var f = new Font("Segoe UI", 7f))
                g.DrawString(pageNo.ToString(), f, Brushes.DimGray, dst.X + 2, dst.Bottom - 12);
        }
    }
}
