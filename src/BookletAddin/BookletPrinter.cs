using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Printing;
using System.Linq;
using System.Windows.Forms;

namespace BookletAddin
{
    public enum DuplexMode { ShortEdge, LongEdge, Manual }

    public static class BookletPrinter
    {
        private const float PadMm = Imposition.PadMm;
        private const float PrintDpi = 220f;

        /// <param name="mode">ShortEdge/LongEdge = הדפסה דו-צדדית אוטומטית; Manual = שני מעברים (מדפסת חד-צדדית)</param>
        public static void Print(PdfSource pdf, PaperInfo paper, DuplexMode mode, string printerName,
                                 int copies, IWin32Window owner)
        {
            var layout = Imposition.Impose(pdf.PageCount);

            var probe = new PrinterSettings();
            if (!string.IsNullOrEmpty(printerName)) probe.PrinterName = printerName;
            if (!probe.IsValid) throw new InvalidOperationException("המדפסת שנבחרה אינה זמינה.");

            Log.Info("Print: printer=" + probe.PrinterName + " CanDuplex(reported)=" + probe.CanDuplex + " mode=" + mode);

            // לא מסתמכים על CanDuplex: דרייברים רבים מדווחים false למרות שהמדפסת תומכת.
            // המשתמש בוחר במפורש, וההגדרה נשלחת לדרייבר בכל מקרה.
            if (mode != DuplexMode.Manual)
            {
                PrintSides(pdf, paper, layout.Sides, probe.PrinterName, copies,
                           mode == DuplexMode.ShortEdge ? Duplex.Horizontal : Duplex.Vertical, "חוברת");
                return;
            }

            // מצב ידני: קודם כל החזיתות, אחר כך הגבים בסדר הפוך
            var fronts = layout.Sides.Where(s => s.IsFront).OrderBy(s => s.Sheet).ToList();
            var backs = layout.Sides.Where(s => !s.IsFront).OrderByDescending(s => s.Sheet).ToList();

            PrintSides(pdf, paper, fronts, probe.PrinterName, 1, Duplex.Simplex, "חוברת - חזיתות");
            var r = MessageBox.Show(owner,
                "הדפסה ידנית דו-צדדית.\n\nהחזיתות הודפסו. קח את כל הערימה, הפוך אותה והחזר למגש ההזנה, ולחץ אישור להדפסת הגבים.",
                "הדפס חוברת", MessageBoxButtons.OKCancel, MessageBoxIcon.Information,
                MessageBoxDefaultButton.Button1, MessageBoxOptions.RtlReading | MessageBoxOptions.RightAlign);
            if (r != DialogResult.OK) return;
            PrintSides(pdf, paper, backs, probe.PrinterName, 1, Duplex.Simplex, "חוברת - גבים");
        }

        private static void PrintSides(PdfSource pdf, PaperInfo paper, List<BookletSide> sides, string printer,
                                       int copies, Duplex duplex, string docName)
        {
            int idx = 0;
            using (var doc = new PrintDocument())
            {
                doc.DocumentName = docName;
                doc.PrinterSettings.PrinterName = printer;
                doc.PrinterSettings.Copies = (short)Math.Max(1, copies);
                doc.PrinterSettings.Collate = true;
                try { doc.PrinterSettings.Duplex = duplex; }
                catch (Exception ex) { Log.Write(ex); }

                doc.DefaultPageSettings.Landscape = true;
                doc.DefaultPageSettings.Margins = new Margins(0, 0, 0, 0);
                doc.DefaultPageSettings.PaperSize = FindPaper(doc.PrinterSettings, paper);
                doc.OriginAtMargins = false;

                doc.PrintPage += (s, e) =>
                {
                    DrawSide(e.Graphics, e.PageSettings, pdf, paper, sides[idx]);
                    idx++;
                    e.HasMorePages = idx < sides.Count;
                };
                doc.Print();
            }
        }

        private static System.Drawing.Printing.PaperSize FindPaper(PrinterSettings ps, PaperInfo paper)
        {
            foreach (System.Drawing.Printing.PaperSize p in ps.PaperSizes)
                if (p.Kind == paper.Kind) return p;

            // גודל מותאם (במצב לאורך; Landscape=true מסובב אותו)
            return new System.Drawing.Printing.PaperSize("Booklet",
                (int)Math.Round(paper.HeightMm / 25.4 * 100), (int)Math.Round(paper.WidthMm / 25.4 * 100));
        }

        private static void DrawSide(Graphics g, PageSettings ps, PdfSource pdf, PaperInfo paper, BookletSide side)
        {
            g.PageUnit = GraphicsUnit.Millimeter;
            g.ResetTransform();
            // הראשית של Graphics היא פינת האזור הניתן להדפסה, לא פינת הנייר
            g.TranslateTransform(-ps.HardMarginX * 0.254f, -ps.HardMarginY * 0.254f);
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.SmoothingMode = SmoothingMode.HighQuality;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;

            float w = (float)paper.WidthMm, h = (float)paper.HeightMm, half = w / 2f;
            DrawPdfPage(g, pdf, side.Left,  new RectangleF(PadMm,        PadMm, half - 2 * PadMm, h - 2 * PadMm));
            DrawPdfPage(g, pdf, side.Right, new RectangleF(half + PadMm, PadMm, half - 2 * PadMm, h - 2 * PadMm));
        }

        private static void DrawPdfPage(Graphics g, PdfSource pdf, int pageNo, RectangleF cell)
        {
            if (pageNo > pdf.PageCount) return;
            var size = pdf.PageSizeMm(pageNo - 1);
            float k = Math.Min(cell.Width / size.Width, cell.Height / size.Height);
            float wMm = size.Width * k, hMm = size.Height * k;
            var dst = new RectangleF(cell.X + (cell.Width - wMm) / 2, cell.Y + (cell.Height - hMm) / 2, wMm, hMm);

            int wPx = (int)Math.Round(wMm / 25.4f * PrintDpi), hPx = (int)Math.Round(hMm / 25.4f * PrintDpi);
            using (var img = pdf.Render(pageNo - 1, wPx, hPx, PrintDpi))
                g.DrawImage(img, dst);
        }
    }
}
