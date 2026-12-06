using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using PdfiumViewer;

namespace BookletAddin
{
    /// <summary>עטיפה בטוחה-לשרשורים סביב PDFium. כל הגישה ל-PDFium מסונכרנת.</summary>
    public sealed class PdfSource : IDisposable
    {
        [DllImport("kernel32", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern IntPtr LoadLibrary(string path);

        private readonly object _gate = new object();
        private readonly PdfDocument _doc;
        private readonly List<SizeF> _sizes = new List<SizeF>(); // בנקודות (1/72 אינץ')

        static PdfSource()
        {
            // טעינה מראש של ה-DLL הנייטיבי המתאים לסוג התהליך (x86 או x64)
            try
            {
                var arch = IntPtr.Size == 8 ? "x64" : "x86";
                var h = LoadLibrary(Path.Combine(Connect.BaseDir, arch, "pdfium.dll"));
                if (h == IntPtr.Zero) Log.Info("pdfium load failed: " + arch + " err=" + Marshal.GetLastWin32Error());
            }
            catch (Exception ex) { Log.Write(ex); }
        }

        public PdfSource(byte[] pdfBytes)
        {
            _doc = PdfDocument.Load(new MemoryStream(pdfBytes));
            foreach (var s in _doc.PageSizes) _sizes.Add(s);
        }

        public int PageCount { get { return _sizes.Count; } }

        /// <summary>גודל עמוד במ"מ.</summary>
        public SizeF PageSizeMm(int index)
        {
            var s = _sizes[index];
            return new SizeF(s.Width / 72f * 25.4f, s.Height / 72f * 25.4f);
        }

        /// <summary>רינדור לגודל פיקסלים נתון. הקורא אחראי ל-Dispose.</summary>
        public Image Render(int index, int widthPx, int heightPx, float dpi)
        {
            lock (_gate)
            {
                return _doc.Render(index, Math.Max(1, widthPx), Math.Max(1, heightPx), dpi, dpi,
                                   PdfRenderFlags.Annotations | PdfRenderFlags.ForPrinting);
            }
        }

        /// <summary>תמונה ממוזערת לתצוגה (צלע ארוכה maxPx).</summary>
        public Bitmap RenderThumb(int index, int maxPx)
        {
            var s = _sizes[index];
            float k = maxPx / Math.Max(s.Width, s.Height);
            int w = Math.Max(1, (int)(s.Width * k)), h = Math.Max(1, (int)(s.Height * k));
            float dpi = 72f * k;
            using (var img = Render(index, w, h, dpi))
            {
                return new Bitmap(img);
            }
        }

        public void Dispose()
        {
            lock (_gate) { _doc.Dispose(); }
        }
    }
}
