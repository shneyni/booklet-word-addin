using System;
using System.IO;
using System.Windows.Forms;

namespace BookletAddin
{
    internal sealed class Win32Window : IWin32Window
    {
        private readonly IntPtr _h;
        public Win32Window(IntPtr h) { _h = h; }
        public IntPtr Handle { get { return _h; } }
    }

    internal static class BookletCommand
    {
        public static void Run(object appObj)
        {
            dynamic app = appObj;
            if (app == null) throw new InvalidOperationException("התוסף לא מחובר ל-Word.");

            dynamic doc;
            try { doc = app.ActiveDocument; }
            catch { doc = null; }
            if (doc == null)
            {
                MessageBox.Show("אין מסמך פתוח.", "הדפס חוברת");
                return;
            }

            string pdfPath = Path.Combine(Path.GetTempPath(), "booklet_" + Guid.NewGuid().ToString("N") + ".pdf");
            byte[] bytes;
            try
            {
                // 17 = wdExportFormatPDF
                try { doc.ExportAsFixedFormat(OutputFileName: pdfPath, ExportFormat: 17, OpenAfterExport: false); }
                catch (Exception ex)
                {
                    throw new InvalidOperationException(
                        "לא ניתן לייצא את המסמך (ייתכן שהוא במצב תצוגה מוגנת או מוגן). " + ex.Message, ex);
                }
                bytes = File.ReadAllBytes(pdfPath);
            }
            finally
            {
                try { if (File.Exists(pdfPath)) File.Delete(pdfPath); } catch { }
            }

            IWin32Window owner = null;
            try { owner = new Win32Window(new IntPtr((int)app.ActiveWindow.Hwnd)); } catch { }

            using (var pdf = new PdfSource(bytes))
            using (var form = new PreviewForm(pdf))
            {
                if (owner != null) form.ShowDialog(owner); else form.ShowDialog();
            }
        }
    }
}
