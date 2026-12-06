using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Printing;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace BookletAddin
{
    public sealed class PreviewForm : Form
    {
        private const int ThumbMaxPx = 420;
        private const int SheetWidthPx = 560;

        private readonly PdfSource _pdf;
        private readonly Dictionary<int, Bitmap> _thumbs = new Dictionary<int, Bitmap>();
        private readonly List<SheetControl> _sheets = new List<SheetControl>();
        private CancellationTokenSource _cts;

        private ComboBox _paper, _flip, _printer;
        private NumericUpDown _copies;
        private Button _print, _close;
        private FlowLayoutPanel _flow;
        private ProgressBar _progress;
        private Label _status;

        public PreviewForm(PdfSource pdf)
        {
            _pdf = pdf;
            Text = "הדפס חוברת";
            RightToLeft = RightToLeft.Yes;
            RightToLeftLayout = true;
            Font = new Font("Segoe UI", 9.5f);
            StartPosition = FormStartPosition.CenterScreen;
            Size = new Size(Math.Min(1300, Screen.PrimaryScreen.WorkingArea.Width - 80),
                            Math.Min(900, Screen.PrimaryScreen.WorkingArea.Height - 80));
            ShowInTaskbar = false;

            BuildUi();
            LoadSettings();
            RebuildSheets();
            Shown += (s, e) => StartRender();
            FormClosing += (s, e) => { if (_cts != null) _cts.Cancel(); };
        }

        private void BuildUi()
        {
            var bar = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 48, Padding = new Padding(8, 8, 8, 4), WrapContents = false };

            _paper = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 130 };
            foreach (var p in Papers.All) _paper.Items.Add(p);
            _flip = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 150 };
            _flip.Items.AddRange(new object[] { "הפיכה בצד הקצר", "הפיכה בצד הארוך" });
            _printer = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 260 };
            foreach (string name in PrinterSettings.InstalledPrinters) _printer.Items.Add(name);
            _copies = new NumericUpDown { Minimum = 1, Maximum = 99, Value = 1, Width = 50 };

            _print = new Button { Text = "הדפס", Width = 90, Height = 28 };
            _close = new Button { Text = "סגור", Width = 80, Height = 28 };
            _print.Click += (s, e) => DoPrint();
            _close.Click += (s, e) => Close();
            _paper.SelectedIndexChanged += (s, e) => { Settings.Set("paper", Selected.Key); RebuildSheets(); };
            _flip.SelectedIndexChanged += (s, e) => Settings.Set("flip", ShortEdge ? "short" : "long");
            _printer.SelectedIndexChanged += (s, e) => Settings.Set("printer", Convert.ToString(_printer.SelectedItem));

            Label L(string t) { return new Label { Text = t, AutoSize = true, Margin = new Padding(8, 7, 2, 0) }; }
            bar.Controls.AddRange(new Control[]
            {
                L("נייר:"), _paper, L("דו-צדדי:"), _flip, L("מדפסת:"), _printer, L("עותקים:"), _copies, _print, _close
            });

            _flow = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill, AutoScroll = true, BackColor = Color.FromArgb(225, 225, 225),
                Padding = new Padding(12), WrapContents = true
            };

            var bottom = new Panel { Dock = DockStyle.Bottom, Height = 30 };
            _progress = new ProgressBar { Dock = DockStyle.Right, Width = 220, Minimum = 0, Maximum = Math.Max(1, _pdf.PageCount) };
            _status = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleRight, Padding = new Padding(8, 0, 8, 0) };
            bottom.Controls.Add(_status);
            bottom.Controls.Add(_progress);

            Controls.Add(_flow);
            Controls.Add(bottom);
            Controls.Add(bar);
        }

        private PaperInfo Selected { get { return (PaperInfo)(_paper.SelectedItem ?? Papers.All[0]); } }
        private bool ShortEdge { get { return _flip.SelectedIndex != 1; } }

        private void LoadSettings()
        {
            _paper.SelectedItem = Papers.ByKey(Settings.Get("paper", "A4"));
            _flip.SelectedIndex = Settings.Get("flip", "short") == "long" ? 1 : 0;
            string def = new PrinterSettings().PrinterName;
            string saved = Settings.Get("printer", def);
            int i = _printer.Items.IndexOf(saved);
            if (i < 0) i = _printer.Items.IndexOf(def);
            if (i < 0 && _printer.Items.Count > 0) i = 0;
            _printer.SelectedIndex = i;
        }

        private void RebuildSheets()
        {
            _flow.SuspendLayout();
            foreach (var c in _sheets) { c.Parent.Dispose(); }
            _sheets.Clear();
            _flow.Controls.Clear();

            var layout = Imposition.Impose(_pdf.PageCount);
            foreach (var side in layout.Sides)
            {
                var holder = new Panel { Width = SheetWidthPx, Margin = new Padding(8), BackColor = _flow.BackColor };
                var caption = new Label
                {
                    Dock = DockStyle.Top, Height = 22, TextAlign = ContentAlignment.MiddleCenter,
                    Text = "גיליון " + side.Sheet + " – " + (side.IsFront ? "חזית" : "גב")
                };
                var sheet = new SheetControl
                {
                    Dock = DockStyle.Top, Width = SheetWidthPx, Side = side, PageCount = _pdf.PageCount,
                    GetThumb = GetThumb
                };
                sheet.Paper = Selected;
                holder.Height = caption.Height + sheet.Height;
                holder.Controls.Add(sheet);
                holder.Controls.Add(caption);
                _flow.Controls.Add(holder);
                _sheets.Add(sheet);
            }
            _flow.ResumeLayout();
        }

        private Bitmap GetThumb(int index)
        {
            lock (_thumbs) { Bitmap b; return _thumbs.TryGetValue(index, out b) ? b : null; }
        }

        private void StartRender()
        {
            _cts = new CancellationTokenSource();
            var token = _cts.Token;
            int total = _pdf.PageCount;
            _status.Text = "מכין תצוגה…";

            Task.Run(() =>
            {
                for (int i = 0; i < total; i++)
                {
                    if (token.IsCancellationRequested) return;
                    Bitmap bmp;
                    try { bmp = _pdf.RenderThumb(i, ThumbMaxPx); }
                    catch (ObjectDisposedException) { return; }
                    lock (_thumbs) { _thumbs[i] = bmp; }

                    int done = i + 1;
                    try
                    {
                        BeginInvoke((Action)(() =>
                        {
                            if (IsDisposed) return;
                            _progress.Value = Math.Min(_progress.Maximum, done);
                            _status.Text = done < total ? "מרנדר עמוד " + done + " מתוך " + total : "מוכן. " + total + " עמודים";
                            foreach (var s in _sheets) s.Invalidate();
                        }));
                    }
                    catch (InvalidOperationException) { return; }
                }
            }, token);
        }

        private void DoPrint()
        {
            if (_printer.SelectedItem == null) { MessageBox.Show(this, "לא נבחרה מדפסת.", Text); return; }
            _print.Enabled = false;
            try
            {
                BookletPrinter.Print(_pdf, Selected, ShortEdge, Convert.ToString(_printer.SelectedItem),
                                     (int)_copies.Value, this);
                _status.Text = "נשלח להדפסה";
            }
            catch (Exception ex)
            {
                Log.Write(ex);
                MessageBox.Show(this, "ההדפסה נכשלה:\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error,
                    MessageBoxDefaultButton.Button1, MessageBoxOptions.RtlReading | MessageBoxOptions.RightAlign);
            }
            finally { _print.Enabled = true; }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_cts != null) _cts.Cancel();
                lock (_thumbs) { foreach (var b in _thumbs.Values) b.Dispose(); _thumbs.Clear(); }
            }
            base.Dispose(disposing);
        }
    }
}
