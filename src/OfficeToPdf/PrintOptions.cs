using System;
using System.Drawing;
using System.Drawing.Printing;
using System.Windows.Forms;

namespace OfficeToPdf
{
    /// <summary>Everything needed to print one file (or one page group of a file).</summary>
    internal sealed class PrintOptions
    {
        public PrinterSettings Settings;          // printer, copies, duplex, driver options
        public PdfPrinter.PaperChoice Paper = PdfPrinter.PaperChoice.Auto;
        public bool Fit = true;                   // scale to printable area, else 100 %
        public bool Gray;                         // black and white
        public bool AsImage;                      // render pages as pictures (fallback for picky printers)
        public string Pages = PageRange.All;      // only used by custom groups

        public PrintOptions Clone()
        {
            var o = (PrintOptions)MemberwiseClone();
            o.Settings = (PrinterSettings)Settings?.Clone();
            return o;
        }

        public static readonly string[] PaperNames = { "Tự động (theo trang PDF)", "A4", "A3" };
        public static readonly string[] DuplexNames = { "In 1 mặt", "2 mặt - lật cạnh dài", "2 mặt - lật cạnh ngắn" };
        public static readonly string[] ModeNames = { "Chuẩn - nét chữ sắc (khuyên dùng)", "Dạng ảnh - khi máy in in sai" };

        public string PaperText => Paper == PdfPrinter.PaperChoice.Auto ? "Tự động" : Paper.ToString();
        public string ScaleText => Fit ? "Fit" : "100%";
        public string DuplexText
        {
            get
            {
                switch (Settings?.Duplex ?? Duplex.Simplex)
                {
                    case Duplex.Vertical: return "2 mặt (cạnh dài)";
                    case Duplex.Horizontal: return "2 mặt (cạnh ngắn)";
                    default: return "1 mặt";
                }
            }
        }
    }

    /// <summary>
    /// The "Tùy chọn in" rows: printer, paper, scaling, duplex, copies, black and white, print mode.
    /// Used by the In PDF window and by each group of the "In tùy biến" dialog.
    /// </summary>
    internal sealed class PrintOptionsPanel : Panel
    {
        private readonly ComboBox _printer = new ComboBox(), _paper = new ComboBox(), _duplex = new ComboBox(), _mode = new ComboBox();
        private readonly NumericUpDown _copies = new NumericUpDown();
        private readonly RadioButton _scaleNone = new BlueRadio(), _scaleFit = new BlueRadio();
        private readonly CheckBox _gray = new BlueCheck();
        private readonly RoundButton _dialog = new RoundButton("Tùy chọn máy in...");
        private PrinterSettings _ps = new PrinterSettings();
        private bool _busy, _syncing;

        public static int RowsHeight => Ui.S(154);

        public PrintOptionsPanel(int width)
        {
            int S(int v) => Ui.S(v);
            BackColor = Color.Transparent;
            Size = new Size(width, RowsHeight);
            int y1 = 0, y2 = S(40), y3 = S(80), y4 = S(120);

            // Row 1: printer + Windows printer dialog
            Row("Máy in", y1);
            _printer.SetBounds(S(110), y1 + S(3), width - S(110) - S(16) - S(150) - S(12), S(28));
            _printer.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            _printer.DropDownStyle = ComboBoxStyle.DropDownList;
            foreach (string p in PrinterSettings.InstalledPrinters) _printer.Items.Add(p);
            string def = _ps.PrinterName;
            if (_printer.Items.Contains(def)) _printer.SelectedItem = def;
            else if (_printer.Items.Count > 0) _printer.SelectedIndex = 0;
            _printer.SelectedIndexChanged += (s, e) =>
            {
                if (_syncing) return;
                _ps = new PrinterSettings { PrinterName = (string)_printer.SelectedItem };
                Sync(false);
            };
            _dialog.SetBounds(width - S(16) - S(150), y1 - S(1), S(150), S(34));
            _dialog.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _dialog.Click += (s, e) => ShowPrintDialog();
            Controls.Add(_dialog);

            // Row 2: paper + scaling
            Row("Khổ giấy", y2);
            _paper.SetBounds(S(110), y2 + S(3), S(220), S(28));
            _paper.DropDownStyle = ComboBoxStyle.DropDownList;
            _paper.Items.AddRange(PrintOptions.PaperNames);
            _paper.SelectedIndex = 0;
            Row("Tỉ lệ", y2, 352, 56);
            _scaleNone.Text = "None (giữ 100%)";
            _scaleNone.SetBounds(S(410), y2 + S(2), S(150), S(28));
            _scaleFit.Text = "Fit to printer margins";
            _scaleFit.SetBounds(S(564), y2 + S(2), S(200), S(28));
            _scaleFit.Checked = true;

            // Row 3: duplex + copies + grayscale
            Row("In 2 mặt", y3);
            _duplex.SetBounds(S(110), y3 + S(3), S(220), S(28));
            _duplex.DropDownStyle = ComboBoxStyle.DropDownList;
            _duplex.Items.AddRange(PrintOptions.DuplexNames);
            Row("Số bản", y3, 352, 56);
            _copies.SetBounds(S(410), y3 + S(3), S(80), S(28));
            _copies.Minimum = 1;
            _copies.Maximum = 999;
            _copies.Value = 1;
            _copies.BorderStyle = BorderStyle.FixedSingle;
            _gray.Text = "In đen trắng";
            _gray.SetBounds(S(510), y3 + S(2), S(180), S(28));

            // Row 4: render mode
            Row("Chế độ in", y4);
            _mode.SetBounds(S(110), y4 + S(3), S(300), S(28));
            _mode.DropDownStyle = ComboBoxStyle.DropDownList;
            _mode.Items.AddRange(PrintOptions.ModeNames);
            _mode.SelectedIndex = 0;

            foreach (Control c in new Control[] { _printer, _paper, _scaleNone, _scaleFit, _duplex, _copies, _gray, _mode })
            {
                c.Font = Ui.Body;
                if (c is RadioButton || c is CheckBox) c.BackColor = Color.Transparent;
                Controls.Add(c);
            }
            Sync(true);
        }

        private void Row(string text, int y, int x = 16, int width = 90)
        {
            var label = Ui.Label(text);
            label.ForeColor = Ui.Muted;
            label.BackColor = Color.Transparent;
            label.SetBounds(Ui.S(x), y, Ui.S(width), Ui.S(30));
            Controls.Add(label);
        }

        public bool HasPrinter => _printer.Items.Count > 0 && _printer.SelectedItem != null;

        public bool Busy
        {
            get => _busy;
            set
            {
                _busy = value;
                _printer.Enabled = _dialog.Enabled = _copies.Enabled = _paper.Enabled = _mode.Enabled =
                    _scaleNone.Enabled = _scaleFit.Enabled = !value;
                Sync(false);
            }
        }

        private bool CanDuplex()
        {
            try { return _ps.IsValid && _ps.CanDuplex; } catch { return false; }
        }

        private void Sync(bool selectPrinter)
        {
            _syncing = true;
            try
            {
                if (selectPrinter && _printer.Items.Contains(_ps.PrinterName)) _printer.SelectedItem = _ps.PrinterName;
                bool canDuplex = CanDuplex();
                _duplex.Enabled = canDuplex && !_busy;
                switch (canDuplex ? _ps.Duplex : Duplex.Simplex)
                {
                    case Duplex.Vertical: _duplex.SelectedIndex = 1; break;
                    case Duplex.Horizontal: _duplex.SelectedIndex = 2; break;
                    default: _duplex.SelectedIndex = 0; break;
                }
                try { if (!_ps.SupportsColor) { _gray.Checked = true; _gray.Enabled = false; } else _gray.Enabled = !_busy; }
                catch { _gray.Enabled = !_busy; }
            }
            finally { _syncing = false; }
        }

        private void ApplyUiToSettings()
        {
            _ps.Copies = (short)_copies.Value;
            _ps.Collate = true;
            _ps.PrintRange = PrintRange.AllPages;
            if (_duplex.Enabled)
                _ps.Duplex = _duplex.SelectedIndex == 1 ? Duplex.Vertical : _duplex.SelectedIndex == 2 ? Duplex.Horizontal : Duplex.Simplex;
        }

        private void ShowPrintDialog()
        {
            ApplyUiToSettings();
            using (var dlg = new PrintDialog { PrinterSettings = _ps, UseEXDialog = true, AllowSomePages = false, AllowCurrentPage = false })
            {
                if (dlg.ShowDialog(FindForm()) != DialogResult.OK) return;
                _ps = dlg.PrinterSettings;
                _copies.Value = Math.Max(1, Math.Min(999, (int)_ps.Copies));
                Sync(true);
            }
        }

        /// <summary>Current options (a copy). Returns null and shows a message when they cannot be used.</summary>
        public PrintOptions GetOptions(IWin32Window owner, string caption)
        {
            if (!HasPrinter) { MessageBox.Show(owner, "Máy tính chưa cài máy in nào.", caption); return null; }
            ApplyUiToSettings();
            if (!_ps.IsValid) { MessageBox.Show(owner, "Không tìm thấy máy in: " + _ps.PrinterName, caption); return null; }
            var o = new PrintOptions
            {
                Settings = (PrinterSettings)_ps.Clone(),
                Paper = (PdfPrinter.PaperChoice)_paper.SelectedIndex,
                Fit = _scaleFit.Checked,
                Gray = _gray.Checked,
                AsImage = _mode.SelectedIndex == 1
            };
            if (o.Paper != PdfPrinter.PaperChoice.Auto && PdfPrinter.FindPaper(o.Settings, o.Paper) == null)
            {
                MessageBox.Show(owner, $"Máy in \"{o.Settings.PrinterName}\" không có khổ {o.Paper}. Anh chọn máy in khác hoặc chọn khổ Tự động.",
                    caption, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return null;
            }
            return o;
        }

        /// <summary>Loads options into the controls (e.g. to edit a group or start from the main window's settings).</summary>
        public void SetOptions(PrintOptions o)
        {
            if (o == null) return;
            if (o.Settings != null) _ps = (PrinterSettings)o.Settings.Clone();
            _paper.SelectedIndex = (int)o.Paper;
            _scaleFit.Checked = o.Fit;
            _scaleNone.Checked = !o.Fit;
            _copies.Value = Math.Max(1, Math.Min(999, (int)_ps.Copies));
            _mode.SelectedIndex = o.AsImage ? 1 : 0;
            Sync(true);
            if (_gray.Enabled) _gray.Checked = o.Gray;
        }

        /// <summary>Like GetOptions but without validation or messages (for copying the settings).</summary>
        public PrintOptions Peek()
        {
            ApplyUiToSettings();
            return new PrintOptions
            {
                Settings = (PrinterSettings)_ps.Clone(),
                Paper = (PdfPrinter.PaperChoice)Math.Max(0, _paper.SelectedIndex),
                Fit = _scaleFit.Checked,
                Gray = _gray.Checked,
                AsImage = _mode.SelectedIndex == 1
            };
        }
    }
}
