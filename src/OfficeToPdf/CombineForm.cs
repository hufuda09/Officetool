using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Printing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;

namespace OfficeToPdf
{
    /// <summary>
    /// "Combine PDF" window: lists the selected files, lets the user reorder them
    /// (drag and drop or buttons) and merges them into one PDF. Word/Excel files are
    /// converted to PDF first.
    /// </summary>
    internal sealed class CombineForm : Form
    {
        private readonly WorkQueue _queue;
        private readonly Action _stopAccepting;
        private bool _accepting = true;
        private DateTime _lastArrival = DateTime.UtcNow;
        private bool _userOrdered;     // once the user reorders, keep their order
        private bool _userNamedOutput; // once the user edits the output name, keep it

        private readonly ListView _list = new ListView();
        private readonly RoundButton _up = new RoundButton(), _down = new RoundButton(), _add = new RoundButton(),
                                     _remove = new RoundButton(), _sort = new RoundButton(), _browse = new RoundButton(),
                                     _combine = new RoundButton("", true), _cancel = new RoundButton(), _pages = new RoundButton();
        private readonly TextBox _output = new TextBox();
        private readonly CheckBox _open = new BlueCheck();
        private readonly StatusLabel _status = new StatusLabel();
        private readonly Label _outLabel = Ui.Label("");
        private readonly SlimProgress _bar = new SlimProgress();
        private readonly System.Windows.Forms.Timer _timer = new System.Windows.Forms.Timer { Interval = 250 };
        private bool _busy;
        private bool _settingOutput;

        // print mode
        private readonly bool _printMode;
        private readonly ComboBox _printer = new ComboBox(), _duplex = new ComboBox();
        private readonly NumericUpDown _copies = new NumericUpDown();
        private readonly Label _copiesLabel = Ui.Label(""), _duplexLabel = Ui.Label("");
        private PrinterSettings _ps = new PrinterSettings();
        private readonly ComboBox _paper = new ComboBox();
        private readonly Label _paperLabel = Ui.Label(""), _scaleLabel = Ui.Label("");
        private readonly RadioButton _scaleNone = new BlueRadio(), _scaleFit = new BlueRadio();

        public CombineForm(WorkQueue queue, Action stopAccepting, bool printMode = false)
        {
            _queue = queue;
            _stopAccepting = stopAccepting;
            _printMode = printMode;

            Ui.StyleForm(this, printMode ? "In PDF - Office Pi" : "Gộp PDF - Office Pi", 820, printMode ? 650 : 610);
            MinimumSize = new Size(Ui.S(680), Ui.S(printMode ? 560 : 520));
            KeyPreview = true;
            TopMost = true;
            int W = ClientSize.Width;
            int S(int v) => Ui.S(v);

            var header = new HeaderPanel(printMode ? "In PDF" : "Gộp PDF",
                printMode ? "Kéo thả để sắp xếp thứ tự in  •  File Word/Excel tự chuyển sang PDF  •  Không cần mở phần mềm đọc PDF"
                          : "Kéo thả để sắp xếp thứ tự  •  Kéo thêm file từ Explorer vào danh sách  •  File Word/Excel tự chuyển sang PDF");
            header.Width = W;
            header.UseCustomChrome(this);

            // ----- file list (card) -----
            var listHost = new Panel { Dock = DockStyle.Fill, BackColor = Ui.Bg, Padding = new Padding(S(16), S(16), S(4), S(12)) };
            var listCard = new CardPanel { Dock = DockStyle.Fill, Padding = new Padding(S(2), S(6), S(2), S(6)) };
            Ui.StyleList(_list);
            _list.Dock = DockStyle.Fill;
            _list.AllowDrop = true;
            _list.Columns.Add("#", S(40), HorizontalAlignment.Right);
            _list.Columns.Add("Tên file", S(300));
            _list.Columns.Add("Loại", S(64));
            _list.Columns.Add("Thư mục", S(200));
            if (printMode)
            {
                _list.Columns.Add("Trang in", S(110));
                _list.DoubleClick += (s, e) => EditPages();
            }
            _list.ItemDrag += (s, e) => { if (!_busy) _list.DoDragDrop(SelectedPaths(), DragDropEffects.Move); };
            _list.DragEnter += OnDragOver;
            _list.DragOver += OnDragOver;
            _list.DragLeave += (s, e) => ClearDropMark();
            _list.DragDrop += OnDragDrop;
            _list.SelectedIndexChanged += (s, e) => UpdateButtons();
            _list.Resize += (s, e) => _list.Columns[1].Width = Math.Max(S(150), _list.ClientSize.Width - S(40) - S(64) - S(200) - (printMode ? S(110) : 0) - S(4));
            listCard.Controls.Add(_list);
            listHost.Controls.Add(listCard);

            // ----- side tool buttons -----
            var side = new Panel { Dock = DockStyle.Right, Width = S(176), BackColor = Ui.Bg };
            int by = S(16);
            SetupButton(side, _up, "▲  Lên", ref by, (s, e) => MoveRows(-1));
            SetupButton(side, _down, "▼  Xuống", ref by, (s, e) => MoveRows(+1));
            by += S(14);
            SetupButton(side, _add, "＋  Thêm file...", ref by, (s, e) => AddWithDialog());
            SetupButton(side, _remove, "✕  Bỏ khỏi danh sách", ref by, (s, e) => RemoveSelected());
            SetupButton(side, _sort, "A→Z  Sắp xếp tên", ref by, (s, e) => { SortByName(); _userOrdered = false; });
            if (printMode)
            {
                by += S(14);
                SetupButton(side, _pages, "#  Chọn trang in...", ref by, (s, e) => EditPages());
            }

            // ----- options (card) -----
            var optHost = new Panel { Dock = DockStyle.Bottom, Height = S(printMode ? 168 : 124), BackColor = Ui.Bg, Padding = new Padding(S(16), 0, S(16), S(16)) };
            optHost.Width = W;
            var opt = new CardPanel();
            opt.SetBounds(S(16), 0, W - S(32), optHost.Height - S(16));
            int cw = opt.Width;
            var optTitle = Ui.Label(printMode ? "Tùy chọn in" : "Lưu file", Ui.Section, Ui.Blue);
            optTitle.SetBounds(S(16), S(10), S(300), S(20));
            opt.Controls.Add(optTitle);

            _browse.SetBounds(cw - S(16) - S(130), S(36), S(130), S(34));
            _browse.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            if (printMode) BuildPrintOptions(opt, cw);
            else
            {
                Row(opt, _outLabel, "Lưu thành", S(38));
                _output.SetBounds(S(110), S(41), cw - S(110) - S(16) - S(130) - S(12), S(26));
                _output.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
                _output.BorderStyle = BorderStyle.FixedSingle;
                _output.Font = Ui.Body;
                _output.TextChanged += (s, e) => { if (!_settingOutput) _userNamedOutput = true; };
                _browse.Text = "Chọn nơi lưu...";
                _browse.Click += OnBrowseClick;
                _open.Text = "Mở file PDF sau khi gộp";
                _open.Checked = true;
                _open.SetBounds(S(110), S(78), S(320), S(26));
                opt.Controls.AddRange(new Control[] { _output, _open });
            }
            opt.Controls.Add(_browse);
            _open.BackColor = Color.Transparent;
            optHost.Controls.Add(opt);
            opt.Dock = DockStyle.Fill;

            // ----- footer -----
            var footer = new FooterPanel { Width = W };
            _status.SetBounds(S(20), S(14), W - S(360), S(36));
            _status.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            _status.AutoEllipsis = true;
            _bar.SetBounds(S(22), S(52), S(280), S(6));
            _bar.Visible = false;
            _cancel.Text = "Đóng";
            _cancel.SetBounds(W - S(20) - S(110), S(16), S(110), S(36));
            _cancel.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _cancel.Click += (s, e) => Close();
            _combine.Text = printMode ? "In" : "Gộp PDF";
            _combine.SetBounds(W - S(20) - S(110) - S(10) - S(140), S(16), S(140), S(36));
            _combine.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _combine.Click += (s, e) => { if (_printMode) StartPrint(); else StartCombine(); };
            footer.Controls.AddRange(new Control[] { _status, _bar, _combine, _cancel });
            AcceptButton = _combine;
            CancelButton = _cancel;

            // Docking order: the last added is docked first.
            Controls.Add(listHost);
            Controls.Add(side);
            Controls.Add(optHost);
            Controls.Add(footer);
            Controls.Add(header);
            if (printMode) SyncFromSettings(true);

            KeyDown += OnKeyDown;
            FormClosing += (s, e) => { if (_busy) e.Cancel = true; };
            _timer.Tick += (s, e) => PullQueue();
            Shown += (s, e) => { TopMost = false; Activate(); };
            PullQueue();
            _timer.Start();
            UpdateButtons();
        }

        private static void SetupButton(Control parent, Button b, string text, ref int y, EventHandler click)
        {
            b.Text = text;
            b.SetBounds(0, y, Ui.S(160), Ui.S(36));
            b.Click += click;
            parent.Controls.Add(b);
            y += Ui.S(44);
        }

        /// <summary>Places a field label in the options card.</summary>
        private static void Row(Control parent, Label label, string text, int y, int x = 16, int width = 90)
        {
            label.Text = text;
            label.ForeColor = Ui.Muted;
            label.SetBounds(Ui.S(x), y, Ui.S(width), Ui.S(30));
            parent.Controls.Add(label);
        }

        // ---------------- list management ----------------

        private void PullQueue()
        {
            var files = _queue.TakeAll();
            if (files.Count > 0)
            {
                _lastArrival = DateTime.UtcNow;
                AddFiles(files);
            }
            else if (_accepting && (DateTime.UtcNow - _lastArrival).TotalSeconds > 2.5)
            {
                // All files from this right-click have arrived; a later right-click opens its own window.
                _accepting = false;
                _stopAccepting();
                var rest = _queue.TakeAll();
                if (rest.Count > 0) AddFiles(rest);
                _timer.Stop();
            }
        }

        private void AddFiles(IEnumerable<string> files, int insertAt = -1)
        {
            var existing = new HashSet<string>(Paths(), StringComparer.OrdinalIgnoreCase);
            var toAdd = files.Where(f => existing.Add(f)).ToList();
            if (toAdd.Count == 0) return;

            _list.BeginUpdate();
            foreach (var f in toAdd)
            {
                var item = MakeItem(f);
                if (insertAt >= 0 && insertAt <= _list.Items.Count) _list.Items.Insert(insertAt++, item);
                else _list.Items.Add(item);
            }
            if (!_userOrdered) SortItems();
            Renumber();
            _list.EndUpdate();
            UpdateDefaultOutput();
            UpdateButtons();
        }

        private static ListViewItem MakeItem(string path)
        {
            string ext = Path.GetExtension(path).TrimStart('.').ToUpperInvariant();
            var item = new ListViewItem(new[] { "", Path.GetFileName(path), ext, Path.GetDirectoryName(path), PageRange.All })
            {
                Tag = path,
                ToolTipText = path
            };
            if (ext != "PDF") item.ForeColor = Ui.Word;
            return item;
        }

        private void SortByName()
        {
            _list.BeginUpdate();
            SortItems();
            Renumber();
            _list.EndUpdate();
            UpdateDefaultOutput();
        }

        private void SortItems()
        {
            var items = _list.Items.Cast<ListViewItem>()
                .OrderBy(i => (string)i.Tag, new NaturalComparer()).ToList();
            _list.Items.Clear();
            _list.Items.AddRange(items.ToArray());
        }

        private void Renumber()
        {
            for (int i = 0; i < _list.Items.Count; i++) _list.Items[i].Text = (i + 1).ToString();
            Ui.Stripe(_list);
        }

        private List<string> Paths() => _list.Items.Cast<ListViewItem>().Select(i => (string)i.Tag).ToList();
        private List<string> SelectedPaths() => _list.SelectedItems.Cast<ListViewItem>().Select(i => (string)i.Tag).ToList();

        private void MoveRows(int delta)
        {
            var sel = _list.SelectedIndices.Cast<int>().OrderBy(i => i).ToList();
            if (sel.Count == 0) return;
            if (delta < 0 && sel[0] == 0) return;
            if (delta > 0 && sel[sel.Count - 1] == _list.Items.Count - 1) return;

            _list.BeginUpdate();
            var ordered = delta < 0 ? sel : Enumerable.Reverse(sel).ToList();
            foreach (int idx in ordered)
            {
                var item = _list.Items[idx];
                _list.Items.RemoveAt(idx);
                _list.Items.Insert(idx + delta, item);
                item.Selected = true;
            }
            Renumber();
            _list.EndUpdate();
            _list.FocusedItem = _list.Items[delta < 0 ? sel[0] + delta : sel[sel.Count - 1] + delta];
            _list.FocusedItem.EnsureVisible();
            _userOrdered = true;
            UpdateDefaultOutput();
        }

        private void RemoveSelected()
        {
            _list.BeginUpdate();
            foreach (var i in _list.SelectedIndices.Cast<int>().OrderByDescending(i => i).ToList())
                _list.Items.RemoveAt(i);
            Renumber();
            _list.EndUpdate();
            UpdateDefaultOutput();
            UpdateButtons();
        }

        private void AddWithDialog()
        {
            using (var dlg = new OpenFileDialog())
            {
                dlg.Title = "Thêm file để gộp";
                dlg.Multiselect = true;
                dlg.Filter = "PDF, Word và Excel|*.pdf;" + string.Join(";", Converter.AllExtensions.Select(e => "*" + e)) +
                             "|Tất cả file|*.*";
                if (dlg.ShowDialog(this) == DialogResult.OK)
                    AddFiles(Program.ExpandArgs(dlg.FileNames)); // appended at the end once the user has reordered
            }
        }

        private void UpdateButtons()
        {
            bool any = _list.SelectedItems.Count > 0;
            _up.Enabled = _down.Enabled = _remove.Enabled = _pages.Enabled = any && !_busy;
            _combine.Enabled = _list.Items.Count >= 1 && !_busy;
            _add.Enabled = _sort.Enabled = _browse.Enabled = _output.Enabled = !_busy;
            _printer.Enabled = _copies.Enabled = _open.Enabled = _paper.Enabled = _scaleNone.Enabled = _scaleFit.Enabled = !_busy;
            _duplex.Enabled = !_busy && CanDuplex();
            _status.Text = _busy ? _status.Text : $"{_list.Items.Count} file";
            if (_busy) _status.Dot = Ui.Warn; else if (_status.Dot == Ui.Warn) _status.Dot = Ui.Ok;
        }

        private void OnKeyDown(object sender, KeyEventArgs e)
        {
            if (_busy) return;
            if (e.Control && e.KeyCode == Keys.Up) { MoveRows(-1); e.Handled = true; }
            else if (e.Control && e.KeyCode == Keys.Down) { MoveRows(+1); e.Handled = true; }
            else if (e.KeyCode == Keys.Delete && _list.Focused) { RemoveSelected(); e.Handled = true; }
            else if (e.KeyCode == Keys.F2 && _printMode) { EditPages(); e.Handled = true; }
            else if (e.Control && e.KeyCode == Keys.A && _list.Focused)
            {
                foreach (ListViewItem i in _list.Items) i.Selected = true;
                e.Handled = true;
            }
        }

        // ---------------- drag and drop ----------------

        private int _dropIndex = -1;

        private void OnDragOver(object sender, DragEventArgs e)
        {
            if (_busy) { e.Effect = DragDropEffects.None; return; }
            bool internalDrag = e.Data.GetDataPresent(typeof(List<string>));
            bool fileDrop = e.Data.GetDataPresent(DataFormats.FileDrop);
            if (!internalDrag && !fileDrop) { e.Effect = DragDropEffects.None; return; }
            e.Effect = internalDrag ? DragDropEffects.Move : DragDropEffects.Copy;

            int idx = DropIndexAt(_list.PointToClient(new Point(e.X, e.Y)));
            if (idx != _dropIndex) { _dropIndex = idx; _list.Invalidate(); _list.Update(); DrawDropMark(); }
            ScrollWhileDragging(_list.PointToClient(new Point(e.X, e.Y)));
        }

        /// <summary>Index before which the dragged rows will be inserted.</summary>
        private int DropIndexAt(Point p)
        {
            var item = _list.GetItemAt(8, p.Y);
            if (item == null)
                return p.Y < (_list.Items.Count > 0 ? _list.Items[0].Bounds.Top : 0) ? 0 : _list.Items.Count;
            var b = item.Bounds;
            return p.Y < b.Top + b.Height / 2 ? item.Index : item.Index + 1;
        }

        private void DrawDropMark()
        {
            if (_dropIndex < 0 || _list.Items.Count == 0) return;
            int y = _dropIndex < _list.Items.Count
                ? _list.Items[_dropIndex].Bounds.Top
                : _list.Items[_list.Items.Count - 1].Bounds.Bottom;
            using (var g = _list.CreateGraphics())
            using (var pen = new Pen(Ui.Accent, 3))
                g.DrawLine(pen, 0, y, _list.ClientSize.Width, y);
        }

        private void ClearDropMark()
        {
            _dropIndex = -1;
            _list.Invalidate();
        }

        private void ScrollWhileDragging(Point p)
        {
            if (_list.Items.Count == 0) return;
            if (p.Y < 24 && _list.TopItem != null && _list.TopItem.Index > 0)
                _list.EnsureVisible(_list.TopItem.Index - 1);
            else if (p.Y > _list.ClientSize.Height - 16)
            {
                var last = _list.GetItemAt(8, _list.ClientSize.Height - 4);
                if (last != null && last.Index < _list.Items.Count - 1) _list.EnsureVisible(last.Index + 1);
            }
        }

        private void OnDragDrop(object sender, DragEventArgs e)
        {
            int target = _dropIndex >= 0 ? _dropIndex : _list.Items.Count;
            ClearDropMark();

            if (e.Data.GetDataPresent(typeof(List<string>)))
            {
                var moving = _list.SelectedItems.Cast<ListViewItem>().OrderBy(i => i.Index).ToList();
                if (moving.Count == 0) return;
                int before = moving.Count(i => i.Index < target);
                _list.BeginUpdate();
                foreach (var it in moving) _list.Items.Remove(it);
                target -= before;
                foreach (var it in moving) { _list.Items.Insert(target++, it); it.Selected = true; }
                Renumber();
                _list.EndUpdate();
                _userOrdered = true;
                UpdateDefaultOutput();
            }
            else if (e.Data.GetData(DataFormats.FileDrop) is string[] dropped)
            {
                _userOrdered = true;
                AddFiles(Program.ExpandArgs(dropped), target);
            }
        }

        // ---------------- output ----------------

        private void UpdateDefaultOutput()
        {
            if (_printMode) return;
            if (_userNamedOutput || _list.Items.Count == 0) return;
            string first = (string)_list.Items[0].Tag;
            string dir = Path.GetDirectoryName(first);
            string name = Path.Combine(dir, "Combined.pdf");
            for (int n = 2; File.Exists(name); n++) name = Path.Combine(dir, $"Combined ({n}).pdf");
            _settingOutput = true;
            _output.Text = name;
            _settingOutput = false;
        }

        private void OnBrowseClick(object sender, EventArgs e) => BrowseOutput();

        private void BrowseOutput()
        {
            using (var dlg = new SaveFileDialog())
            {
                dlg.Title = "Lưu file PDF đã gộp";
                dlg.Filter = "PDF (*.pdf)|*.pdf";
                try
                {
                    dlg.InitialDirectory = Path.GetDirectoryName(_output.Text);
                    dlg.FileName = Path.GetFileName(_output.Text);
                }
                catch { }
                if (dlg.ShowDialog(this) == DialogResult.OK) _output.Text = dlg.FileName;
            }
        }

        // ---------------- printing ----------------

        private void BuildPrintOptions(Control opt, int cw)
        {
            int S(int v) => Ui.S(v);
            int y1 = S(38), y2 = S(78), y3 = S(118);

            // Row 1: printer + Windows printer dialog
            Row(opt, _outLabel, "Máy in", y1);
            _printer.SetBounds(S(110), y1 + S(3), cw - S(110) - S(16) - S(130) - S(12), S(28));
            _printer.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            _printer.DropDownStyle = ComboBoxStyle.DropDownList;
            foreach (string p in PrinterSettings.InstalledPrinters) _printer.Items.Add(p);
            string def = _ps.PrinterName;
            if (_printer.Items.Contains(def)) _printer.SelectedItem = def;
            else if (_printer.Items.Count > 0) _printer.SelectedIndex = 0;
            _printer.SelectedIndexChanged += (s, e) => { _ps = new PrinterSettings { PrinterName = (string)_printer.SelectedItem }; SyncFromSettings(false); };
            _browse.Text = "Tùy chọn máy in...";
            _browse.Click += (s, e) => ShowPrintDialog();

            // Row 2: paper + scaling
            Row(opt, _paperLabel, "Khổ giấy", y2);
            _paper.SetBounds(S(110), y2 + S(3), S(220), S(28));
            _paper.DropDownStyle = ComboBoxStyle.DropDownList;
            _paper.Items.AddRange(new object[] { "Tự động (theo trang PDF)", "A4", "A3" });
            _paper.SelectedIndex = 0;
            Row(opt, _scaleLabel, "Tỉ lệ", y2, 352, 56);
            _scaleNone.Text = "None (giữ 100%)";
            _scaleNone.SetBounds(S(410), y2 + S(2), S(150), S(28));
            _scaleFit.Text = "Fit to printer margins";
            _scaleFit.SetBounds(S(564), y2 + S(2), S(200), S(28));
            _scaleFit.Checked = true;

            // Row 3: duplex + copies + grayscale
            Row(opt, _duplexLabel, "In 2 mặt", y3);
            _duplex.SetBounds(S(110), y3 + S(3), S(220), S(28));
            _duplex.DropDownStyle = ComboBoxStyle.DropDownList;
            _duplex.Items.AddRange(new object[] { "In 1 mặt", "2 mặt - lật cạnh dài", "2 mặt - lật cạnh ngắn" });
            Row(opt, _copiesLabel, "Số bản", y3, 352, 56);
            _copies.SetBounds(S(410), y3 + S(3), S(80), S(28));
            _copies.Minimum = 1;
            _copies.Maximum = 999;
            _copies.Value = 1;
            _copies.BorderStyle = BorderStyle.FixedSingle;
            _open.Text = "In đen trắng";
            _open.Checked = false;
            _open.SetBounds(S(510), y3 + S(2), S(180), S(28));

            foreach (Control c in new Control[] { _printer, _paper, _scaleNone, _scaleFit, _duplex, _copies, _open })
            {
                c.Font = Ui.Body;
                if (c is RadioButton || c is CheckBox) c.BackColor = Color.Transparent;
                opt.Controls.Add(c);
            }
        }

        private bool CanDuplex()
        {
            try { return _ps.IsValid && _ps.CanDuplex; } catch { return false; }
        }

        private void SyncFromSettings(bool selectPrinter)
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
            try { if (!_ps.SupportsColor) { _open.Checked = true; _open.Enabled = false; } else _open.Enabled = !_busy; } catch { }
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
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                _ps = dlg.PrinterSettings;
                _copies.Value = Math.Max(1, Math.Min(999, (int)_ps.Copies));
                SyncFromSettings(true);
            }
        }

        private void StartPrint()
        {
            if (_list.Items.Count == 0) return;
            if (_printer.SelectedItem == null) { MessageBox.Show(this, "Máy tính chưa cài máy in nào.", Text); return; }
            ApplyUiToSettings();
            if (!_ps.IsValid) { MessageBox.Show(this, "Không tìm thấy máy in: " + _ps.PrinterName, Text); return; }

            var files = Paths();
            var ranges = _list.Items.Cast<ListViewItem>().Select(i => i.SubItems[4].Text).ToList();
            var settings = (PrinterSettings)_ps.Clone();
            bool gray = _open.Checked;
            var paper = (PdfPrinter.PaperChoice)_paper.SelectedIndex;
            bool fit = _scaleFit.Checked;
            if (paper != PdfPrinter.PaperChoice.Auto && PdfPrinter.FindPaper(settings, paper) == null)
            {
                MessageBox.Show(this, $"Máy in \"{settings.PrinterName}\" không có khổ {paper}. Anh chọn máy in khác hoặc chọn khổ Tự động.",
                    Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            _busy = true;
            _printError = null;
            _status.Dot = Ui.Warn;
            UpdateButtons();
            _list.Enabled = false;
            _status.Text = "Đang chuẩn bị...";

            var worker = new Thread(() => PrintAll(files, ranges, settings, gray, paper, fit)) { IsBackground = true, Name = "print" };
            worker.SetApartmentState(ApartmentState.STA);
            worker.Start();
        }

        private void PrintAll(List<string> files, List<string> ranges, PrinterSettings settings, bool gray, PdfPrinter.PaperChoice paper, bool fit)
        {
            string temp = Path.Combine(Path.GetTempPath(), "OfficeToPdf_" + Guid.NewGuid().ToString("N"));
            Converter conv = null;
            var errors = new List<string>();
            int printedFiles = 0, printedPages = 0;
            try
            {
                for (int i = 0; i < files.Count; i++)
                {
                    string f = files[i], name = Path.GetFileName(f);
                    int n = i + 1;
                    try
                    {
                        string pdf = f;
                        if (!Path.GetExtension(f).Equals(".pdf", StringComparison.OrdinalIgnoreCase))
                        {
                            UI(() => _status.Text = $"({n}/{files.Count}) Đang chuyển {name} sang PDF...");
                            Directory.CreateDirectory(temp);
                            if (conv == null) conv = new Converter();
                            pdf = Path.Combine(temp, i.ToString("D4") + ".pdf");
                            conv.Convert(f, pdf);
                        }

                        // Windows' PDF engine is used from an MTA thread (it is async/agile).
                        int pages = 0; Exception err = null;
                        var t = new Thread(() =>
                        {
                            try
                            {
                                pages = PdfPrinter.Print(pdf, name, settings, gray, paper, fit, ranges[n - 1],
                                    (p, c) => UI(() => _status.Text = $"({n}/{files.Count}) Đang in {name}: trang {p + 1}/{c}"));
                            }
                            catch (Exception ex) { err = ex; }
                        }) { IsBackground = true };
                        t.SetApartmentState(ApartmentState.MTA);
                        t.Start();
                        t.Join();
                        if (err != null) throw err;
                        printedFiles++;
                        printedPages += pages;
                        _list.BeginInvoke((Action)(() => MarkRow(f, true)));
                    }
                    catch (Exception ex)
                    {
                        string msg = ex is TypeLoadException || ex is FileNotFoundException && ex.Message.Contains("Windows")
                            ? "Cần Windows 10 trở lên để in PDF." : ex.Message;
                        errors.Add(name + ": " + msg);
                        if (_printError == null) _printError = ex;
                        _list.BeginInvoke((Action)(() => MarkRow(f, false)));
                    }
                }
            }
            finally
            {
                try { conv?.Dispose(); } catch { }
                try { if (Directory.Exists(temp)) Directory.Delete(temp, true); } catch { }
            }
            UI(() => PrintFinished(printedFiles, printedPages, settings.PrinterName, errors));
        }

        /// <summary>Asks which pages to print for the selected file(s).</summary>
        private void EditPages()
        {
            if (!_printMode || _busy || _list.SelectedItems.Count == 0) return;
            var sel = _list.SelectedItems.Cast<ListViewItem>().ToList();
            string label = sel.Count == 1 ? sel[0].SubItems[1].Text : $"Áp dụng cho {sel.Count} file đang chọn";
            using (var f = new PageRangeForm(label, sel[0].SubItems[4].Text))
            {
                if (f.ShowDialog(this) != DialogResult.OK) return;
                foreach (var it in sel) it.SubItems[4].Text = f.Value;
            }
        }

        private Exception _printError;

        private void MarkRow(string path, bool ok)
        {
            foreach (ListViewItem it in _list.Items)
                if ((string)it.Tag == path) it.ForeColor = ok ? Ui.Ok : Ui.Error;
        }

        private void PrintFinished(int files, int pages, string printer, List<string> errors)
        {
            _busy = false;
            _list.Enabled = true;
            UpdateButtons();
            SyncFromSettings(false);
            string summary = $"Đã gửi {files} file ({pages} trang) tới máy in \"{printer}\".";
            _status.Text = summary;
            if (errors.Count == 0)
            {
                MessageBox.Show(this, summary, Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                Close();
            }
            else
            {
                _status.Dot = Ui.Error;
                ErrorBox.Show(this, "In PDF", summary + "\r\n\r\nKhông in được:\r\n" + string.Join("\r\n", errors), _printError);
            }
        }

        // ---------------- combining ----------------

        private void StartCombine()
        {
            if (_list.Items.Count == 0) return;
            string output = _output.Text.Trim().Trim('"');
            if (output.Length == 0) { BrowseOutput(); output = _output.Text.Trim(); if (output.Length == 0) return; }
            if (!output.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)) output += ".pdf";
            try { output = Path.GetFullPath(output); }
            catch { MessageBox.Show(this, "Tên file lưu không hợp lệ.", Text); return; }

            var files = Paths();
            if (files.Any(f => string.Equals(f, output, StringComparison.OrdinalIgnoreCase)))
            {
                MessageBox.Show(this, "File lưu trùng với một file trong danh sách. Hãy chọn tên khác.", Text,
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (File.Exists(output) && MessageBox.Show(this, "File đã tồn tại, ghi đè?\n" + output, Text,
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;

            _busy = true;
            _printError = null;
            _status.Dot = Ui.Warn;
            UpdateButtons();
            _list.Enabled = false;
            _bar.Visible = true;
            _bar.Maximum = files.Count + 1;
            _bar.Value = 0;
            _status.Text = "Đang chuẩn bị...";

            bool open = _open.Checked;
            var worker = new Thread(() => Combine(files, output, open)) { IsBackground = true, Name = "combine" };
            worker.SetApartmentState(ApartmentState.STA);
            worker.Start();
        }

        private void Combine(List<string> files, string output, bool open)
        {
            string temp = Path.Combine(Path.GetTempPath(), "OfficeToPdf_" + Guid.NewGuid().ToString("N"));
            Converter conv = null;
            string error = null;
            Exception errorEx = null;
            int pages = 0;
            try
            {
                var pdfs = new List<string>();
                for (int i = 0; i < files.Count; i++)
                {
                    string f = files[i];
                    UI(() => { _status.Text = $"({i + 1}/{files.Count}) " + Path.GetFileName(f); _bar.Value = i; });
                    if (Path.GetExtension(f).Equals(".pdf", StringComparison.OrdinalIgnoreCase))
                    {
                        pdfs.Add(f);
                        continue;
                    }
                    Directory.CreateDirectory(temp);
                    if (conv == null) conv = new Converter();
                    string tmpPdf = Path.Combine(temp, i.ToString("D4") + ".pdf");
                    try { conv.Convert(f, tmpPdf); }
                    catch (Exception ex) { throw new Exception("Không chuyển được \"" + Path.GetFileName(f) + "\": " + ex.Message, ex); }
                    pdfs.Add(tmpPdf);
                }
                conv?.Dispose();
                conv = null;

                UI(() => { _status.Text = "Đang gộp..."; _bar.Value = files.Count; });
                string partial = output + ".tmp";
                using (var outDoc = new PdfDocument())
                {
                    for (int i = 0; i < pdfs.Count; i++)
                    {
                        PdfDocument input;
                        try { input = PdfReader.Open(pdfs[i], PdfDocumentOpenMode.Import); }
                        catch (Exception ex)
                        {
                            string why = ex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0
                                ? "file có mật khẩu" : ex.Message;
                            throw new Exception("Không đọc được \"" + Path.GetFileName(files[i]) + "\": " + why, ex);
                        }
                        using (input)
                        {
                            PdfPage first = null;
                            foreach (var page in input.Pages)
                            {
                                var added = outDoc.AddPage(page);
                                if (first == null) first = added;
                                pages++;
                            }
                            if (first != null)
                                outDoc.Outlines.Add(Path.GetFileNameWithoutExtension(files[i]), first, true);
                        }
                    }
                    if (pages == 0) throw new Exception("Các file không có trang nào.");
                    outDoc.PageMode = PdfPageMode.UseOutlines;
                    outDoc.Info.Title = Path.GetFileNameWithoutExtension(output);
                    outDoc.Info.Creator = "Office Pi";
                    outDoc.Save(partial);
                }
                if (File.Exists(output)) File.Delete(output);
                File.Move(partial, output);
            }
            catch (Exception ex)
            {
                error = ex.Message;
                errorEx = ex.InnerException ?? ex;
                try { if (File.Exists(output + ".tmp")) File.Delete(output + ".tmp"); } catch { }
            }
            finally
            {
                try { conv?.Dispose(); } catch { }
                try { if (Directory.Exists(temp)) Directory.Delete(temp, true); } catch { }
            }

            UI(() => Finished(output, error, errorEx, pages, open));
        }

        private void Finished(string output, string error, Exception errorEx, int pages, bool open)
        {
            _busy = false;
            _list.Enabled = true;
            _bar.Visible = false;
            UpdateButtons();
            if (error != null)
            {
                _status.Text = "Lỗi khi gộp.";
                _status.Dot = Ui.Error;
                ErrorBox.Show(this, "Gộp PDF", error, errorEx);
                return;
            }
            _status.Text = $"Đã gộp {pages} trang vào {Path.GetFileName(output)}";
            if (open)
            {
                try { Process.Start(new ProcessStartInfo(output) { UseShellExecute = true }); } catch { }
                Close();
            }
            else
            {
                if (MessageBox.Show(this, $"Đã gộp {_list.Items.Count} file ({pages} trang) thành:\n{output}\n\nMở thư mục chứa file?",
                        Text, MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                    try { Process.Start("explorer.exe", "/select,\"" + output + "\""); } catch { }
                Close();
            }
        }

        private void UI(Action a)
        {
            if (IsDisposed) return;
            try { if (InvokeRequired) Invoke(a); else a(); }
            catch (ObjectDisposedException) { }
            catch (InvalidOperationException) { }
        }

        /// <summary>Same ordering as Windows Explorer ("file2" before "file10").</summary>
        private sealed class NaturalComparer : IComparer<string>
        {
            [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)]
            private static extern int StrCmpLogicalW(string a, string b);

            public int Compare(string a, string b)
            {
                int c = string.Compare(Path.GetDirectoryName(a), Path.GetDirectoryName(b), StringComparison.OrdinalIgnoreCase);
                if (c != 0) return c;
                try { return StrCmpLogicalW(Path.GetFileName(a), Path.GetFileName(b)); }
                catch { return string.Compare(a, b, StringComparison.OrdinalIgnoreCase); }
            }
        }
    }
}
