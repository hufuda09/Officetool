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
        private readonly Button _up = new Button(), _down = new Button(), _add = new Button(),
                                _remove = new Button(), _sort = new Button(), _browse = new Button(),
                                _combine = new Button(), _cancel = new Button();
        private readonly TextBox _output = new TextBox();
        private readonly CheckBox _open = new CheckBox();
        private readonly Label _hint = new Label(), _status = new Label(), _outLabel = new Label();
        private readonly ProgressBar _bar = new ProgressBar();
        private readonly System.Windows.Forms.Timer _timer = new System.Windows.Forms.Timer { Interval = 250 };
        private bool _busy;
        private bool _settingOutput;

        // print mode
        private readonly bool _printMode;
        private readonly ComboBox _printer = new ComboBox(), _duplex = new ComboBox();
        private readonly NumericUpDown _copies = new NumericUpDown();
        private readonly Label _copiesLabel = new Label(), _duplexLabel = new Label();
        private PrinterSettings _ps = new PrinterSettings();
        private readonly ComboBox _paper = new ComboBox();
        private readonly Label _paperLabel = new Label(), _scaleLabel = new Label();
        private readonly RadioButton _scaleNone = new RadioButton(), _scaleFit = new RadioButton();

        public CombineForm(WorkQueue queue, Action stopAccepting, bool printMode = false)
        {
            _queue = queue;
            _stopAccepting = stopAccepting;
            _printMode = printMode;

            Text = "Gộp PDF - Office to PDF";
            Font = new Font("Segoe UI", 9f);
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(720, 470);
            MinimumSize = new Size(560, 380);
            KeyPreview = true;
            TopMost = true;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            _hint.Text = "Kéo thả các dòng để sắp xếp thứ tự (hoặc dùng nút Lên/Xuống, Ctrl+↑/↓). " +
                         "Kéo thêm file từ Explorer vào danh sách. File Word/Excel sẽ được chuyển sang PDF trước khi gộp.";
            _hint.SetBounds(12, 8, 696, 36);
            _hint.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;

            _list.SetBounds(12, 48, 580, 300);
            _list.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            _list.View = View.Details;
            _list.FullRowSelect = true;
            _list.GridLines = true;
            _list.HideSelection = false;
            _list.AllowDrop = true;
            _list.HeaderStyle = ColumnHeaderStyle.Nonclickable;
            _list.Columns.Add("#", 36, HorizontalAlignment.Right);
            _list.Columns.Add("Tên file", 300);
            _list.Columns.Add("Loại", 60);
            _list.Columns.Add("Thư mục", 170);
            _list.ItemDrag += (s, e) => { if (!_busy) _list.DoDragDrop(SelectedPaths(), DragDropEffects.Move); };
            _list.DragEnter += OnDragOver;
            _list.DragOver += OnDragOver;
            _list.DragLeave += (s, e) => ClearDropMark();
            _list.DragDrop += OnDragDrop;
            _list.SelectedIndexChanged += (s, e) => UpdateButtons();
            _list.Resize += (s, e) => _list.Columns[1].Width = Math.Max(150, _list.ClientSize.Width - 36 - 60 - 170 - 4);

            int bx = 604, by = 48;
            SetupButton(_up, "▲ Lên", bx, ref by, (s, e) => MoveRows(-1));
            SetupButton(_down, "▼ Xuống", bx, ref by, (s, e) => MoveRows(+1));
            by += 10;
            SetupButton(_add, "Thêm file...", bx, ref by, (s, e) => AddWithDialog());
            SetupButton(_remove, "Xóa khỏi danh sách", bx, ref by, (s, e) => RemoveSelected());
            SetupButton(_sort, "Sắp xếp A→Z", bx, ref by, (s, e) => { SortByName(); _userOrdered = false; });

            _outLabel.Text = "Lưu thành:";
            _outLabel.SetBounds(12, 362, 70, 22);
            _outLabel.TextAlign = ContentAlignment.MiddleLeft;
            _outLabel.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            _output.SetBounds(84, 362, 508, 24);
            _output.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            _output.TextChanged += (s, e) => { if (!_settingOutput) _userNamedOutput = true; };
            _browse.Text = "Chọn...";
            _browse.SetBounds(604, 361, 104, 26);
            _browse.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            _browse.Click += OnBrowseClick;

            _open.Text = "Mở file PDF sau khi gộp";
            _open.Checked = true;
            _open.SetBounds(12, 396, 240, 24);
            _open.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;

            _bar.SetBounds(12, 432, 360, 20);
            _bar.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            _bar.Visible = false;
            _status.SetBounds(12, 410, 470, 20);
            _status.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            _status.Text = "";

            _combine.Text = "Gộp PDF";
            _combine.SetBounds(496, 428, 104, 30);
            _combine.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            _combine.Font = new Font(Font, FontStyle.Bold);
            _combine.Click += (s, e) => { if (_printMode) StartPrint(); else StartCombine(); };
            _cancel.Text = "Đóng";
            _cancel.SetBounds(604, 428, 104, 30);
            _cancel.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            _cancel.Click += (s, e) => Close();
            if (_printMode) SetupPrintMode();
            AcceptButton = _combine;
            CancelButton = _cancel;

            Controls.AddRange(new Control[] { _hint, _list, _up, _down, _add, _remove, _sort, _outLabel, _output,
                _browse, _open, _status, _bar, _combine, _cancel });
            if (_printMode)
            {
                Controls.AddRange(new Control[] { _printer, _copiesLabel, _copies, _duplexLabel, _duplex,
                    _paperLabel, _paper, _scaleLabel, _scaleNone, _scaleFit });
                // Give the list back the room taken by the extra option row.
                MinimumSize = new Size(560, 414);
                ClientSize = new Size(ClientSize.Width, ClientSize.Height + 34);
            }

            KeyDown += OnKeyDown;
            FormClosing += (s, e) => { if (_busy) e.Cancel = true; };
            _timer.Tick += (s, e) => PullQueue();
            Shown += (s, e) => { TopMost = false; Activate(); };
            PullQueue();
            _timer.Start();
            UpdateButtons();
        }

        private void SetupButton(Button b, string text, int x, ref int y, EventHandler click)
        {
            b.Text = text;
            b.SetBounds(x, y, 104, 30);
            b.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            b.Click += click;
            y += 36;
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
            var item = new ListViewItem(new[] { "", Path.GetFileName(path), ext, Path.GetDirectoryName(path) })
            {
                Tag = path,
                ToolTipText = path
            };
            if (ext != "PDF") item.ForeColor = Color.FromArgb(0x1F, 0x4E, 0x99);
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
            _up.Enabled = _down.Enabled = _remove.Enabled = any && !_busy;
            _combine.Enabled = _list.Items.Count >= 1 && !_busy;
            _add.Enabled = _sort.Enabled = _browse.Enabled = _output.Enabled = !_busy;
            _printer.Enabled = _copies.Enabled = _open.Enabled = _paper.Enabled = _scaleNone.Enabled = _scaleFit.Enabled = !_busy;
            _duplex.Enabled = !_busy && CanDuplex();
            _status.Text = _busy ? _status.Text : $"{_list.Items.Count} file";
        }

        private void OnKeyDown(object sender, KeyEventArgs e)
        {
            if (_busy) return;
            if (e.Control && e.KeyCode == Keys.Up) { MoveRows(-1); e.Handled = true; }
            else if (e.Control && e.KeyCode == Keys.Down) { MoveRows(+1); e.Handled = true; }
            else if (e.KeyCode == Keys.Delete && _list.Focused) { RemoveSelected(); e.Handled = true; }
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
            using (var pen = new Pen(Color.FromArgb(0xD3, 0x2F, 0x2F), 3))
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

        private void SetupPrintMode()
        {
            Text = "In PDF - Office to PDF";
            _hint.Text = "Kéo thả các dòng để sắp xếp thứ tự in (hoặc dùng nút Lên/Xuống, Ctrl+↑/↓). " +
                         "File Word/Excel sẽ được chuyển sang PDF rồi in. Không cần mở phần mềm đọc PDF.";
            _combine.Text = "In";

            _outLabel.Text = "Máy in:";
            _output.Visible = false;
            _printer.SetBounds(84, 362, 330, 24);
            _printer.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            _printer.DropDownStyle = ComboBoxStyle.DropDownList;
            foreach (string p in PrinterSettings.InstalledPrinters) _printer.Items.Add(p);
            string def = _ps.PrinterName;
            if (_printer.Items.Contains(def)) _printer.SelectedItem = def;
            else if (_printer.Items.Count > 0) _printer.SelectedIndex = 0;
            _printer.SelectedIndexChanged += (s, e) => { _ps = new PrinterSettings { PrinterName = (string)_printer.SelectedItem }; SyncFromSettings(false); };

            _copiesLabel.Text = "Số bản:";
            _copiesLabel.SetBounds(426, 362, 52, 24);
            _copiesLabel.TextAlign = ContentAlignment.MiddleLeft;
            _copiesLabel.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            _copies.SetBounds(480, 362, 112, 24);
            _copies.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            _copies.Minimum = 1;
            _copies.Maximum = 999;
            _copies.Value = 1;

            _browse.Text = "Tùy chọn...";
            _browse.Click -= OnBrowseClick;
            _browse.Click += (s, e) => ShowPrintDialog();

            _duplexLabel.Text = "In 2 mặt:";
            _duplexLabel.SetBounds(12, 394, 70, 24);
            _duplexLabel.TextAlign = ContentAlignment.MiddleLeft;
            _duplexLabel.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            _duplex.SetBounds(84, 394, 220, 24);
            _duplex.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            _duplex.DropDownStyle = ComboBoxStyle.DropDownList;
            _duplex.Items.AddRange(new object[] { "In 1 mặt", "2 mặt - lật cạnh dài", "2 mặt - lật cạnh ngắn" });

            _open.Text = "In đen trắng";
            _open.Checked = false;
            _open.SetBounds(320, 394, 160, 24);

            // Extra row: paper size + scaling (list is shortened to make room).
            _list.Height -= 34;
            _paperLabel.Text = "Khổ giấy:";
            _paperLabel.SetBounds(12, 328, 70, 24);
            _paperLabel.TextAlign = ContentAlignment.MiddleLeft;
            _paper.SetBounds(84, 328, 200, 24);
            _paper.DropDownStyle = ComboBoxStyle.DropDownList;
            _paper.Items.AddRange(new object[] { "Tự động (theo trang PDF)", "A4", "A3" });
            _paper.SelectedIndex = 0;
            _scaleLabel.Text = "Tỉ lệ:";
            _scaleLabel.SetBounds(300, 328, 40, 24);
            _scaleLabel.TextAlign = ContentAlignment.MiddleLeft;
            _scaleNone.Text = "None (giữ nguyên 100%)";
            _scaleNone.SetBounds(342, 328, 170, 24);
            _scaleFit.Text = "Fit to printer margins";
            _scaleFit.SetBounds(514, 328, 170, 24);
            _scaleFit.Checked = true;
            foreach (Control c in new Control[] { _paperLabel, _paper, _scaleLabel, _scaleNone, _scaleFit })
                c.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;

            _bar.Visible = false;
            _status.SetBounds(12, 432, 470, 20);
            SyncFromSettings(true);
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
            UpdateButtons();
            _list.Enabled = false;
            _status.Text = "Đang chuẩn bị...";

            var worker = new Thread(() => PrintAll(files, settings, gray, paper, fit)) { IsBackground = true, Name = "print" };
            worker.SetApartmentState(ApartmentState.STA);
            worker.Start();
        }

        private void PrintAll(List<string> files, PrinterSettings settings, bool gray, PdfPrinter.PaperChoice paper, bool fit)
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
                                pages = PdfPrinter.Print(pdf, name, settings, gray, paper, fit,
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

        private void MarkRow(string path, bool ok)
        {
            foreach (ListViewItem it in _list.Items)
                if ((string)it.Tag == path) it.ForeColor = ok ? Color.DarkGreen : Color.Firebrick;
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
                MessageBox.Show(this, summary + "\n\nKhông in được:\n" + string.Join("\n", errors), Text,
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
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
                    outDoc.Info.Creator = "Office to PDF";
                    outDoc.Save(partial);
                }
                if (File.Exists(output)) File.Delete(output);
                File.Move(partial, output);
            }
            catch (Exception ex)
            {
                error = ex.Message;
                try { if (File.Exists(output + ".tmp")) File.Delete(output + ".tmp"); } catch { }
            }
            finally
            {
                try { conv?.Dispose(); } catch { }
                try { if (Directory.Exists(temp)) Directory.Delete(temp, true); } catch { }
            }

            UI(() => Finished(output, error, pages, open));
        }

        private void Finished(string output, string error, int pages, bool open)
        {
            _busy = false;
            _list.Enabled = true;
            _bar.Visible = false;
            UpdateButtons();
            if (error != null)
            {
                _status.Text = "Lỗi khi gộp.";
                MessageBox.Show(this, error, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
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
