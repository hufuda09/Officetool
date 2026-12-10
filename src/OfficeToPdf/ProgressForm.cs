using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace OfficeToPdf
{
    internal sealed class ProgressForm : Form
    {
        public const string Caption = "Office Pi";

        private readonly WorkQueue _queue;
        private readonly Action _stopAccepting;
        private readonly Label _status = Ui.Label("", Ui.Small, Ui.Muted);
        private readonly SlimProgress _bar = new SlimProgress();
        private readonly ListView _list = new ListView();
        private readonly RoundButton _openFolder = new RoundButton();
        private readonly RoundButton _close = new RoundButton("", true);
        private HeaderPanel _header;
        private readonly CheckBox _keepOpen = new BlueCheck();
        private volatile bool _cancel;
        private bool _finished;
        private int _done, _ok;
        private string _lastPdf;
        private readonly System.Collections.Generic.List<string> _errors = new System.Collections.Generic.List<string>();
        private Exception _firstError;

        public int FailedCount { get; private set; }

        public ProgressForm(WorkQueue queue, Action stopAccepting)
        {
            _queue = queue;
            _stopAccepting = stopAccepting;

            Ui.StyleForm(this, Caption, 640, 460);
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            MinimizeBox = true;
            ShowInTaskbar = true;
            TopMost = true;
            int W = ClientSize.Width;
            int S(int v) => Ui.S(v);

            _header = new HeaderPanel("Chuyển sang PDF", "Đang khởi động Word/Excel...") { Width = W };
            _header.UseCustomChrome(this);

            var body = new Panel { Dock = DockStyle.Fill, BackColor = Ui.Bg, Padding = new Padding(S(16), S(14), S(16), S(14)) };
            _bar.Dock = DockStyle.Top;
            var gap = new Panel { Dock = DockStyle.Top, Height = S(12), BackColor = Ui.Bg };
            var card = new CardPanel { Dock = DockStyle.Fill, Padding = new Padding(S(2), S(6), S(2), S(6)) };
            Ui.StyleList(_list);
            _list.Dock = DockStyle.Fill;
            _list.Columns.Add("File", S(330));
            _list.Columns.Add("Kết quả", S(250));
            _list.ShowItemToolTips = true;
            _list.DoubleClick += (s, e) => OpenSelected();
            _list.Resize += (s, e) => _list.Columns[1].Width = Math.Max(S(120), _list.ClientSize.Width - _list.Columns[0].Width - S(4));
            card.Controls.Add(_list);
            body.Controls.Add(card);
            body.Controls.Add(gap);
            body.Controls.Add(_bar);

            var footer = new FooterPanel { Width = W };
            _keepOpen.Text = "Giữ cửa sổ sau khi xong";
            _keepOpen.Font = Ui.Body;
            _keepOpen.BackColor = Color.Transparent;
            _keepOpen.SetBounds(S(20), S(20), S(240), S(28));
            _openFolder.Text = "Mở thư mục";
            _openFolder.SetBounds(W - S(20) - S(110) - S(10) - S(130), S(16), S(130), S(36));
            _openFolder.Enabled = false;
            _openFolder.Click += (s, e) => OpenFolder();
            _close.SetBounds(W - S(20) - S(110), S(16), S(110), S(36));
            _close.Text = "Dừng";
            _close.Click += (s, e) => { if (_finished) Close(); else { _cancel = true; _close.Enabled = false; _status.Text = "Đang dừng..."; } };
            footer.Controls.AddRange(new Control[] { _keepOpen, _openFolder, _close });

            // _status mirrors into the header subtitle
            _status.TextChanged += (s, e) => _header.SubtitleLabel.Text = _status.Text;
            _status.Text = "Đang khởi động Word/Excel...";

            Controls.Add(body);
            Controls.Add(footer);
            Controls.Add(_header);
            FormClosing += (s, e) => { if (!_finished) { _cancel = true; e.Cancel = true; } };

            var worker = new Thread(Work) { IsBackground = true, Name = "convert" };
            worker.SetApartmentState(ApartmentState.STA);
            Shown += (s, e) => { TopMost = false; worker.Start(); };
        }

        private void Work()
        {
            Converter conv = null;
            try
            {
                conv = new Converter();
                bool accepting = true;
                while (!_cancel)
                {
                    if (_queue.TryTake(out var file))
                    {
                        UI(() => { _status.Text = "Đang chuyển: " + Path.GetFileName(file); UpdateBar(); });
                        string result; bool ok;
                        try { _lastPdf = conv.Convert(file); result = "✔ Xong"; ok = true; }
                        catch (Exception ex) { result = "✘ " + ex.Message; ok = false; _errors.Add(Path.GetFileName(file) + ": " + ex.Message); if (_firstError == null) _firstError = ex; }
                        UI(() => AddRow(file, result, ok));
                        continue;
                    }

                    // Queue is empty: give late Explorer processes a moment to hand over their files.
                    if (WaitForMore(1200)) continue;
                    if (accepting)
                    {
                        UI(_stopAccepting); // mutex must be released on the thread that owns it
                        accepting = false;
                        continue; // one last check for files received while stopping
                    }
                    break;
                }
                if (accepting) UI(_stopAccepting);
            }
            catch (Exception ex)
            {
                UI(() => ErrorBox.Show(this, "Khởi động Word/Excel", ex.Message, ex));
            }
            finally
            {
                UI(() => _status.Text = "Đang đóng Word/Excel...");
                try { conv?.Dispose(); } catch { }
                UI(Finish);
            }
        }

        private bool WaitForMore(int ms)
        {
            var until = DateTime.UtcNow.AddMilliseconds(ms);
            while (DateTime.UtcNow < until && !_cancel)
            {
                Thread.Sleep(100);
                if (_queue.Total > _done) return true;
            }
            return false;
        }

        private void AddRow(string file, string result, bool ok)
        {
            _done++;
            if (ok) _ok++; else FailedCount++;
            var item = new ListViewItem(new[] { Path.GetFileName(file), result })
            {
                Tag = ok ? Converter.PdfPathFor(file) : file,
                ForeColor = ok ? Ui.Ok : Ui.Error,
                ToolTipText = file
            };
            _list.Items.Add(item);
            Ui.Stripe(_list);
            item.EnsureVisible();
            if (ok) _openFolder.Enabled = true;
            UpdateBar();
        }

        private void UpdateBar()
        {
            _bar.Maximum = Math.Max(1, _queue.Total);
            _bar.Value = Math.Min(_done, _bar.Maximum);
        }

        private void Finish()
        {
            _finished = true;
            _bar.Maximum = Math.Max(1, _queue.Total);
            _bar.Value = Math.Min(_done, _bar.Maximum);
            _status.Text = $"Hoàn tất: {_ok} file thành công" + (FailedCount > 0 ? $", {FailedCount} file lỗi." : ".") +
                           (_cancel ? " (đã dừng)" : "");
            _close.Text = "Đóng";
            _close.Enabled = true;

            if (FailedCount == 0 && !_cancel)
            {
                var t = new System.Windows.Forms.Timer { Interval = 2500 };
                t.Tick += (s, e) => { t.Stop(); if (!_keepOpen.Checked) Close(); };
                t.Start();
            }
            else
            {
                Activate();
                if (_errors.Count > 0)
                    ErrorBox.Show(this, "Chuyển Word/Excel sang PDF",
                        $"{_errors.Count} file không chuyển được:\r\n" + string.Join("\r\n", _errors), _firstError);
            }
        }

        private void OpenFolder()
        {
            string target = (_list.SelectedItems.Count > 0 ? _list.SelectedItems[0].Tag as string : null) ?? _lastPdf;
            if (target == null) return;
            try
            {
                if (File.Exists(target)) Process.Start("explorer.exe", "/select,\"" + target + "\"");
                else Process.Start("explorer.exe", "\"" + Path.GetDirectoryName(target) + "\"");
            }
            catch { }
        }

        private void OpenSelected()
        {
            if (_list.SelectedItems.Count == 0) return;
            var path = _list.SelectedItems[0].Tag as string;
            if (path != null && File.Exists(path))
                try { Process.Start(new ProcessStartInfo(path) { UseShellExecute = true }); } catch { }
        }

        private void UI(Action a)
        {
            if (IsDisposed) return;
            try
            {
                if (InvokeRequired) Invoke(a); else a();
            }
            catch (ObjectDisposedException) { }
            catch (InvalidOperationException) { }
        }
    }
}
