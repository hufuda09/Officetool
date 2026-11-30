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
        public const string Caption = "Office to PDF";

        private readonly WorkQueue _queue;
        private readonly Action _stopAccepting;
        private readonly Label _status = new Label();
        private readonly ProgressBar _bar = new ProgressBar();
        private readonly ListView _list = new ListView();
        private readonly Button _openFolder = new Button();
        private readonly Button _close = new Button();
        private readonly CheckBox _keepOpen = new CheckBox();
        private volatile bool _cancel;
        private bool _finished;
        private int _done, _ok;
        private string _lastPdf;

        public int FailedCount { get; private set; }

        public ProgressForm(WorkQueue queue, Action stopAccepting)
        {
            _queue = queue;
            _stopAccepting = stopAccepting;

            Text = Caption;
            Font = new Font("Segoe UI", 9f);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = true;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(560, 330);
            ShowInTaskbar = true;
            TopMost = true;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            _status.SetBounds(12, 10, 536, 36);
            _status.Text = "Đang khởi động Word/Excel...";
            _bar.SetBounds(12, 50, 536, 18);
            _list.SetBounds(12, 76, 536, 206);
            _list.View = View.Details;
            _list.FullRowSelect = true;
            _list.HeaderStyle = ColumnHeaderStyle.Nonclickable;
            _list.Columns.Add("File", 300);
            _list.Columns.Add("Kết quả", 210);
            _list.DoubleClick += (s, e) => OpenSelected();

            _keepOpen.SetBounds(12, 295, 220, 24);
            _keepOpen.Text = "Giữ cửa sổ sau khi xong";
            _openFolder.SetBounds(330, 292, 110, 28);
            _openFolder.Text = "Mở thư mục";
            _openFolder.Enabled = false;
            _openFolder.Click += (s, e) => OpenFolder();
            _close.SetBounds(448, 292, 100, 28);
            _close.Text = "Dừng";
            _close.Click += (s, e) => { if (_finished) Close(); else { _cancel = true; _close.Enabled = false; _status.Text = "Đang dừng..."; } };

            Controls.AddRange(new Control[] { _status, _bar, _list, _keepOpen, _openFolder, _close });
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
                        catch (Exception ex) { result = "✘ " + ex.Message; ok = false; }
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
                UI(() => MessageBox.Show(this, ex.Message, Caption, MessageBoxButtons.OK, MessageBoxIcon.Error));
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
                ForeColor = ok ? Color.DarkGreen : Color.Firebrick,
                ToolTipText = file
            };
            _list.Items.Add(item);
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
