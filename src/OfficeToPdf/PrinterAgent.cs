using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Printing;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Microsoft.Win32;

namespace OfficeToPdf
{
    /// <summary>
    /// Background helper for "Hufuda Printer" (started at logon, lives in the tray).
    /// The printer writes each job to a fixed spool file; the agent moves it away as soon as it is
    /// complete and shows the "save PDF" window with a name taken from the print job.
    /// </summary>
    internal sealed class PrinterAgent : ApplicationContext
    {
        private readonly NotifyIcon _tray = new NotifyIcon();
        private readonly Timer _timer = new Timer { Interval = 250 };
        private readonly Queue<string> _jobNames = new Queue<string>();
        private readonly HashSet<int> _seenJobs = new HashSet<int>();
        private readonly Queue<(string file, string name)> _pending = new Queue<(string, string)>();
        private bool _jobApiBroken;
        private long _lastSize = -1;
        private DateTime _lastWrite;
        private bool _showing;
        private string _lastSaved;
        private readonly string _inbox = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OfficeToPdf", "printed");

        public PrinterAgent()
        {
            try { Directory.CreateDirectory(_inbox); } catch { }
            try { _tray.Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { _tray.Icon = SystemIcons.Application; }
            _tray.Text = VirtualPrinter.PrinterName + " - Office to PDF";
            var menu = new ContextMenuStrip { Font = Ui.Body };
            menu.Items.Add(new ToolStripMenuItem(VirtualPrinter.PrinterName + " đang chạy") { Enabled = false });
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Mở file PDF vừa lưu", null, (s, e) => OpenLast());
            menu.Items.Add("Cài lại máy in ảo...", null, (s, e) => StartSelf("--install-printer"));
            menu.Items.Add("Giới thiệu & Hướng dẫn", null, (s, e) => StartSelf("--help"));
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Thoát", null, (s, e) => ExitThread());
            _tray.ContextMenuStrip = menu;
            _tray.DoubleClick += (s, e) => StartSelf("--help");
            _tray.Visible = true;

            // Pick up PDFs left over from a previous session.
            try
            {
                foreach (var f in Directory.GetFiles(_inbox, "*.pdf").OrderBy(File.GetCreationTime))
                    _pending.Enqueue((f, null));
            }
            catch { }

            _timer.Tick += (s, e) => Tick();
            _timer.Start();
        }

        private static void StartSelf(string args)
        {
            try { Process.Start(Application.ExecutablePath, args); } catch { }
        }

        private void OpenLast()
        {
            if (_lastSaved != null && File.Exists(_lastSaved))
                try { Process.Start("explorer.exe", "/select,\"" + _lastSaved + "\""); } catch { }
            else
                _tray.ShowBalloonTip(3000, VirtualPrinter.PrinterName, "Chưa có file PDF nào được lưu.", ToolTipIcon.Info);
        }

        private void Tick()
        {
            SafePollJobNames();
            PollSpoolFile();
            if (!_showing && _pending.Count > 0)
            {
                _showing = true;
                var item = _pending.Dequeue();
                // Show outside the timer tick.
                var t = new Timer { Interval = 10 };
                t.Tick += (s, e) => { t.Stop(); t.Dispose(); try { ShowSave(item.file, item.name); } finally { _showing = false; } };
                t.Start();
            }
        }

        private void SafePollJobNames()
        {
            if (_jobApiBroken) return;
            try { PollJobNames(); }
            catch { _jobApiBroken = true; }
        }

        /// <summary>Remembers the document names of jobs sent to the printer, in order.</summary>
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        private void PollJobNames()
        {
            if (_jobApiBroken) return;
            try { JobWatcher.Poll(_jobNames, _seenJobs); }
            catch (Exception ex) when (ex is TypeLoadException || ex is FileNotFoundException || ex is MissingMethodException)
            { _jobApiBroken = true; } // System.Printing unavailable: fall back to generic names
            catch { /* printer not installed or spooler busy */ }
        }

        /// <summary>Moves the finished spool file into the inbox.</summary>
        private void PollSpoolFile()
        {
            try
            {
                var fi = new FileInfo(VirtualPrinter.SpoolFile);
                if (!fi.Exists || fi.Length == 0) { _lastSize = -1; return; }
                if (fi.Length != _lastSize || fi.LastWriteTimeUtc != _lastWrite)
                {
                    _lastSize = fi.Length; _lastWrite = fi.LastWriteTimeUtc;
                    return; // still growing - wait for the next tick
                }
                // Must be finished: the spooler releases the file at the end of the job.
                using (File.Open(fi.FullName, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) { }
                string target = Path.Combine(_inbox, DateTime.Now.ToString("yyyyMMdd_HHmmss_fff") + ".pdf");
                try { File.Move(fi.FullName, target); }
                catch { File.Copy(fi.FullName, target, true); File.Delete(fi.FullName); }
                _lastSize = -1;
                SafePollJobNames();
                string name = _jobNames.Count > 0 ? _jobNames.Dequeue() : null;
                _pending.Enqueue((target, name));
            }
            catch (IOException) { /* still being written */ }
            catch (UnauthorizedAccessException) { }
        }

        private void ShowSave(string file, string jobName)
        {
            if (!File.Exists(file)) return;
            using (var dlg = new SavePdfForm(CleanName(jobName)))
            {
                if (dlg.ShowDialog() != DialogResult.OK)
                {
                    try { File.Delete(file); } catch { }
                    return;
                }
                string dest = dlg.TargetPath;
                try
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(dest));
                    if (File.Exists(dest)) File.Delete(dest);
                    File.Move(file, dest);
                    _lastSaved = dest;
                    if (dlg.OpenAfter)
                        Process.Start(new ProcessStartInfo(dest) { UseShellExecute = true });
                    else
                        _tray.ShowBalloonTip(3000, "Đã lưu PDF", dest, ToolTipIcon.Info);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Không lưu được file PDF:\n" + ex.Message + "\n\nFile tạm vẫn ở: " + file,
                        VirtualPrinter.PrinterName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        /// <summary>"Microsoft Word - Báo cáo.docx" → "Báo cáo".</summary>
        internal static string CleanName(string jobName)
        {
            string n = (jobName ?? "").Trim();
            n = Regex.Replace(n, @"^(Microsoft (Word|Excel|PowerPoint|Visio|Project|Publisher)( Viewer)?|AutoCAD[^-]*|Notepad|WordPad)\s+-\s+", "", RegexOptions.IgnoreCase);
            n = Regex.Replace(n, @"\s+-\s+(Notepad|WordPad|Paint|Microsoft Edge|Google Chrome)$", "", RegexOptions.IgnoreCase);
            n = Regex.Replace(n, @"\.(docx?|xlsx?|xlsm|xlsb|pptx?|txt|rtf|pdf|dwg|html?|jpe?g|png)$", "", RegexOptions.IgnoreCase);
            if (n.StartsWith("http", StringComparison.OrdinalIgnoreCase) || n.Length == 0)
                n = "Hufuda " + DateTime.Now.ToString("yyyy-MM-dd HHmmss");
            foreach (char c in Path.GetInvalidFileNameChars()) n = n.Replace(c, '_');
            n = n.Trim(' ', '.');
            if (n.Length > 120) n = n.Substring(0, 120).Trim();
            return n;
        }

        protected override void ExitThreadCore()
        {
            _timer.Stop();
            _tray.Visible = false;
            _tray.Dispose();
            base.ExitThreadCore();
        }
    }

    /// <summary>"Lưu PDF" window shown after printing to Hufuda Printer.</summary>
    internal sealed class SavePdfForm : Form
    {
        private const string RegKey = @"Software\OfficeToPdf\HufudaPrinter";
        private readonly TextBox _name = new TextBox(), _folder = new TextBox();
        private readonly CheckBox _open = new CheckBox();

        public string TargetPath { get; private set; }
        public bool OpenAfter => _open.Checked;

        public SavePdfForm(string suggestedName)
        {
            int S(int v) => Ui.S(v);
            Ui.StyleForm(this, VirtualPrinter.PrinterName + " - Lưu PDF", 620, 330);
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            TopMost = true;
            ShowInTaskbar = true;
            int W = ClientSize.Width;

            var header = new HeaderPanel(VirtualPrinter.PrinterName, "Bản in đã sẵn sàng. Đặt tên và chọn nơi lưu file PDF.") { Width = W };

            var host = new Panel { Dock = DockStyle.Fill, BackColor = Ui.Bg, Padding = new Padding(S(16), S(16), S(16), S(16)) };
            var card = new CardPanel();
            card.SetBounds(S(16), S(16), W - S(32), S(150));
            int cw = card.Width;

            var l1 = Ui.Label("Tên file", Ui.Body, Ui.Muted); l1.SetBounds(S(16), S(18), S(90), S(28));
            _name.SetBounds(S(110), S(20), cw - S(110) - S(16) - S(50), S(26));
            _name.Text = suggestedName;
            var ext = Ui.Label(".pdf", Ui.Body, Ui.Muted); ext.SetBounds(cw - S(16) - S(44), S(18), S(44), S(28));

            var l2 = Ui.Label("Thư mục", Ui.Body, Ui.Muted); l2.SetBounds(S(16), S(60), S(90), S(28));
            _folder.SetBounds(S(110), S(62), cw - S(110) - S(16) - S(110) - S(10), S(26));
            _folder.Text = LoadSetting("Folder", Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments));
            var browse = new RoundButton("Chọn...");
            browse.SetBounds(cw - S(16) - S(110), S(58), S(110), S(34));
            browse.Click += (s, e) =>
            {
                using (var d = new FolderBrowserDialog { Description = "Chọn thư mục lưu PDF", SelectedPath = _folder.Text, ShowNewFolderButton = true })
                    if (d.ShowDialog(this) == DialogResult.OK) _folder.Text = d.SelectedPath;
            };

            _open.Text = "Mở file PDF sau khi lưu";
            _open.Checked = LoadSetting("OpenAfter", "1") == "1";
            _open.BackColor = Color.Transparent;
            _open.SetBounds(S(110), S(104), S(300), S(28));

            foreach (var t in new[] { _name, _folder }) { t.BorderStyle = BorderStyle.FixedSingle; t.Font = Ui.Body; }
            card.Controls.AddRange(new Control[] { l1, _name, ext, l2, _folder, browse, _open });
            host.Controls.Add(card);

            var footer = new FooterPanel { Width = W };
            var save = new RoundButton("Lưu PDF", true);
            save.SetBounds(W - S(20) - S(110) - S(10) - S(140), S(16), S(140), S(36));
            var cancel = new RoundButton("Hủy");
            cancel.SetBounds(W - S(20) - S(110), S(16), S(110), S(36));
            save.Click += (s, e) => Accept();
            cancel.Click += (s, e) => { DialogResult = DialogResult.Cancel; Close(); };
            footer.Controls.AddRange(new Control[] { save, cancel });
            AcceptButton = save;
            CancelButton = cancel;

            Controls.Add(host);
            Controls.Add(footer);
            Controls.Add(header);
            Shown += (s, e) => { Activate(); _name.Focus(); _name.SelectAll(); };
        }

        private void Accept()
        {
            string name = _name.Text.Trim();
            if (name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)) name = name.Substring(0, name.Length - 4);
            foreach (char c in Path.GetInvalidFileNameChars()) name = name.Replace(c, '_');
            if (name.Length == 0) { _name.Focus(); return; }
            string folder = _folder.Text.Trim().Trim('"');
            if (folder.Length == 0 || !Path.IsPathRooted(folder))
            {
                MessageBox.Show(this, "Anh chọn thư mục lưu giúp em.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            string path = Path.Combine(folder, name + ".pdf");
            if (File.Exists(path))
            {
                var r = MessageBox.Show(this, "File đã tồn tại. Ghi đè?\n" + path + "\n\n(Chọn No để tự thêm số vào tên)", Text,
                    MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
                if (r == DialogResult.Cancel) return;
                if (r == DialogResult.No)
                    for (int n = 2; File.Exists(path); n++) path = Path.Combine(folder, $"{name} ({n}).pdf");
            }
            SaveSetting("Folder", folder);
            SaveSetting("OpenAfter", _open.Checked ? "1" : "0");
            TargetPath = path;
            DialogResult = DialogResult.OK;
            Close();
        }

        private static string LoadSetting(string name, string def)
        {
            try { using (var k = Registry.CurrentUser.OpenSubKey(RegKey)) return (k?.GetValue(name) as string) ?? def; }
            catch { return def; }
        }

        private static void SaveSetting(string name, string value)
        {
            try { using (var k = Registry.CurrentUser.CreateSubKey(RegKey)) k.SetValue(name, value); } catch { }
        }
    }

    /// <summary>Kept separate so a missing System.Printing (WPF) assembly cannot break the agent.</summary>
    internal static class JobWatcher
    {
        private static LocalPrintServer _server;

        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        public static void Poll(Queue<string> names, HashSet<int> seen)
        {
            if (_server == null) _server = new LocalPrintServer();
            using (var q = _server.GetPrintQueue(VirtualPrinter.PrinterName))
            {
                q.Refresh();
                foreach (var j in q.GetPrintJobInfoCollection().Cast<PrintSystemJobInfo>().OrderBy(j => j.JobIdentifier))
                {
                    if (seen.Add(j.JobIdentifier)) names.Enqueue(j.Name);
                    j.Dispose();
                }
            }
        }
    }
}
