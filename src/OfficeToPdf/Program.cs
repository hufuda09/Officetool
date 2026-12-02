using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Pipes;
using System.Linq;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace OfficeToPdf
{
    internal static class Program
    {
        // Explorer starts one process per selected file. The first process becomes the
        // "owner": it collects the paths sent by the others through a named pipe and
        // converts everything with a single Word / Excel instance.
        private static string Id = "OfficeToPdf_" + Environment.UserName.GetHashCode().ToString("X8");
        private static string MutexName => @"Local\" + Id;
        private static string PipeName => Id;
        private static bool _combine, _print;

        /// <summary>Files accepted in the current mode (combine also takes PDFs).</summary>
        internal static bool Accept(string path) =>
            Converter.IsSupported(path) ||
            ((_combine || _print) && Path.GetExtension(path).Equals(".pdf", StringComparison.OrdinalIgnoreCase));

        [STAThread]
        private static int Main(string[] args)
        {
            Ui.Init();
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            if (args.Length > 0)
            {
                string a0 = args[0].ToLowerInvariant();
                bool quiet = args.Any(a => a.Equals("--quiet", StringComparison.OrdinalIgnoreCase));
                if (a0 == "--install-printer") return VirtualPrinter.Run(true, quiet);
                if (a0 == "--remove-printer") return VirtualPrinter.Run(false, quiet);
                if (a0 == "--printer-agent")
                {
                    using (var m = new Mutex(false, @"Local\OfficeToPdf_PrinterAgent"))
                    {
                        bool mine;
                        try { mine = m.WaitOne(0); } catch (AbandonedMutexException) { mine = true; }
                        if (!mine) return 0;
                        Application.Run(new PrinterAgent());
                        return 0;
                    }
                }
            }

            // No arguments (Start menu) or --help: show the introduction / guide window.
            if (args.Length == 0 || args[0].Equals("--help", StringComparison.OrdinalIgnoreCase))
            {
                EnsureAgentRunning();
                Application.Run(new HelpForm());
                return 0;
            }
            bool pick = args[0].Equals("--pick", StringComparison.OrdinalIgnoreCase);
            if (pick) args = new string[0];
            else if (args.Length > 0 && args[0].Equals("--combine", StringComparison.OrdinalIgnoreCase))
            {
                _combine = true;
                Id += "_combine";
                args = args.Skip(1).ToArray();
            }
            else if (args.Length > 0 && args[0].Equals("--print", StringComparison.OrdinalIgnoreCase))
            {
                _print = true;
                Id += "_print";
                args = args.Skip(1).ToArray();
            }

            List<string> files = ExpandArgs(args);

            if (files.Count == 0)
            {
                if (args.Length > 0 || (!pick && !_combine && !_print))
                {
                    MessageBox.Show(_combine || _print ? "Không tìm thấy file PDF/Word/Excel nào." : "Không tìm thấy file Word/Excel nào để chuyển.", ProgressForm.Caption,
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return 1;
                }
                files = PickFiles();
                if (files.Count == 0) return 0;
            }

            using (var mutex = new Mutex(false, MutexName))
            {
                bool owner = false;
                var deadline = DateTime.UtcNow.AddSeconds(8);
                while (!owner)
                {
                    try { owner = mutex.WaitOne(0); }
                    catch (AbandonedMutexException) { owner = true; }
                    if (owner) break;
                    if (TrySend(files)) return 0;
                    if (DateTime.UtcNow > deadline) break;
                }

                var queue = new WorkQueue();
                queue.AddRange(files);
                var server = new PipeServer(PipeName, queue);
                server.Start();

                Action stopAccepting = () =>
                {
                    // Stop accepting new files before releasing ownership so that a late
                    // process either reaches us or becomes the next owner.
                    server.Stop();
                    if (owner) { try { mutex.ReleaseMutex(); } catch { } owner = false; }
                };

                if (_combine || _print)
                {
                    Application.Run(new CombineForm(queue, stopAccepting, _print));
                    stopAccepting();
                    return 0;
                }

                var form = new ProgressForm(queue, stopAccepting);
                Application.Run(form);
                if (owner) { try { mutex.ReleaseMutex(); } catch { } }
                return form.FailedCount == 0 ? 0 : 2;
            }
        }

        /// <summary>Starts the Hufuda Printer agent when the printer exists (it normally starts at logon).</summary>
        private static void EnsureAgentRunning()
        {
            try
            {
                if (!VirtualPrinter.IsInstalled()) return;
                bool running;
                using (var m = new Mutex(false, @"Local\OfficeToPdf_PrinterAgent"))
                {
                    try { running = !m.WaitOne(0); if (!running) m.ReleaseMutex(); }
                    catch (AbandonedMutexException) { running = false; }
                }
                if (!running) System.Diagnostics.Process.Start(Application.ExecutablePath, "--printer-agent");
            }
            catch { }
        }

        private static bool TrySend(List<string> files)
        {
            try
            {
                using (var client = new NamedPipeClientStream(".", PipeName, PipeDirection.Out))
                {
                    client.Connect(300);
                    var data = Encoding.UTF8.GetBytes(string.Join("\n", files) + "\n\0");
                    client.Write(data, 0, data.Length);
                    client.Flush();
                    client.WaitForPipeDrain();
                }
                return true;
            }
            catch { return false; }
        }

        private static List<string> PickFiles()
        {
            using (var dlg = new OpenFileDialog())
            {
                dlg.Title = "Chọn file Word/Excel cần chuyển sang PDF";
                dlg.Multiselect = true;
                dlg.Filter = (_combine || _print ? "PDF, Word và Excel|*.pdf;" : "Word và Excel|") + string.Join(";", Converter.AllExtensions.Select(e => "*" + e)) +
                             "|Tất cả file|*.*";
                return dlg.ShowDialog() == DialogResult.OK ? ExpandArgs(dlg.FileNames) : new List<string>();
            }
        }

        /// <summary>Accepts files and folders (folders are scanned, not recursively).</summary>
        internal static List<string> ExpandArgs(IEnumerable<string> args)
        {
            var result = new List<string>();
            foreach (var raw in args)
            {
                var a = raw.Trim().Trim('"');
                if (a.Length == 0) continue;
                try
                {
                    if (Directory.Exists(a))
                        result.AddRange(Directory.GetFiles(a).Where(Accept).OrderBy(f => f));
                    else if (File.Exists(a) && Accept(a))
                        result.Add(Path.GetFullPath(a));
                }
                catch { }
            }
            return result;
        }
    }

    internal sealed class WorkQueue
    {
        private readonly object _lock = new object();
        private readonly Queue<string> _items = new Queue<string>();
        private readonly HashSet<string> _seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        public int Total { get; private set; }

        public List<string> TakeAll()
        {
            lock (_lock) { var l = _items.ToList(); _items.Clear(); return l; }
        }

        public void AddRange(IEnumerable<string> files)
        {
            lock (_lock)
                foreach (var f in files)
                    if (_seen.Add(f)) { _items.Enqueue(f); Total++; }
        }

        public bool TryTake(out string file)
        {
            lock (_lock)
            {
                if (_items.Count > 0) { file = _items.Dequeue(); return true; }
                file = null; return false;
            }
        }
    }

    internal sealed class PipeServer
    {
        private readonly string _name;
        private readonly WorkQueue _queue;
        private volatile bool _stopped;
        private Thread _thread;

        public PipeServer(string name, WorkQueue queue) { _name = name; _queue = queue; }

        public void Start()
        {
            _thread = new Thread(Loop) { IsBackground = true, Name = "pipe" };
            _thread.Start();
        }

        public void Stop()
        {
            _stopped = true;
            try { _thread?.Join(2000); } catch { }
        }

        private void Loop()
        {
            while (!_stopped)
            {
                try
                {
                    using (var s = new NamedPipeServerStream(_name, PipeDirection.In, 1,
                               PipeTransmissionMode.Byte, PipeOptions.Asynchronous))
                    {
                        var wait = s.WaitForConnectionAsync();
                        while (!wait.Wait(150))
                            if (_stopped) return;
                        var ms = new MemoryStream();
                        s.CopyTo(ms);
                        var text = Encoding.UTF8.GetString(ms.ToArray()).TrimEnd('\0', '\n');
                        var files = Program.ExpandArgs(text.Split('\n'));
                        _queue.AddRange(files);
                    }
                }
                catch
                {
                    if (_stopped) return;
                    Thread.Sleep(50);
                }
            }
        }
    }
}
