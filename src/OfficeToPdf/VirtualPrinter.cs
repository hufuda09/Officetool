using System;
using System.Diagnostics;
using System.IO;
using System.Security.Principal;
using System.Text;
using System.Windows.Forms;

namespace OfficeToPdf
{
    /// <summary>
    /// "Hufuda Printer": a Windows printer that writes every job to a fixed spool file.
    /// With Ghostscript shipped (gs\gswin64c.exe) it uses Windows' built-in PostScript driver and the
    /// agent converts job.ps to PDF, keeping lines and text as vectors. Otherwise it falls back to the
    /// "Microsoft Print to PDF" driver, which turns some drawings (AutoCAD plots with transparent
    /// images, merged lines) into a page of pictures. <see cref="PrinterAgent"/> picks the file up and
    /// asks where to save it. Installing/removing the printer needs administrator rights.
    /// </summary>
    internal static class VirtualPrinter
    {
        public const string PrinterName = "Hufuda Printer";
        public const string PdfDriver = "Microsoft Print to PDF", PsDriver = "MS Publisher Imagesetter", PsDriverFallback = "Microsoft PS Class Driver";
        public static readonly string GsExe = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "gs", "gswin64c.exe");
        /// <summary>True when jobs go through PostScript + Ghostscript (vector PDF).</summary>
        public static bool UsePostScript => Environment.Is64BitOperatingSystem && File.Exists(GsExe);
        public static string DriverName => UsePostScript ? PsDriver : PdfDriver;
        public static readonly string RootDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "HufudaPrinter");
        public static readonly string SpoolDir = Path.Combine(RootDir, "spool");
        public static readonly string SpoolPdf = Path.Combine(SpoolDir, "job.pdf"), SpoolPs = Path.Combine(SpoolDir, "job.ps");
        public static string SpoolFile => UsePostScript ? SpoolPs : SpoolPdf;

        public static bool IsAdmin()
        {
            try { return new WindowsPrincipal(WindowsIdentity.GetCurrent()).IsInRole(WindowsBuiltInRole.Administrator); }
            catch { return false; }
        }

        /// <summary>--install-printer / --remove-printer entry point. Elevates itself when needed.</summary>
        public static int Run(bool install, bool quiet)
        {
            if (!IsAdmin())
            {
                try
                {
                    var psi = new ProcessStartInfo(Application.ExecutablePath,
                        (install ? "--install-printer" : "--remove-printer") + (quiet ? " --quiet" : ""))
                    { UseShellExecute = true, Verb = "runas" };
                    using (var p = Process.Start(psi)) { p.WaitForExit(); return p.ExitCode; }
                }
                catch (Exception ex)
                {
                    if (!quiet) MessageBox.Show("Cần quyền Administrator để " + (install ? "cài" : "gỡ") +
                        " máy in ảo.\n\n" + ex.Message, ProgressForm.Caption, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return 5;
                }
            }

            string output;
            if (install) PaperForms.AddLargeSizes();
            int code = RunPowerShell(install ? InstallScript() : RemoveScript(), out output);
            if (code != 0 && (install || !quiet))
                ErrorBox.Show(null, (install ? "Cài" : "Gỡ") + " máy in ảo " + PrinterName,
                    output.Trim() + "\r\n\r\nMã thoát PowerShell: " + code);
            else if (code == 0 && !quiet)
                MessageBox.Show(install ? "Đã cài máy in ảo \"" + PrinterName + "\"." : "Đã gỡ máy in ảo \"" + PrinterName + "\".",
                    ProgressForm.Caption, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return code;
        }

        private static string Q(string s) => "'" + s.Replace("'", "''") + "'";

        private static string InstallScript() => $@"
$ErrorActionPreference = 'Stop'
$root = {Q(RootDir)}; $dir = {Q(SpoolDir)}; $port = {Q(SpoolFile)}
$name = {Q(PrinterName)}; $driver = {Q(DriverName)}; $ps = {(UsePostScript ? "$true" : "$false")}
New-Item -ItemType Directory -Force -Path $dir | Out-Null
# Users (S-1-5-32-545) may move/delete the PDFs written by the spooler
& icacls $root /grant '*S-1-5-32-545:(OI)(CI)M' /T /Q | Out-Null
if ($ps -and -not (Get-PrinterDriver -Name $driver -ErrorAction SilentlyContinue)) {{
  # In-box PostScript driver with custom page sizes (colour, up to 864 x 1105 mm = A1); fall back to the PS class driver (A4/Letter only)
  try {{ Add-PrinterDriver -Name $driver }} catch {{
    $driver = {Q(PsDriverFallback)}
    if (-not (Get-PrinterDriver -Name $driver -ErrorAction SilentlyContinue)) {{
      try {{ Add-PrinterDriver -Name $driver }} catch {{ throw 'Không cài được driver PostScript của Windows: ' + $_.Exception.Message }}
    }}
  }}
}}
if (-not (Get-PrinterDriver -Name $driver -ErrorAction SilentlyContinue)) {{
  try {{ Enable-WindowsOptionalFeature -Online -FeatureName 'Printing-PrintToPDFServices-Features' -All -NoRestart | Out-Null }} catch {{ }}
  if (-not (Get-PrinterDriver -Name $driver -ErrorAction SilentlyContinue)) {{
    try {{ Add-PrinterDriver -Name $driver }} catch {{ throw 'Windows chưa có driver ""Microsoft Print to PDF"". Bật nó trong Windows Features (Microsoft Print to PDF) rồi cài lại.' }}
  }}
}}
if (-not (Get-PrinterPort -Name $port -ErrorAction SilentlyContinue)) {{ Add-PrinterPort -Name $port }}
if (Get-Printer -Name $name -ErrorAction SilentlyContinue) {{
  Get-PrintJob -PrinterName $name -ErrorAction SilentlyContinue | Remove-PrintJob -ErrorAction SilentlyContinue
  Set-Printer -Name $name -DriverName $driver -PortName $port
}} else {{
  Add-Printer -Name $name -DriverName $driver -PortName $port
}}
# drop the other spool port left by an older version
foreach ($p in @({Q(SpoolPdf)}, {Q(SpoolPs)})) {{ if ($p -ne $port) {{ Remove-PrinterPort -Name $p -ErrorAction SilentlyContinue }} }}
'OK'
";

        private static string RemoveScript() => $@"
$ErrorActionPreference = 'Continue'
$name = {Q(PrinterName)}
Get-PrintJob -PrinterName $name -ErrorAction SilentlyContinue | Remove-PrintJob -ErrorAction SilentlyContinue
Remove-Printer -Name $name -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 500
Remove-PrinterPort -Name {Q(SpoolPdf)} -ErrorAction SilentlyContinue
Remove-PrinterPort -Name {Q(SpoolPs)} -ErrorAction SilentlyContinue
Remove-Item -Recurse -Force {Q(RootDir)} -ErrorAction SilentlyContinue
'OK'
";

        private static int RunPowerShell(string script, out string output)
        {
            var psi = new ProcessStartInfo("powershell.exe",
                "-NoProfile -NonInteractive -ExecutionPolicy Bypass -EncodedCommand " +
                Convert.ToBase64String(Encoding.Unicode.GetBytes(script)))
            {
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                StandardOutputEncoding = Encoding.UTF8,
                StandardErrorEncoding = Encoding.UTF8
            };
            try
            {
                using (var p = Process.Start(psi))
                {
                    string err = p.StandardError.ReadToEnd();
                    string outp = p.StandardOutput.ReadToEnd();
                    p.WaitForExit();
                    output = string.IsNullOrWhiteSpace(err) ? outp : err;
                    return p.ExitCode;
                }
            }
            catch (Exception ex) { output = ex.Message; return 1; }
        }

        public static bool IsInstalled()
        {
            try
            {
                foreach (string p in System.Drawing.Printing.PrinterSettings.InstalledPrinters)
                    if (string.Equals(p, PrinterName, StringComparison.OrdinalIgnoreCase)) return true;
            }
            catch { }
            return false;
        }
    }

    /// <summary>
    /// Adds the ISO A-sizes Windows lacks (A1, A2, A0) as printer forms so PostScript drivers with
    /// custom page sizes list them (AutoCAD, etc.). Needs administrator rights; existing forms are kept.
    /// </summary>
    internal static class PaperForms
    {
        [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential, CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
        private struct FORM_INFO_1
        {
            public uint Flags;
            public string Name;
            public int Width, Height;                       // thousandths of a millimetre
            public int Left, Top, Right, Bottom;            // imageable area
        }

        [System.Runtime.InteropServices.DllImport("winspool.drv", CharSet = System.Runtime.InteropServices.CharSet.Unicode, SetLastError = true)]
        private static extern bool OpenPrinter(string name, out IntPtr h, IntPtr defaults);
        [System.Runtime.InteropServices.DllImport("winspool.drv", SetLastError = true)]
        private static extern bool ClosePrinter(IntPtr h);
        [System.Runtime.InteropServices.DllImport("winspool.drv", CharSet = System.Runtime.InteropServices.CharSet.Unicode, SetLastError = true)]
        private static extern bool AddForm(IntPtr h, int level, ref FORM_INFO_1 form);

        public static void AddLargeSizes()
        {
            IntPtr h;
            try { if (!OpenPrinter(null, out h, IntPtr.Zero)) return; } catch { return; }
            try
            {
                foreach (var (name, w, hgt) in new[] { ("A2", 420, 594), ("A1", 594, 841), ("A0", 841, 1189) })
                {
                    var f = new FORM_INFO_1 { Flags = 0, Name = name, Width = w * 1000, Height = hgt * 1000, Right = w * 1000, Bottom = hgt * 1000 };
                    AddForm(h, 1, ref f); // fails with ERROR_FILE_EXISTS when Windows already has it - fine
                }
            }
            catch { }
            finally { ClosePrinter(h); }
        }
    }
}
