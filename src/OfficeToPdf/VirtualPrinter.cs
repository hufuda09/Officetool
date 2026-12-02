using System;
using System.Diagnostics;
using System.IO;
using System.Security.Principal;
using System.Text;
using System.Windows.Forms;

namespace OfficeToPdf
{
    /// <summary>
    /// "Hufuda Printer": a Windows printer that uses the built-in "Microsoft Print to PDF" driver
    /// and writes every job to a fixed spool file. <see cref="PrinterAgent"/> picks the file up and
    /// asks where to save it. Installing/removing the printer needs administrator rights.
    /// </summary>
    internal static class VirtualPrinter
    {
        public const string PrinterName = "Hufuda Printer";
        public const string DriverName = "Microsoft Print to PDF";
        public static readonly string RootDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "HufudaPrinter");
        public static readonly string SpoolDir = Path.Combine(RootDir, "spool");
        public static readonly string SpoolFile = Path.Combine(SpoolDir, "job.pdf");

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
            int code = RunPowerShell(install ? InstallScript() : RemoveScript(), out output);
            if (code != 0 && (install || !quiet))
                MessageBox.Show((install ? "Không cài được máy in ảo \"" : "Không gỡ được máy in ảo \"") + PrinterName + "\".\n\n" +
                                output.Trim(), ProgressForm.Caption, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            else if (code == 0 && !quiet)
                MessageBox.Show(install ? "Đã cài máy in ảo \"" + PrinterName + "\"." : "Đã gỡ máy in ảo \"" + PrinterName + "\".",
                    ProgressForm.Caption, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return code;
        }

        private static string Q(string s) => "'" + s.Replace("'", "''") + "'";

        private static string InstallScript() => $@"
$ErrorActionPreference = 'Stop'
$root = {Q(RootDir)}; $dir = {Q(SpoolDir)}; $port = {Q(SpoolFile)}
$name = {Q(PrinterName)}; $driver = {Q(DriverName)}
New-Item -ItemType Directory -Force -Path $dir | Out-Null
# Users (S-1-5-32-545) may move/delete the PDFs written by the spooler
& icacls $root /grant '*S-1-5-32-545:(OI)(CI)M' /T /Q | Out-Null
if (-not (Get-PrinterDriver -Name $driver -ErrorAction SilentlyContinue)) {{
  try {{ Enable-WindowsOptionalFeature -Online -FeatureName 'Printing-PrintToPDFServices-Features' -All -NoRestart | Out-Null }} catch {{ }}
  if (-not (Get-PrinterDriver -Name $driver -ErrorAction SilentlyContinue)) {{
    try {{ Add-PrinterDriver -Name $driver }} catch {{ throw 'Windows chưa có driver ""Microsoft Print to PDF"". Bật nó trong Windows Features (Microsoft Print to PDF) rồi cài lại.' }}
  }}
}}
if (-not (Get-PrinterPort -Name $port -ErrorAction SilentlyContinue)) {{ Add-PrinterPort -Name $port }}
if (Get-Printer -Name $name -ErrorAction SilentlyContinue) {{
  Set-Printer -Name $name -DriverName $driver -PortName $port
}} else {{
  Add-Printer -Name $name -DriverName $driver -PortName $port
}}
'OK'
";

        private static string RemoveScript() => $@"
$ErrorActionPreference = 'Continue'
$port = {Q(SpoolFile)}; $name = {Q(PrinterName)}
Get-PrintJob -PrinterName $name -ErrorAction SilentlyContinue | Remove-PrintJob -ErrorAction SilentlyContinue
Remove-Printer -Name $name -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 500
Remove-PrinterPort -Name $port -ErrorAction SilentlyContinue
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
}
