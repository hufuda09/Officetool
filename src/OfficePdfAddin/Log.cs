using System;
using System.IO;

namespace OfficePdfAddin
{
    /// <summary>Tiny diagnostic log: %LOCALAPPDATA%\OfficeToPdf\addin.log (kept under 200 KB).</summary>
    internal static class Log
    {
        private static readonly string PathName = System.IO.Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OfficeToPdf", "addin.log");

        public static void Write(string msg)
        {
            try
            {
                Directory.CreateDirectory(System.IO.Path.GetDirectoryName(PathName));
                var fi = new FileInfo(PathName);
                if (fi.Exists && fi.Length > 200_000) fi.Delete();
                File.AppendAllText(PathName,
                    $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} [{System.Diagnostics.Process.GetCurrentProcess().ProcessName} {(Environment.Is64BitProcess ? "x64" : "x86")}] {msg}{Environment.NewLine}");
            }
            catch { }
        }
    }
}
