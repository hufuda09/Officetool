using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;

namespace OfficeToPdf
{
    /// <summary>
    /// Converts Word/Excel files to PDF through Office automation (late bound, so it works
    /// with any Office version 2010+ and with both 32-bit and 64-bit Office).
    /// Must be used from a single STA thread.
    /// </summary>
    internal sealed class Converter : IDisposable
    {
        public static readonly string[] WordExtensions = { ".doc", ".docx", ".docm", ".dot", ".dotx", ".dotm", ".rtf", ".odt" };
        public static readonly string[] ExcelExtensions = { ".xls", ".xlsx", ".xlsm", ".xlsb", ".xltx", ".xltm", ".ods" };
        public static readonly string[] AllExtensions = WordExtensions.Concat(ExcelExtensions).ToArray();

        private dynamic _word;
        private dynamic _excel;

        public static bool IsSupported(string path)
        {
            var name = Path.GetFileName(path);
            if (name.StartsWith("~$")) return false; // Office lock/owner files
            return AllExtensions.Contains(Path.GetExtension(path).ToLowerInvariant());
        }

        public static string PdfPathFor(string file) => Path.ChangeExtension(file, ".pdf");

        /// <summary>Converts one file; returns the PDF path. Throws with a readable message on failure.</summary>
        public string Convert(string file)
        {
            string pdf = PdfPathFor(file);
            if (File.Exists(pdf))
            {
                try { using (File.Open(pdf, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) { } }
                catch (IOException) { throw new Exception("File PDF đang được mở ở chương trình khác, hãy đóng nó."); }
            }

            string ext = Path.GetExtension(file).ToLowerInvariant();
            try
            {
                if (WordExtensions.Contains(ext)) ConvertWord(file, pdf);
                else ConvertExcel(file, pdf);
            }
            catch (COMException ex) { throw new Exception(Friendly(ex), ex); }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException ex) { throw new Exception(ex.Message, ex); }

            if (!File.Exists(pdf)) throw new Exception("Office không tạo ra file PDF (file có thể trống).");
            return pdf;
        }

        private void ConvertWord(string file, string pdf)
        {
            if (_word == null)
            {
                _word = Create("Word.Application", "Microsoft Word");
                _word.Visible = false;
                _word.DisplayAlerts = 0;               // wdAlertsNone
                TrySet(() => _word.AutomationSecurity = 3); // msoAutomationSecurityForceDisable (no macros)
                TrySet(() => _word.Options.UpdateLinksAtOpen = false);
            }

            dynamic docs = _word.Documents;
            dynamic doc = null;
            try
            {
                // A dummy password turns a password prompt into an error instead of hanging.
                doc = docs.Open(FileName: file, ConfirmConversions: false, ReadOnly: true,
                    AddToRecentFiles: false, PasswordDocument: "\u0001", Revert: false,
                    Visible: false, OpenAndRepair: false, NoEncodingDialog: true);
                doc.ExportAsFixedFormat(
                    OutputFileName: pdf, ExportFormat: 17, OpenAfterExport: false,
                    OptimizeFor: 0, Range: 0, Item: 0, IncludeDocProps: true, KeepIRM: true,
                    CreateBookmarks: 1, DocStructureTags: true, BitmapMissingFonts: true, UseISO19005_1: false);
            }
            finally
            {
                if (doc != null) { try { doc.Close(SaveChanges: 0); } catch { } Release(doc); }
                Release(docs);
            }
        }

        private void ConvertExcel(string file, string pdf)
        {
            if (_excel == null)
            {
                _excel = Create("Excel.Application", "Microsoft Excel");
                _excel.Visible = false;
                _excel.DisplayAlerts = false;
                _excel.ScreenUpdating = false;
                TrySet(() => _excel.AskToUpdateLinks = false);
                TrySet(() => _excel.AutomationSecurity = 3);
                TrySet(() => _excel.EnableEvents = false);
            }

            dynamic books = _excel.Workbooks;
            dynamic wb = null;
            try
            {
                wb = books.Open(Filename: file, UpdateLinks: 0, ReadOnly: true, Password: "\u0001",
                    IgnoreReadOnlyRecommended: true, Notify: false, AddToMru: false);
                wb.ExportAsFixedFormat(Type: 0, Filename: pdf, Quality: 0,
                    IncludeDocProperties: true, IgnorePrintAreas: false, OpenAfterPublish: false);
            }
            finally
            {
                if (wb != null) { try { wb.Close(SaveChanges: false); } catch { } Release(wb); }
                Release(books);
            }
        }

        private static dynamic Create(string progId, string displayName)
        {
            var t = Type.GetTypeFromProgID(progId);
            if (t == null) throw new Exception("Máy chưa cài " + displayName + ".");
            return Activator.CreateInstance(t);
        }

        private static string Friendly(COMException ex)
        {
            string m = ex.Message ?? "";
            if (m.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0 ||
                m.IndexOf("mật khẩu", StringComparison.OrdinalIgnoreCase) >= 0)
                return "File có mật khẩu, hãy mở file và dùng nút PDF trong Word/Excel.";
            return m;
        }

        private static void TrySet(Action a) { try { a(); } catch { } }

        private static void Release(object o)
        {
            if (o != null && Marshal.IsComObject(o)) { try { Marshal.FinalReleaseComObject(o); } catch { } }
        }

        public void Dispose()
        {
            if (_word != null)
            {
                try { _word.Quit(SaveChanges: 0); } catch { }
                Release(_word); _word = null;
            }
            if (_excel != null)
            {
                try { _excel.Quit(); } catch { }
                Release(_excel); _excel = null;
            }
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
        }
    }
}
