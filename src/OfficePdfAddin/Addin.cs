using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OfficePdfAddin
{
    /// <summary>
    /// COM add-in loaded by both Word and Excel. Adds a "PDF nhanh" group to the Home tab.
    /// </summary>
    [ComVisible(true)]
    [Guid("CCE93035-63DF-4C6E-AA2E-695D0944A668")]
    [ProgId("OfficeToPdf.Addin")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class Addin : IDTExtensibility2, IRibbonExtensibility
    {
        private dynamic _app;
        private bool _isWord;
        private bool _isExcel;

        private const string Caption = "Office to PDF";

        public Addin()
        {
            Log.Write("Addin created, CLR " + Environment.Version + ", " + typeof(Addin).Assembly.Location);
        }

        // ---------- IDTExtensibility2 ----------
        public void OnConnection(object Application, int ConnectMode, object AddInInst, ref Array custom)
        {
            _app = Application;
            string name = "";
            try { name = (string)_app.Name; } catch { }
            _isWord = name.IndexOf("Word", StringComparison.OrdinalIgnoreCase) >= 0;
            _isExcel = name.IndexOf("Excel", StringComparison.OrdinalIgnoreCase) >= 0;
            Log.Write("OnConnection host=" + name + " mode=" + ConnectMode);
        }

        public void OnDisconnection(int RemoveMode, ref Array custom)
        {
            Log.Write("OnDisconnection mode=" + RemoveMode);
            if (_app != null)
            {
                try { Marshal.ReleaseComObject((object)_app); } catch { }
                _app = null;
            }
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        // ---------- IRibbonExtensibility ----------
        public string GetCustomUI(string RibbonID)
        {
            Log.Write("GetCustomUI " + RibbonID);
            if (RibbonID == "Microsoft.Word.Document")
                return Ribbon(
                    Button("pdfQuick", "Xuất PDF", "Lưu file PDF cùng thư mục, cùng tên với tài liệu.", true) +
                    Button("pdfSaveAs", "Lưu PDF ở...", "Chọn nơi lưu file PDF.", false) +
                    HelpButton());
            if (RibbonID == "Microsoft.Excel.Workbook")
                return Ribbon(
                    Button("pdfQuick", "PDF cả file", "Xuất toàn bộ các sheet thành 1 file PDF, lưu cạnh file Excel.", true) +
                    Button("pdfSheet", "PDF sheet này", "Chỉ xuất sheet đang mở thành PDF.", false) +
                    Button("pdfSaveAs", "Lưu PDF ở...", "Xuất toàn bộ file và chọn nơi lưu PDF.", false) +
                    HelpButton());
            return null;
        }

        private static string Ribbon(string buttons) =>
            "<customUI xmlns=\"http://schemas.microsoft.com/office/2006/01/customui\">" +
            "<ribbon><tabs><tab idMso=\"TabHome\">" +
            "<group id=\"OfficeToPdfGroup\" label=\"PDF nhanh\">" + buttons + "</group>" +
            "</tab></tabs></ribbon></customUI>";

        private static string Button(string id, string label, string tip, bool large) =>
            $"<button id=\"{id}\" label=\"{label}\" screentip=\"{label}\" supertip=\"{tip}\" " +
            $"size=\"{(large ? "large" : "normal")}\" imageMso=\"FileSaveAsPdfOrXps\" onAction=\"OnPdfButton\"/>";

        private static string HelpButton() =>
            "<button id=\"pdfHelp\" label=\"Hướng dẫn\" screentip=\"Giới thiệu &amp; Hướng dẫn\" " +
            "supertip=\"Xem hướng dẫn các chức năng: xuất PDF, Convert/Combine/Print PDF khi chuột phải.\" " +
            "size=\"normal\" imageMso=\"Help\" onAction=\"OnPdfButton\"/>";

        // ---------- Ribbon callback ----------
        public void OnPdfButton(IRibbonControl control)
        {
            try
            {
                string id = control.Id;
                if (id == "pdfHelp")
                {
                    string exe = Path.Combine(Path.GetDirectoryName(typeof(Addin).Assembly.Location), "OfficeToPdf.exe");
                    Process.Start(new ProcessStartInfo(exe, "--help") { UseShellExecute = true });
                    return;
                }
                if (_isWord) ExportWord(id == "pdfSaveAs");
                else if (_isExcel) ExportExcel(sheetOnly: id == "pdfSheet", askPath: id == "pdfSaveAs");
            }
            catch (COMException ex)
            {
                ShowError(ex);
            }
            catch (Exception ex)
            {
                ShowError(ex);
            }
        }

        private void ExportWord(bool askPath)
        {
            dynamic doc;
            try { doc = _app.ActiveDocument; }
            catch { Info("Chưa có tài liệu nào đang mở."); return; }

            string pdf = DefaultPdfPath((string)doc.FullName, (string)doc.Path, (string)doc.Name);
            if (askPath || pdf == null)
            {
                pdf = AskSavePath(pdf ?? Path.ChangeExtension((string)doc.Name, ".pdf"));
                if (pdf == null) return;
            }
            if (!EnsureWritable(pdf)) return;

            Cursor.Current = Cursors.WaitCursor;
            doc.ExportAsFixedFormat(
                OutputFileName: pdf,
                ExportFormat: 17,          // wdExportFormatPDF
                OpenAfterExport: false,
                OptimizeFor: 0,            // wdExportOptimizeForPrint
                Range: 0,                  // wdExportAllDocument
                Item: 0,                   // wdExportDocumentContent
                IncludeDocProps: true,
                KeepIRM: true,
                CreateBookmarks: 1,        // wdExportCreateHeadingBookmarks
                DocStructureTags: true,
                BitmapMissingFonts: true,
                UseISO19005_1: false);
            Done(pdf);
        }

        private void ExportExcel(bool sheetOnly, bool askPath)
        {
            dynamic wb;
            try { wb = _app.ActiveWorkbook; } catch { wb = null; }
            if (wb == null) { Info("Chưa có file Excel nào đang mở."); return; }

            string pdf = DefaultPdfPath((string)wb.FullName, (string)wb.Path, (string)wb.Name);
            dynamic target = wb;
            if (sheetOnly)
            {
                target = _app.ActiveSheet;
                if (pdf != null)
                    pdf = Path.Combine(Path.GetDirectoryName(pdf),
                        Path.GetFileNameWithoutExtension(pdf) + " - " + SafeName((string)target.Name) + ".pdf");
            }
            if (askPath || pdf == null)
            {
                pdf = AskSavePath(pdf != null ? Path.GetFileName(pdf) : Path.GetFileNameWithoutExtension((string)wb.Name) + ".pdf");
                if (pdf == null) return;
            }
            if (!EnsureWritable(pdf)) return;

            Cursor.Current = Cursors.WaitCursor;
            target.ExportAsFixedFormat(
                Type: 0,                   // xlTypePDF
                Filename: pdf,
                Quality: 0,                // xlQualityStandard
                IncludeDocProperties: true,
                IgnorePrintAreas: false,
                OpenAfterPublish: false);
            Done(pdf);
        }

        // ---------- helpers ----------

        /// <summary>Returns "same folder, same name .pdf", or null when the file is unsaved or lives in the cloud.</summary>
        private static string DefaultPdfPath(string fullName, string folder, string name)
        {
            if (string.IsNullOrEmpty(folder)) return null;
            if (fullName.StartsWith("http", StringComparison.OrdinalIgnoreCase)) return null;
            return Path.Combine(folder, Path.GetFileNameWithoutExtension(name) + ".pdf");
        }

        private static string SafeName(string s)
        {
            foreach (char c in Path.GetInvalidFileNameChars()) s = s.Replace(c, '_');
            return s;
        }

        private string AskSavePath(string suggested)
        {
            using (var dlg = new SaveFileDialog())
            {
                dlg.Title = "Lưu file PDF";
                dlg.Filter = "PDF (*.pdf)|*.pdf";
                dlg.FileName = Path.GetFileName(suggested);
                string dir = Path.GetDirectoryName(suggested);
                dlg.InitialDirectory = !string.IsNullOrEmpty(dir) && Directory.Exists(dir)
                    ? dir : Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
                dlg.OverwritePrompt = true;
                return dlg.ShowDialog(Owner()) == DialogResult.OK ? dlg.FileName : null;
            }
        }

        private bool EnsureWritable(string pdf)
        {
            if (!File.Exists(pdf)) return true;
            try
            {
                using (File.Open(pdf, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) { }
                return true;
            }
            catch (IOException)
            {
                Info("File PDF đang được mở ở chương trình khác, hãy đóng nó rồi thử lại:\n" + pdf);
                return false;
            }
        }

        private void Done(string pdf)
        {
            Cursor.Current = Cursors.Default;
            var r = MessageBox.Show(Owner(), "Đã xuất PDF:\n" + pdf + "\n\nMở file PDF ngay?", Caption,
                MessageBoxButtons.YesNo, MessageBoxIcon.Information);
            if (r == DialogResult.Yes)
            {
                try { Process.Start(new ProcessStartInfo(pdf) { UseShellExecute = true }); } catch { }
            }
        }

        private void Info(string msg) =>
            MessageBox.Show(Owner(), msg, Caption, MessageBoxButtons.OK, MessageBoxIcon.Information);

        private void ShowError(Exception ex)
        {
            Log.Write("Export error: " + ex);
            Cursor.Current = Cursors.Default;
            string log = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OfficeToPdf", "addin.log");
            MessageBox.Show(Owner(),
                "Lỗi ở bước: Xuất PDF từ " + (_isWord ? "Word" : "Excel") + "\n" +
                "Mã lỗi: 0x" + ex.HResult.ToString("X8") + "\n\n" + ex.Message +
                "\n\nChụp màn hình gửi Claude. Bấm Ctrl+C để copy nội dung hộp thoại này.\nFile log: " + log,
                Caption, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        private IWin32Window Owner()
        {
            try
            {
                long h = _isWord ? (long)_app.ActiveWindow.Hwnd : (long)_app.Hwnd;
                return new WindowHandle(new IntPtr(h));
            }
            catch { return null; }
        }

        private sealed class WindowHandle : IWin32Window
        {
            public WindowHandle(IntPtr h) { Handle = h; }
            public IntPtr Handle { get; }
        }
    }
}
