using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;

namespace OfficeToPdf
{
    /// <summary>
    /// Minimal PDFium binding (pdfium.dll from the bblanchon.PDFium.Win32 package, x86\ and x64\ next to the exe).
    /// PDFium is the PDF engine of Chrome: it handles non-embedded / CID fonts that Windows' built-in
    /// PDF engine renders wrongly (missing or jumbled text). Not thread-safe: use from one thread at a time.
    /// </summary>
    internal static class Pdfium
    {
        private const string Dll = "pdfium";
        public const int FPDF_ANNOT = 0x01, FPDF_GRAYSCALE = 0x08, FPDF_PRINTING = 0x800, FPDF_NO_SMOOTHPATH = 0x4000;

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)] private static extern bool SetDllDirectory(string path);
        [DllImport(Dll)] private static extern void FPDF_InitLibrary();
        [DllImport(Dll)] private static extern IntPtr FPDF_LoadMemDocument(IntPtr data, int size, string password);
        [DllImport(Dll)] private static extern void FPDF_CloseDocument(IntPtr doc);
        [DllImport(Dll)] private static extern int FPDF_GetPageCount(IntPtr doc);
        [DllImport(Dll)] private static extern uint FPDF_GetLastError();
        [DllImport(Dll)] public static extern IntPtr FPDF_LoadPage(IntPtr doc, int index);
        [DllImport(Dll)] public static extern void FPDF_ClosePage(IntPtr page);
        [DllImport(Dll)] public static extern float FPDF_GetPageWidthF(IntPtr page);
        [DllImport(Dll)] public static extern float FPDF_GetPageHeightF(IntPtr page);
        [DllImport(Dll)] public static extern void FPDF_RenderPage(IntPtr hdc, IntPtr page, int x, int y, int w, int h, int rotate, int flags);
        [DllImport(Dll)] private static extern IntPtr FPDFBitmap_Create(int w, int h, int alpha);
        [DllImport(Dll)] private static extern void FPDFBitmap_FillRect(IntPtr bmp, int l, int t, int w, int h, uint color);
        [DllImport(Dll)] private static extern IntPtr FPDFBitmap_GetBuffer(IntPtr bmp);
        [DllImport(Dll)] private static extern int FPDFBitmap_GetStride(IntPtr bmp);
        [DllImport(Dll)] private static extern void FPDFBitmap_Destroy(IntPtr bmp);
        [DllImport(Dll)] private static extern void FPDF_RenderPageBitmap(IntPtr bmp, IntPtr page, int x, int y, int w, int h, int rotate, int flags);

        private static bool _init;
        private static readonly object Gate = new object();

        /// <summary>True when pdfium.dll could be loaded.</summary>
        public static bool Available
        {
            get
            {
                try { Init(); return true; }
                catch (Exception ex) when (ex is DllNotFoundException || ex is EntryPointNotFoundException || ex is BadImageFormatException) { return false; }
            }
        }

        public static void Init()
        {
            lock (Gate)
            {
                if (_init) return;
                if (Environment.OSVersion.Platform == PlatformID.Win32NT && Type.GetType("Mono.Runtime") == null)
                {
                    string dir = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, Environment.Is64BitProcess ? "x64" : "x86");
                    if (File.Exists(Path.Combine(dir, "pdfium.dll"))) SetDllDirectory(dir);
                }
                FPDF_InitLibrary();
                _init = true;
            }
        }

        /// <summary>An open PDF document. The file is read into memory, so it is not locked while printing.</summary>
        public sealed class Document : IDisposable
        {
            private IntPtr _doc, _mem;
            public int PageCount { get; }

            public Document(string path)
            {
                Init();
                byte[] bytes = File.ReadAllBytes(path);
                _mem = Marshal.AllocHGlobal(bytes.Length);
                Marshal.Copy(bytes, 0, _mem, bytes.Length);
                _doc = FPDF_LoadMemDocument(_mem, bytes.Length, null);
                if (_doc == IntPtr.Zero)
                {
                    uint err = FPDF_GetLastError();
                    Marshal.FreeHGlobal(_mem); _mem = IntPtr.Zero;
                    throw new Exception(err == 4 ? "File PDF có mật khẩu, không in được." :
                                        err == 3 ? "File PDF bị lỗi định dạng, không đọc được." :
                                        "Không mở được file PDF (mã PDFium " + err + ").");
                }
                PageCount = FPDF_GetPageCount(_doc);
            }

            public Page GetPage(int index) => new Page(FPDF_LoadPage(_doc, index));

            public void Dispose()
            {
                if (_doc != IntPtr.Zero) { FPDF_CloseDocument(_doc); _doc = IntPtr.Zero; }
                if (_mem != IntPtr.Zero) { Marshal.FreeHGlobal(_mem); _mem = IntPtr.Zero; }
            }
        }

        public sealed class Page : IDisposable
        {
            public IntPtr Handle { get; private set; }
            /// <summary>Size in points (1/72 inch), rotation applied.</summary>
            public float Width { get; }
            public float Height { get; }

            internal Page(IntPtr h)
            {
                if (h == IntPtr.Zero) throw new Exception("Không đọc được trang PDF.");
                Handle = h;
                Width = FPDF_GetPageWidthF(h);
                Height = FPDF_GetPageHeightF(h);
            }

            /// <summary>Renders straight to a device context (printer): text and lines stay vector.</summary>
            public void RenderTo(IntPtr hdc, int x, int y, int w, int h, bool gray) =>
                FPDF_RenderPage(hdc, Handle, x, y, w, h, 0, FPDF_ANNOT | FPDF_PRINTING | (gray ? FPDF_GRAYSCALE : 0));

            /// <summary>Renders to a white 32-bit bitmap of the given pixel size.</summary>
            public Bitmap RenderBitmap(int w, int h, bool gray)
            {
                IntPtr bmp = FPDFBitmap_Create(w, h, 0);
                if (bmp == IntPtr.Zero) throw new OutOfMemoryException("Trang quá lớn để in dạng ảnh.");
                try
                {
                    FPDFBitmap_FillRect(bmp, 0, 0, w, h, 0xFFFFFFFF);
                    FPDF_RenderPageBitmap(bmp, Handle, 0, 0, w, h, 0, FPDF_ANNOT | FPDF_PRINTING | (gray ? FPDF_GRAYSCALE : 0));
                    using (var view = new Bitmap(w, h, FPDFBitmap_GetStride(bmp), PixelFormat.Format32bppRgb, FPDFBitmap_GetBuffer(bmp)))
                        return view.Clone(new Rectangle(0, 0, w, h), PixelFormat.Format32bppRgb);
                }
                finally { FPDFBitmap_Destroy(bmp); }
            }

            public void Dispose()
            {
                if (Handle != IntPtr.Zero) { FPDF_ClosePage(Handle); Handle = IntPtr.Zero; }
            }
        }
    }
}
