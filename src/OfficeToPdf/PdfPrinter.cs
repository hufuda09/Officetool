using System.Collections.Generic;
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Drawing.Printing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using Windows.Data.Pdf;
using Windows.Storage;
using Windows.Storage.Streams;

namespace OfficeToPdf
{
    /// <summary>
    /// Prints a PDF straight to a printer through System.Drawing printing, so no PDF reader has to be
    /// installed or opened. Pages are drawn by PDFium (vector, or as pictures in "Dạng ảnh" mode);
    /// Windows' own PDF engine is only a fallback because it mis-renders some fonts.
    /// </summary>
    internal static class PdfPrinter
    {
        public enum PaperChoice { Auto = 0, A4 = 1, A3 = 2 }

        private const int MaxDpi = 300;
        private const double MaxPixels = 36e6; // keeps huge drawings (A0/A1) within memory
        private static readonly object Gate = new object();

        [DllImport("gdi32.dll")] private static extern int GetDeviceCaps(IntPtr hdc, int index);
        private const int LOGPIXELSX = 88, LOGPIXELSY = 90;

        /// <summary>One page source: PDFium (default) or Windows' own PDF engine (fallback).</summary>
        private interface IPages : IDisposable
        {
            int Count { get; }
            /// <summary>Page size in 1/100 inch.</summary>
            SizeF Size(int index);
            void Draw(int index, Graphics g, RectangleF dest, bool gray, bool asImage, int dpi);
        }

        /// <summary>
        /// Prints the pages chosen in <paramref name="o"/>.Pages (or <paramref name="pageRange"/>); returns the page count.
        /// progress(pageIndex, pageCount). Call from a background thread.
        /// </summary>
        public static int Print(string pdfPath, string jobName, PrintOptions o, string pageRange, Action<int, int> progress)
        {
            lock (Gate)
            {
                using (IPages doc = Open(pdfPath))
                {
                    int total = doc.Count;
                    if (total == 0) return 0;
                    List<int> pages;
                    try { pages = PageRange.Parse(pageRange, total); }
                    catch (FormatException ex) { throw new Exception(ex.Message); }
                    int count = pages.Count;

                    using (var pd = new PrintDocument())
                    {
                        pd.PrinterSettings = (PrinterSettings)o.Settings.Clone();
                        pd.DocumentName = jobName;
                        pd.PrintController = new StandardPrintController(); // no "Printing page x" popup
                        pd.OriginAtMargins = false;
                        pd.DefaultPageSettings.Color = !o.Gray && pd.PrinterSettings.SupportsColor;

                        int index = 0;
                        pd.QueryPageSettings += (s, e) =>
                        {
                            var size = doc.Size(pages[index]);
                            var paper = o.Paper == PaperChoice.Auto
                                ? MatchPaper(pd.PrinterSettings, size.Width, size.Height)
                                : FindPaper(pd.PrinterSettings, o.Paper);
                            if (paper != null) e.PageSettings.PaperSize = paper;
                            e.PageSettings.Landscape = size.Width > size.Height;
                            e.PageSettings.Color = pd.DefaultPageSettings.Color;
                        };
                        pd.PrintPage += (s, e) =>
                        {
                            progress?.Invoke(index, count);
                            DrawPage(doc, pages[index], e, o);
                            index++;
                            e.HasMorePages = index < count;
                        };
                        pd.Print();
                    }
                    return count;
                }
            }
        }

        private static IPages Open(string path)
        {
            if (Pdfium.Available) return new PdfiumPages(path);
            AppLog.Write("pdfium.dll không nạp được, dùng bộ đọc PDF của Windows.");
            return OpenWinRt(path);
        }

        // Kept separate so the Windows Runtime types are only loaded when the fallback is really used.
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        private static IPages OpenWinRt(string path) => new WinRtPages(path);

        public static PaperSize FindPaper(PrinterSettings ps, PaperChoice choice)
        {
            var kind = choice == PaperChoice.A3 ? PaperKind.A3 : PaperKind.A4;
            try
            {
                var list = ps.PaperSizes.Cast<PaperSize>().ToList();
                return list.FirstOrDefault(p => p.Kind == kind)
                    // some drivers report A3/A4 as custom sizes: match by dimensions (1/100 inch)
                    ?? list.FirstOrDefault(p => Near(Math.Max(p.Width, p.Height), kind == PaperKind.A3 ? 1654 : 1169) &&
                                                Near(Math.Min(p.Width, p.Height), kind == PaperKind.A3 ? 1169 : 827));
            }
            catch { return null; }
        }

        private static bool Near(int a, int b) => Math.Abs(a - b) <= b * 0.02;

        /// <summary>Picks the printer paper matching the PDF page (e.g. A3 drawing on an A3 printer).</summary>
        private static PaperSize MatchPaper(PrinterSettings ps, double w, double h)
        {
            double longSide = Math.Max(w, h), shortSide = Math.Min(w, h);
            try
            {
                return ps.PaperSizes.Cast<PaperSize>()
                    .Where(p => p.Kind != PaperKind.Custom && p.Width > 0 && p.Height > 0)
                    .Select(p => new { p, l = (double)Math.Max(p.Width, p.Height), sh = (double)Math.Min(p.Width, p.Height) })
                    .Where(x => Math.Abs(x.l - longSide) / longSide < 0.03 && Math.Abs(x.sh - shortSide) / shortSide < 0.03)
                    .Select(x => x.p)
                    .FirstOrDefault();
            }
            catch { return null; }
        }

        private static void DrawPage(IPages doc, int index, PrintPageEventArgs e, PrintOptions o)
        {
            var g = e.Graphics;
            g.PageUnit = GraphicsUnit.Display; // 1/100 inch for printers

            // Printable area (origin is already at the printer's hard margin).
            float hx = e.PageSettings.HardMarginX, hy = e.PageSettings.HardMarginY;
            float areaW = e.PageBounds.Width - 2 * hx, areaH = e.PageBounds.Height - 2 * hy;
            if (areaW <= 0 || areaH <= 0) { areaW = e.PageBounds.Width; areaH = e.PageBounds.Height; hx = hy = 0; }

            var size = doc.Size(index);
            double pw = size.Width, ph = size.Height;
            double scale = o.Fit ? Math.Min(areaW / pw, areaH / ph) : 1.0;
            float drawW = (float)(pw * scale), drawH = (float)(ph * scale);
            // Fit: centre in the printable area. None: actual size, centred on the physical sheet
            // (anything beyond the paper or the printer's hard margins is cut off).
            float x = o.Fit ? (areaW - drawW) / 2 : (e.PageBounds.Width - drawW) / 2 - hx;
            float y = o.Fit ? (areaH - drawH) / 2 : (e.PageBounds.Height - drawH) / 2 - hy;

            int dpi = MaxDpi;
            int resX = e.PageSettings.PrinterResolution?.X ?? 0;
            if (resX > 0 && resX < dpi) dpi = Math.Max(150, resX);
            doc.Draw(index, g, new RectangleF(x, y, drawW, drawH), !e.PageSettings.Color, o.AsImage, dpi);
        }

        /// <summary>Draws a rendered page picture, converting to grey when needed.</summary>
        private static void DrawBitmap(Graphics g, Image img, RectangleF dest, bool gray)
        {
            if (!gray) { g.DrawImage(img, dest); return; }
            using (var ia = new ImageAttributes())
            {
                ia.SetColorMatrix(new ColorMatrix(new[]
                {
                    new[] { .299f, .299f, .299f, 0, 0 },
                    new[] { .587f, .587f, .587f, 0, 0 },
                    new[] { .114f, .114f, .114f, 0, 0 },
                    new[] { 0f, 0, 0, 1, 0 },
                    new[] { 0f, 0, 0, 0, 1 }
                }));
                g.DrawImage(img, Rectangle.Round(dest), 0, 0, img.Width, img.Height, GraphicsUnit.Pixel, ia);
            }
        }

        private static void PixelSize(RectangleF dest, int dpi, out int w, out int h)
        {
            double pxW = dest.Width / 100.0 * dpi, pxH = dest.Height / 100.0 * dpi;
            if (pxW * pxH > MaxPixels) { double k = Math.Sqrt(MaxPixels / (pxW * pxH)); pxW *= k; pxH *= k; }
            w = (int)Math.Max(1, Math.Round(pxW));
            h = (int)Math.Max(1, Math.Round(pxH));
        }

        /// <summary>PDFium (Chrome's PDF engine): handles non-embedded and CID fonts correctly.</summary>
        private sealed class PdfiumPages : IPages
        {
            private readonly Pdfium.Document _doc;
            public PdfiumPages(string path) { _doc = new Pdfium.Document(path); }
            public int Count => _doc.PageCount;

            public SizeF Size(int index)
            {
                using (var p = _doc.GetPage(index))
                    return new SizeF(p.Width / 72f * 100f, p.Height / 72f * 100f);
            }

            public void Draw(int index, Graphics g, RectangleF dest, bool gray, bool asImage, int dpi)
            {
                using (var p = _doc.GetPage(index))
                {
                    if (asImage)
                    {
                        PixelSize(dest, dpi, out int w, out int h);
                        using (var bmp = p.RenderBitmap(w, h, gray)) DrawBitmap(g, bmp, dest, gray);
                        return;
                    }
                    // Vector: PDFium draws text and lines straight onto the printer's device context.
                    IntPtr hdc = g.GetHdc();
                    try
                    {
                        float dx = GetDeviceCaps(hdc, LOGPIXELSX) / 100f, dy = GetDeviceCaps(hdc, LOGPIXELSY) / 100f;
                        if (dx <= 0 || dy <= 0) dx = dy = dpi / 100f;
                        p.RenderTo(hdc, (int)Math.Round(dest.X * dx), (int)Math.Round(dest.Y * dy),
                                   (int)Math.Round(dest.Width * dx), (int)Math.Round(dest.Height * dy), gray);
                    }
                    finally { g.ReleaseHdc(hdc); }
                }
            }

            public void Dispose() => _doc.Dispose();
        }

        /// <summary>Fallback when pdfium.dll is missing: Windows.Data.Pdf (Windows 10+), always as pictures.</summary>
        private sealed class WinRtPages : IPages
        {
            private readonly PdfDocument _doc;

            public WinRtPages(string pdfPath)
            {
                StorageFile file = StorageFile.GetFileFromPathAsync(Path.GetFullPath(pdfPath)).AsTask().GetAwaiter().GetResult();
                try { _doc = PdfDocument.LoadFromFileAsync(file).AsTask().GetAwaiter().GetResult(); }
                catch (Exception ex) when ((uint)ex.HResult == 0x8007052B || ex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0)
                { throw new Exception("File PDF có mật khẩu, không in được.", ex); }
            }

            public int Count => (int)_doc.PageCount;

            public SizeF Size(int index)
            {
                // Windows.Data.Pdf reports DIPs (1/96 inch).
                using (var page = _doc.GetPage((uint)index))
                    return new SizeF((float)(page.Size.Width / 96.0 * 100), (float)(page.Size.Height / 96.0 * 100));
            }

            public void Draw(int index, Graphics g, RectangleF dest, bool gray, bool asImage, int dpi)
            {
                PixelSize(dest, dpi, out int w, out int h);
                using (var page = _doc.GetPage((uint)index))
                using (var stream = new InMemoryRandomAccessStream())
                {
                    var opts = new PdfPageRenderOptions
                    {
                        DestinationWidth = (uint)w,
                        DestinationHeight = (uint)h,
                        BackgroundColor = Windows.UI.Color.FromArgb(255, 255, 255, 255)
                    };
                    page.RenderToStreamAsync(stream, opts).AsTask().GetAwaiter().GetResult();
                    stream.Seek(0);
                    using (var net = stream.AsStream())
                    using (var img = Image.FromStream(net))
                        DrawBitmap(g, img, dest, gray);
                }
            }

            public void Dispose() { }
        }
    }
}
