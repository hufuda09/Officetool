using System.Collections.Generic;
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Drawing.Printing;
using System.IO;
using System.Linq;
using Windows.Data.Pdf;
using Windows.Storage;
using Windows.Storage.Streams;

namespace OfficeToPdf
{
    /// <summary>
    /// Prints a PDF straight to a printer: pages are rendered by Windows' own PDF engine
    /// (Windows.Data.Pdf, Windows 10+) and sent through System.Drawing printing, so no PDF
    /// reader has to be installed or opened. Call from a background (MTA) thread.
    /// </summary>
    internal static class PdfPrinter
    {
        public enum PaperChoice { Auto = 0, A4 = 1, A3 = 2 }

        private const int MaxDpi = 300;
        private const double MaxPixels = 36e6; // keeps huge drawings (A0/A1) within memory

        /// <summary>Prints all pages; returns the page count. progress(pageIndex, pageCount).</summary>
        /// <param name="paperChoice">Auto = printer paper matching each PDF page (else printer default); A4/A3 = force that paper.</param>
        /// <param name="fit">true = scale each page to the printable area; false = actual size (100%), centred.</param>
        public static int Print(string pdfPath, string jobName, PrinterSettings settings, bool grayscale,
                                PaperChoice paperChoice, bool fit, string pageRange, Action<int, int> progress)
        {
            StorageFile file = StorageFile.GetFileFromPathAsync(Path.GetFullPath(pdfPath)).AsTask().GetAwaiter().GetResult();
            PdfDocument doc;
            try { doc = PdfDocument.LoadFromFileAsync(file).AsTask().GetAwaiter().GetResult(); }
            catch (Exception ex) when ((uint)ex.HResult == 0x8007052B || ex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0)
            { throw new Exception("File PDF có mật khẩu, không in được.", ex); }

            int total = (int)doc.PageCount;
            if (total == 0) return 0;
            List<int> pages;
            try { pages = PageRange.Parse(pageRange, total); }
            catch (FormatException ex) { throw new Exception(ex.Message); }
            int count = pages.Count;

            using (var pd = new PrintDocument())
            {
                pd.PrinterSettings = (PrinterSettings)settings.Clone();
                pd.DocumentName = jobName;
                pd.PrintController = new StandardPrintController(); // no "Printing page x" popup
                pd.OriginAtMargins = false;
                pd.DefaultPageSettings.Color = !grayscale && pd.PrinterSettings.SupportsColor;

                int index = 0;
                pd.QueryPageSettings += (s, e) =>
                {
                    using (var page = doc.GetPage((uint)pages[index]))
                    {
                        // Page size in 1/100 inch (Windows.Data.Pdf reports DIPs = 1/96 inch).
                        double w = page.Size.Width / 96.0 * 100, h = page.Size.Height / 96.0 * 100;
                        var paper = paperChoice == PaperChoice.Auto
                            ? MatchPaper(pd.PrinterSettings, w, h)
                            : FindPaper(pd.PrinterSettings, paperChoice);
                        if (paper != null) e.PageSettings.PaperSize = paper;
                        e.PageSettings.Landscape = w > h;
                        e.PageSettings.Color = pd.DefaultPageSettings.Color;
                    }
                };
                pd.PrintPage += (s, e) =>
                {
                    progress?.Invoke(index, count);
                    using (var page = doc.GetPage((uint)pages[index]))
                        DrawPage(page, e, fit);
                    index++;
                    e.HasMorePages = index < count;
                };
                pd.Print();
            }
            return count;
        }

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

        private static void DrawPage(PdfPage page, PrintPageEventArgs e, bool fit)
        {
            var g = e.Graphics;
            g.PageUnit = GraphicsUnit.Display; // 1/100 inch for printers

            // Printable area (origin is already at the printer's hard margin).
            float hx = e.PageSettings.HardMarginX, hy = e.PageSettings.HardMarginY;
            float areaW = e.PageBounds.Width - 2 * hx, areaH = e.PageBounds.Height - 2 * hy;
            if (areaW <= 0 || areaH <= 0) { areaW = e.PageBounds.Width; areaH = e.PageBounds.Height; hx = hy = 0; }

            double pw = page.Size.Width / 96.0 * 100, ph = page.Size.Height / 96.0 * 100;
            double scale = fit ? Math.Min(areaW / pw, areaH / ph) : 1.0;
            float drawW = (float)(pw * scale), drawH = (float)(ph * scale);
            // Fit: centre in the printable area. None: actual size, centred on the physical sheet
            // (anything beyond the paper or the printer's hard margins is cut off).
            float x = fit ? (areaW - drawW) / 2 : (e.PageBounds.Width - drawW) / 2 - hx;
            float y = fit ? (areaH - drawH) / 2 : (e.PageBounds.Height - drawH) / 2 - hy;

            int dpi = MaxDpi;
            int resX = e.PageSettings.PrinterResolution?.X ?? 0;
            if (resX > 0 && resX < dpi) dpi = Math.Max(150, resX);
            double pxW = drawW / 100.0 * dpi, pxH = drawH / 100.0 * dpi;
            if (pxW * pxH > MaxPixels) { double k = Math.Sqrt(MaxPixels / (pxW * pxH)); pxW *= k; pxH *= k; }

            using (var stream = new InMemoryRandomAccessStream())
            {
                var opts = new PdfPageRenderOptions
                {
                    DestinationWidth = (uint)Math.Max(1, Math.Round(pxW)),
                    DestinationHeight = (uint)Math.Max(1, Math.Round(pxH)),
                    BackgroundColor = Windows.UI.Color.FromArgb(255, 255, 255, 255)
                };
                page.RenderToStreamAsync(stream, opts).AsTask().GetAwaiter().GetResult();
                stream.Seek(0);
                using (var net = stream.AsStream())
                using (var img = Image.FromStream(net))
                {
                    var dest = new RectangleF(x, y, drawW, drawH);
                    if (e.PageSettings.Color)
                    {
                        g.DrawImage(img, dest);
                    }
                    else
                    {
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
                }
            }
        }
    }
}
