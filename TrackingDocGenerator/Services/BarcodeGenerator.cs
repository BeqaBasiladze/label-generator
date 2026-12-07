using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using ZXing.OneD;

namespace TrackingDocGenerator.Services
{
    /// <summary>
    /// Creates Code 128 barcodes as PNG images (bars only, no quiet zone and no text).
    /// </summary>
    public static class BarcodeGenerator
    {
        // One pixel per module: Word and the printer then scale every bar by the same
        // whole factor (0.254 mm = 3 dots at 300 dpi, 6 dots at 600 dpi), so bars keep exact widths.
        private const int PixelsPerModule = 1;
        private const int ImageHeight = 40;

        /// <param name="text">Text to encode (printable ASCII).</param>
        /// <param name="moduleCount">Width of the barcode in modules (narrowest bars).</param>
        public static byte[] CreateCode128Png(string text, out int moduleCount)
        {
            bool[] modules;
            try
            {
                modules = new Code128Writer().encode(text);
            }
            catch (ArgumentException ex)
            {
                throw new ArgumentException(
                    $"Tracking number \"{text}\" cannot be encoded as a barcode. Use only Latin letters, digits and symbols.", ex);
            }

            moduleCount = modules.Length;

            using (var bitmap = new Bitmap(modules.Length * PixelsPerModule, ImageHeight, PixelFormat.Format24bppRgb))
            {
                using (var graphics = Graphics.FromImage(bitmap))
                {
                    graphics.Clear(Color.White);
                    for (int i = 0; i < modules.Length; i++)
                    {
                        if (modules[i])
                            graphics.FillRectangle(Brushes.Black, i * PixelsPerModule, 0, PixelsPerModule, ImageHeight);
                    }
                }

                using (var stream = new MemoryStream())
                {
                    bitmap.Save(stream, ImageFormat.Png);
                    return stream.ToArray();
                }
            }
        }
    }
}
