using Windows.Graphics.Imaging;
using Windows.Media.Ocr;
using Windows.Storage;
using Windows.Storage.Streams;
using WinPdf = Windows.Data.Pdf;

namespace TransformTo;

/// <summary>
/// Windows' own PDF renderer (Windows.Data.Pdf) and text recognizer (Windows.Media.Ocr). Used for what can't be read
/// as text: scanned pages, charts drawn with vector graphics, and images in formats the parser can't decode.
/// </summary>
sealed class PdfRaster : IDisposable
{
    const double DipsPerPoint = 96.0 / 72;
    readonly WinPdf.PdfDocument doc;

    PdfRaster(WinPdf.PdfDocument doc) => this.doc = doc;

    public static PdfRaster? TryOpen(string path)
    {
        try
        {
            var file = StorageFile.GetFileFromPathAsync(Path.GetFullPath(path)).AsTask().GetAwaiter().GetResult();
            return new PdfRaster(WinPdf.PdfDocument.LoadFromFileAsync(file).AsTask().GetAwaiter().GetResult());
        }
        catch
        {
            return null;
        }
    }

    /// <summary>The page as Windows shows it (rotation applied), in points.</summary>
    public (double Width, double Height) PageSize(int index)
    {
        using var page = doc.GetPage((uint)index);
        return (page.Size.Width / DipsPerPoint, page.Size.Height / DipsPerPoint);
    }

    /// <summary>
    /// Renders a page, or the part of it inside <paramref name="region"/> (PDF points, same space as
    /// <paramref name="crop"/>, the page's crop box). Only valid for unrotated pages when a region is given.
    /// </summary>
    public byte[]? Render(int index, Box crop, Box? region, double dpi, bool jpeg)
    {
        try
        {
            using var page = doc.GetPage((uint)index);
            var options = new WinPdf.PdfPageRenderOptions();
            double width = page.Size.Width / DipsPerPoint, height = page.Size.Height / DipsPerPoint;
            if (region is Box r)
            {
                options.SourceRect = new Windows.Foundation.Rect(
                    (r.Left - crop.Left) * DipsPerPoint, (crop.Top - r.Top) * DipsPerPoint,
                    r.Width * DipsPerPoint, r.Height * DipsPerPoint);
                (width, height) = (r.Width, r.Height);
            }
            var scale = Math.Min(dpi / 72, 9000 / Math.Max(width, height));
            options.DestinationWidth = (uint)Math.Max(1, Math.Round(width * scale));
            options.DestinationHeight = (uint)Math.Max(1, Math.Round(height * scale));
            if (jpeg)
                options.BitmapEncoderId = BitmapEncoder.JpegEncoderId;
            using var stream = new InMemoryRandomAccessStream();
            page.RenderToStreamAsync(stream, options).AsTask().GetAwaiter().GetResult();
            using var buffer = new MemoryStream();
            stream.Seek(0);
            stream.AsStreamForRead().CopyTo(buffer);
            return buffer.ToArray();
        }
        catch
        {
            return null;
        }
    }

    static readonly Lazy<OcrEngine?> Engine = new(() =>
    {
        try { return OcrEngine.TryCreateFromUserProfileLanguages(); }
        catch { return null; }
    });

    public static bool CanRecognizeText => Engine.Value != null;

    /// <summary>
    /// Reads the text of a page as an image. Returns lines of words with their boxes in points, in a space where
    /// (0, 0) is the bottom-left corner of the page as Windows shows it.
    /// </summary>
    public List<List<(string Text, Box Box)>>? RecognizeText(int index)
    {
        var engine = Engine.Value;
        if (engine == null)
            return null;
        try
        {
            using var page = doc.GetPage((uint)index);
            double width = page.Size.Width / DipsPerPoint, height = page.Size.Height / DipsPerPoint;
            var scale = Math.Min(300.0 / 72, (OcrEngine.MaxImageDimension - 1) / Math.Max(width, height));
            using var stream = new InMemoryRandomAccessStream();
            page.RenderToStreamAsync(stream, new WinPdf.PdfPageRenderOptions
            {
                DestinationWidth = (uint)Math.Round(width * scale),
                DestinationHeight = (uint)Math.Round(height * scale),
            }).AsTask().GetAwaiter().GetResult();
            stream.Seek(0);
            var decoder = BitmapDecoder.CreateAsync(stream).AsTask().GetAwaiter().GetResult();
            using var bitmap = decoder.GetSoftwareBitmapAsync(BitmapPixelFormat.Bgra8, BitmapAlphaMode.Premultiplied)
                .AsTask().GetAwaiter().GetResult();
            var result = engine.RecognizeAsync(bitmap).AsTask().GetAwaiter().GetResult();

            var lines = new List<List<(string, Box)>>();
            foreach (var line in result.Lines)
            {
                var words = new List<(string, Box)>();
                foreach (var word in line.Words)
                {
                    var r = word.BoundingRect;
                    words.Add((word.Text, new Box(r.X / scale, height - (r.Y + r.Height) / scale,
                                                  (r.X + r.Width) / scale, height - r.Y / scale)));
                }
                if (words.Count > 0)
                    lines.Add(words);
            }
            return lines;
        }
        catch
        {
            return null;
        }
    }

    public void Dispose() { }
}
