using System;
using System.IO;
using System.Text;

using System.Net;
using System.Security.Cryptography;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using Windows.Data.Pdf;
using Windows.Foundation;
using Windows.Graphics.Imaging;

using Windows.Storage.Streams;

public static class WinPdfEngine
{
    // .NET Framework can open extended paths even when system long paths are disabled.
    public static string IoPath(string path)
    {
        if (String.IsNullOrEmpty(path) || path.StartsWith(@"\\?\")) return path;
        string full = Path.GetFullPath(path);
        if (full.Length < 240) return full;
        return full.StartsWith(@"\\") ? @"\\?\UNC\" + full.Substring(2) : @"\\?\" + full;
    }

    [DllImport("shcore.dll")]
    static extern int GetScaleFactorForDevice(int device);
    public static int Scale() { return Math.Max(100, GetScaleFactorForDevice(0)); }
    public static bool Available() { return BitmapEncoder.PngEncoderId != Guid.Empty && typeof(PdfDocument) != null; }

    static void Wait(IAsyncInfo op)
    {
        var timer = System.Diagnostics.Stopwatch.StartNew();
        while (op.Status == AsyncStatus.Started) {
            if (timer.ElapsedMilliseconds > 120000) { op.Cancel(); throw new TimeoutException(); }
            System.Threading.Thread.Sleep(1);
        }
        if (op.Status == AsyncStatus.Error) throw op.ErrorCode;
        if (op.Status != AsyncStatus.Completed) throw new OperationCanceledException();
    }
    static T Finish<T>(IAsyncOperation<T> op) { Wait(op); return op.GetResults(); }
    static void Finish(IAsyncAction op) { Wait(op); op.GetResults(); }

    // Framework references the SDK Windows.winmd facade. Resolve the extension
    // at runtime when compiling against the individual OS metadata files.
    static readonly System.Reflection.MethodInfo AsRandomAccessStream =
        typeof(WindowsRuntimeStreamExtensions).GetMethod("AsRandomAccessStream", new[] { typeof(Stream) });

    static void WithDocument(string path, Action<PdfDocument> use)
    {
        using (var file = new FileStream(IoPath(path), FileMode.Open, FileAccess.Read, FileShare.Read))
        using (var stream = (IRandomAccessStream)AsRandomAccessStream.Invoke(null, new object[] { file }))
            use(Finish(PdfDocument.LoadFromStreamAsync(stream)));
    }

    public class Inspection
    {
        public bool ok, isPasswordProtected;
        public int pageCount;
        public string errorCode = "", message = "";
        public object[] pageSizes;
    }

    public static Inspection InspectPdf(string path, int maxPages)
    {
        var r = new Inspection();
        try {
            WithDocument(path, delegate(PdfDocument doc) {
                r.pageCount = checked((int)doc.PageCount);
                if (r.pageCount < 1 || r.pageCount > maxPages) {
                    r.errorCode = "page-limit";
                    r.message = "PDF page count outside 1.." + maxPages;
                    return;
                }
                r.pageSizes = new object[r.pageCount];
                for (uint i = 0; i < doc.PageCount; i++)
                    using (var page = doc.GetPage(i)) r.pageSizes[i] = new { width = page.Size.Width, height = page.Size.Height };
                r.ok = true;
            });
        } catch (Exception e) {
            r.isPasswordProtected = e.HResult == unchecked((int)0x8007052B);
            r.errorCode = r.isPasswordProtected ? "password" : "load";
            r.message = e.Message;
        }
        return r;
    }

    static byte[] BE(int n) { return BitConverter.GetBytes(IPAddress.HostToNetworkOrder(n)); }
    static string Hex(byte[] b) { return BitConverter.ToString(b).Replace("-", ""); }
    static string Hash(byte[] pixels, int width, int height, out string perceptual)
    {
        var totals = new long[1024];
        var counts = new int[1024];
        var row = new byte[width * 3];
        using (var sha = SHA256.Create()) {
            sha.TransformBlock(BE(width), 0, 4, null, 0);
            sha.TransformBlock(BE(height), 0, 4, null, 0);
            for (int y = 0, p = 0; y < height; y++) {
                int start = (y * 32 / height) * 32;
                for (int x = 0, j = 0; x < width; x++, p += 4) {
                    byte b = pixels[p], g = pixels[p+1], r = pixels[p+2];
                    row[j++] = r; row[j++] = g; row[j++] = b;
                    int k = start + x * 32 / width;
                    totals[k] += 299*r + 587*g + 114*b;
                    counts[k]++;
                }
                sha.TransformBlock(row, 0, row.Length, null, 0);
            }
            long sum = 0;
            for (int i = 0; i < 1024; i++) sum += (totals[i] /= Math.Max(counts[i], 1));
            var bits = new byte[128];
            for (int i = 0; i < 1024; i++) if (totals[i]*1024 >= sum) bits[i/8] |= (byte)(128 >> (i%8));
            perceptual = Hex(bits);
            sha.TransformFinalBlock(row, 0, 0);
            return Hex(sha.Hash);
        }
    }

    static int Pixels(double dips, int dpi) { return Math.Max(1, checked((int)Math.Round(dips / 96 * dpi))); }

    static void Render(PdfDocument doc, string directory, string prefix, int dpi, int threads, string[] hashes, string[] perceptual)
    {
        if (doc.PageCount == 0) throw new InvalidDataException("Empty PDF");
        if (!String.IsNullOrEmpty(directory)) Directory.CreateDirectory(IoPath(directory));
        int scale = Scale();
        var options = new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Math.Min(threads, Math.Min(4, Environment.ProcessorCount))) };
        Parallel.For(0, (int)doc.PageCount, options, delegate(int i) {
            using (var page = doc.GetPage((uint)i))
            using (var stream = new InMemoryRandomAccessStream()) {
                int w = Pixels(page.Size.Width, dpi), h = Pixels(page.Size.Height, dpi);
                // At thumbnail resolution, sample small text above the pixel grid
                // and average coverage to reduce aliasing in table rules.
                int sample = dpi <= 96 ? 2 : 1;
                var opt = new PdfPageRenderOptions {
                    DestinationWidth = (uint)Math.Ceiling(w * sample * 100.0 / scale),
                    DestinationHeight = (uint)Math.Ceiling(h * sample * 100.0 / scale),
                    BitmapEncoderId = BitmapEncoder.BmpEncoderId,
                    BackgroundColor = Windows.UI.Colors.White
                };
                Finish(page.RenderToStreamAsync(stream, opt));
                stream.Seek(0);
                var decoder = Finish(BitmapDecoder.CreateAsync(stream));
                var transform = new BitmapTransform { InterpolationMode = BitmapInterpolationMode.Fant, ScaledWidth = (uint)w, ScaledHeight = (uint)h };
                byte[] data = Finish(decoder.GetPixelDataAsync(BitmapPixelFormat.Bgra8, BitmapAlphaMode.Ignore, transform,
                    ExifOrientationMode.IgnoreExifOrientation, ColorManagementMode.DoNotColorManage)).DetachPixelData();
                if (data.Length != checked(w*h*4)) throw new InvalidDataException("Unexpected bitmap size");
                if (hashes != null) hashes[i] = Hash(data, w, h, out perceptual[i]);
                if (String.IsNullOrEmpty(directory)) return;
                string path = Path.Combine(directory, prefix + (i+1).ToString("D4") + ".png");
                using (var random = new InMemoryRandomAccessStream()) {
                    var encoder = Finish(BitmapEncoder.CreateAsync(BitmapEncoder.PngEncoderId, random));
                    encoder.SetPixelData(BitmapPixelFormat.Bgra8, BitmapAlphaMode.Ignore, (uint)w, (uint)h, dpi, dpi, data);
                    Finish(encoder.FlushAsync());
                    random.Seek(0);
                    using (var reader = new DataReader(random.GetInputStreamAt(0))) {
                        var load = reader.LoadAsync(checked((uint)random.Size));
                        Wait(load);
                        byte[] png = new byte[load.GetResults()];
                        reader.ReadBytes(png);
                        File.WriteAllBytes(IoPath(path), png);
                    }
                }
            }
        });
    }

    public static void Raster(string path, string directory, string prefix, int dpi)
    {
        WithDocument(path, delegate(PdfDocument doc) { Render(doc, directory, prefix, dpi, 4, null, null); });
    }

    public class Input { public string sheetName, pdf, rasterDirectory; }
    public class Request { public Input[] sheets; }
    public static void AnalyzeSheets(string request, string output, int dpi, int threads)
    {
        var json = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
        var inputs = json.Deserialize<Request>(File.ReadAllText(IoPath(request))).sheets;
        object[] sheets = new object[inputs.Length];
        var options = new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Math.Min(threads, Math.Min(4, Environment.ProcessorCount))) };
        Parallel.For(0, inputs.Length, options, delegate(int i) {
            var source = inputs[i];
            try {
                WithDocument(source.pdf, delegate(PdfDocument doc) {
                    var hashes = new string[doc.PageCount];
                    var perceptual = new string[doc.PageCount];
                    Render(doc, source.rasterDirectory, "page-", dpi, inputs.Length == 1 ? threads : 1, hashes, perceptual);
                    using (var sha = SHA256.Create()) {
                        sha.TransformBlock(BE(hashes.Length), 0, 4, null, 0);
                        byte[] bytes = Encoding.ASCII.GetBytes(String.Concat(hashes));
                        sha.TransformFinalBlock(bytes, 0, bytes.Length);
                        sheets[i] = new { source.sheetName, status = "ok", pageCount = hashes.Length, pageHashes = hashes,
                            pagePerceptualHashes = perceptual, sheetVisualHash = Hex(sha.Hash), renderer = "winrt-pdf", effectiveScale = Scale() };
                    }
                });
            } catch (Exception e) {
                sheets[i] = new { source.sheetName, status = "error", message = e.GetBaseException().Message };
            }
        });
        File.WriteAllText(IoPath(output), json.Serialize(new { schemaVersion = 1, analyzerVersion = 3, dpi, colorMode = "RGB",
            renderer = "winrt-pdf", effectiveScale = Scale(), sheets }));
    }
}
