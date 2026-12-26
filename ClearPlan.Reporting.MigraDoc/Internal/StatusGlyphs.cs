using System;
using System.Collections.Concurrent;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;

namespace ClearPlan.Reporting.MigraDoc.Internal
{
    /// <summary>
    /// Result symbols for report status cells: green check (met), red cross (not met),
    /// yellow warning triangle (variation or warning). Same marks as the brachytherapy report.
    /// Returns MigraDoc "base64:" PNG names; no symbol for informational states.
    /// </summary>
    internal static class StatusGlyphs
    {
        public const string Check = "check", Cross = "cross", Warning = "warning";
        private static readonly ConcurrentDictionary<string, string> cache = new ConcurrentDictionary<string, string>();

        public static string Kind(string status)
        {
            switch ((status ?? string.Empty).Trim().ToLowerInvariant())
            {
                case "pass": case "passed": case "ok": return Check;
                case "fail": case "failed": case "error": return Cross;
                case "variation": case "warning": case "fallback": return Warning;
                default: return null;
            }
        }

        public static string For(string status)
        {
            string kind = Kind(status);
            return kind == null ? null : cache.GetOrAdd(kind, key => "base64:" + Convert.ToBase64String(Draw(key)));
        }

        private static byte[] Draw(string kind)
        {
            const int size = 64;
            using (var bitmap = new Bitmap(size, size, PixelFormat.Format32bppArgb))
            using (var graphics = Graphics.FromImage(bitmap))
            {
                graphics.SmoothingMode = SmoothingMode.AntiAlias;
                graphics.Clear(Color.Transparent);
                using (var white = new Pen(Color.White, 8f) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
                {
                    if (kind == Warning)
                    {
                        var triangle = new[] { new PointF(32, 3), new PointF(61, 59), new PointF(3, 59) };
                        using (var fill = new SolidBrush(Color.FromArgb(242, 176, 0))) graphics.FillPolygon(fill, triangle);
                        using (var ink = new Pen(Color.FromArgb(32, 43, 56), 7f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                        {
                            graphics.DrawLine(ink, 32, 22, 32, 40);
                            graphics.DrawLine(ink, 32, 50.5f, 32, 51);
                        }
                    }
                    else
                    {
                        Color circle = kind == Check ? Color.FromArgb(46, 125, 50) : Color.FromArgb(198, 40, 40);
                        using (var fill = new SolidBrush(circle)) graphics.FillEllipse(fill, 2, 2, size - 4, size - 4);
                        if (kind == Check)
                            graphics.DrawLines(white, new[] { new PointF(18, 33), new PointF(28, 43), new PointF(46, 22) });
                        else
                        {
                            graphics.DrawLine(white, 21, 21, 43, 43);
                            graphics.DrawLine(white, 43, 21, 21, 43);
                        }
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
