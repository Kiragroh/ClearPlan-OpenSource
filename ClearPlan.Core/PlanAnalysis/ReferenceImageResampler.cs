using System;
using System.Linq;

namespace ClearPlan.Core.PlanAnalysis
{
    /// <summary>One stored two-dimensional image with its position in DICOM patient coordinates (mm).</summary>
    public sealed class ReferenceImagePlane
    {
        public int Width { get; set; }
        public int Height { get; set; }
        public double SpacingX { get; set; }
        public double SpacingY { get; set; }
        /// <summary>Center of the first pixel.</summary>
        public BeamPoint3D Origin { get; set; }
        /// <summary>Direction of increasing column.</summary>
        public BeamPoint3D XAxis { get; set; }
        /// <summary>Direction of increasing row.</summary>
        public BeamPoint3D YAxis { get; set; }
        /// <summary>Row by row; bright means dense.</summary>
        public float[] Values { get; set; }

        /// <summary>
        /// Eclipse stores a field DRR centred on the isocenter in the isocenter plane (source-image distance = source-axis distance, imager
        /// rotation 0) and hands it out without a position. The first row is the +Y side; the image does not turn with the collimator.
        /// </summary>
        /// <param name="unturned">Beam frame of the field at collimator rotation zero.</param>
        public static ReferenceImagePlane CentredOnField(int width, int height, double spacingX, double spacingY, float[] values, BeamProjectionFrame unturned)
        {
            double halfWidth = (width - 1) / 2.0 * spacingX, halfHeight = (height - 1) / 2.0 * spacingY;
            if (unturned == null || !(halfWidth >= 75 && halfWidth <= 500 && halfHeight >= 75 && halfHeight <= 500)) throw new ArgumentException("Stored image has not the size of a field DRR.");
            BeamPoint3D x = unturned.XAxis, y = unturned.YAxis, iso = unturned.Isocenter;
            return new ReferenceImagePlane
            {
                Width = width, Height = height, SpacingX = spacingX, SpacingY = spacingY, Values = values, XAxis = x, YAxis = new BeamPoint3D(-y.X, -y.Y, -y.Z),
                Origin = new BeamPoint3D(iso.X - x.X * halfWidth + y.X * halfHeight, iso.Y - x.Y * halfWidth + y.Y * halfHeight, iso.Z - x.Z * halfWidth + y.Z * halfHeight)
            };
        }
    }

    /// <summary>
    /// Draws a stored field image in the beam frame of the isocenter plane. Every pixel follows the ray from the source, so
    /// magnification, mirrored image axes and patient orientation come from the stored geometry and are never assumed.
    /// </summary>
    public static class ReferenceImageResampler
    {
        public static BeamEyeViewImage Create(ReferenceImagePlane plane, BeamProjectionFrame frame, double halfExtentMm, int size)
        {
            if (plane == null || frame == null || plane.Values == null || plane.Width < 2 || plane.Height < 2 || plane.Width > 4096 || plane.Height > 4096 ||
                plane.Values.LongLength != (long)plane.Width * plane.Height || !(plane.SpacingX > 0) || !(plane.SpacingY > 0) || plane.SpacingX > 20 || plane.SpacingY > 20 ||
                size < 2 || size > 1024 || !(halfExtentMm > 0) || halfExtentMm > 1000) throw new ArgumentException("Stored field image is incomplete.");
            double[] o = V(plane.Origin), px = V(plane.XAxis), py = V(plane.YAxis), s = V(frame.Source), iso = V(frame.Isocenter), fx = V(frame.XAxis), fy = V(frame.YAxis);
            if (o.Concat(px).Concat(py).Any(value => double.IsNaN(value) || double.IsInfinity(value)) || Math.Abs(Dot(px, px) - 1) > 1e-3 || Math.Abs(Dot(py, py) - 1) > 1e-3 || Math.Abs(Dot(px, py)) > 1e-3)
                throw new ArgumentException("Stored field image has no usable axes.");
            double[] normal = { px[1] * py[2] - px[2] * py[1], px[2] * py[0] - px[0] * py[2], px[0] * py[1] - px[1] * py[0] };
            double[] central = Unit(Minus(iso, s));
            // The image of a field is perpendicular to its central axis; anything else belongs to another gantry angle.
            if (Math.Abs(Dot(normal, central)) < 0.9999) throw new ArgumentException("Stored image is not perpendicular to this field.");
            double distance = Dot(Minus(o, s), normal);
            var values = new float[size * size]; var inside = new bool[size * size];
            double pixel = 2 * halfExtentMm / size;
            for (int row = 0; row < size; row++)
                for (int column = 0; column < size; column++)
                {
                    double x = -halfExtentMm + (column + 0.5) * pixel, y = halfExtentMm - (row + 0.5) * pixel;
                    var ray = new[] { iso[0] + fx[0] * x + fy[0] * y - s[0], iso[1] + fx[1] * x + fy[1] * y - s[1], iso[2] + fx[2] * x + fy[2] * y - s[2] };
                    double t = distance / Dot(ray, normal);
                    if (!(t > 0)) throw new ArgumentException("Stored image lies behind the source.");
                    var offset = new[] { s[0] + ray[0] * t - o[0], s[1] + ray[1] * t - o[1], s[2] + ray[2] * t - o[2] };
                    double u = Dot(offset, px) / plane.SpacingX, v = Dot(offset, py) / plane.SpacingY;
                    if (u < -0.5 || v < -0.5 || u > plane.Width - 0.5 || v > plane.Height - 0.5) continue;
                    inside[row * size + column] = true; values[row * size + column] = Sample(plane, u, v);
                }
            if (!inside.Any(item => item)) throw new ArgumentException("Stored image does not cover this field.");
            return new BeamEyeViewImage { WidthPixels = size, HeightPixels = size, ExtentMm = halfExtentMm, GrayscalePixels = Window(values, inside), SourceStatus = "available" };
        }

        private static float Sample(ReferenceImagePlane plane, double u, double v)
        {
            u = Math.Max(0, Math.Min(plane.Width - 1, u)); v = Math.Max(0, Math.Min(plane.Height - 1, v));
            int x0 = (int)u, y0 = (int)v, x1 = Math.Min(plane.Width - 1, x0 + 1), y1 = Math.Min(plane.Height - 1, y0 + 1);
            double dx = u - x0, dy = v - y0; var p = plane.Values; int a = y0 * plane.Width, b = y1 * plane.Width;
            return (float)((p[a + x0] * (1 - dx) + p[a + x1] * dx) * (1 - dy) + (p[b + x0] * (1 - dx) + p[b + x1] * dx) * dy);
        }

        private static byte[] Window(float[] values, bool[] inside)
        {
            var sorted = values.Where((value, index) => inside[index]).OrderBy(value => value).ToArray();
            double low = sorted[(int)((sorted.Length - 1) * 0.01)], high = sorted[(int)((sorted.Length - 1) * 0.995)];
            if (high - low < 1e-6) { low = sorted[0]; high = sorted[sorted.Length - 1]; }
            double width = high - low;
            return values.Select((value, index) => !inside[index] || !(width > 0) ? (byte)0 : (byte)Math.Round(255 * Math.Max(0, Math.Min(1, (value - low) / width)))).ToArray();
        }

        private static double[] V(BeamPoint3D p) { return new[] { p.X, p.Y, p.Z }; }
        private static double[] Minus(double[] a, double[] b) { return new[] { a[0] - b[0], a[1] - b[1], a[2] - b[2] }; }
        private static double Dot(double[] a, double[] b) { return a[0] * b[0] + a[1] * b[1] + a[2] * b[2]; }
        private static double[] Unit(double[] a) { double n = Math.Sqrt(Dot(a, a)); return new[] { a[0] / n, a[1] / n, a[2] / n }; }
    }
}
