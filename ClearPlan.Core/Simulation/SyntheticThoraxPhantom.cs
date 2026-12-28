using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using ClearPlan.Core.PlanAnalysis;
using ClearPlan.Core.Review;

namespace ClearPlan.Core.Simulation
{
    /// <summary>
    /// A chest drawn from formulas: skin, ribs, spine, lungs with vessels, heart, liver and a lung tumor with mediastinal nodes. No patient data.
    /// CT planes, contours, dose, DVHs and projections all use the same functions. Millimeters around the isocenter, HFS: +x patient left, +y posterior, +z superior.
    /// </summary>
    public static class SyntheticThoraxPhantom
    {
        public const string Provenance = "Chest phantom generated from mathematical formulas; no patient source data. " +
            "CT planes, structure contours, isodoses, DVHs, target-quality indices and projections use the same 3D functions. " +
            "Volume sampling: 3 mm voxel centers; DVH bins: 0.1 Gy. The dose is a formula, not a dose calculation; software demonstration only.";
        public const string DrrDescription = "Projection of the same generated chest phantom as the CT planes. ";

        private const double Middle = 45, Depth = 8, HalfWidth = 165, HalfDepth = 108;
        private const double VoxelMm = 3, BinGy = 0.1;
        private const int Bins = 651;

        internal sealed class Structure { public string Id, Color, TargetKind; public double? DoseGy; }
        internal static readonly Structure[] Structures =
        {
            new Structure { Id = "PTV_60", Color = "#D1495B", TargetKind = "PTV", DoseGy = 60 }, new Structure { Id = "PTV_54", Color = "#3C6FD1", TargetKind = "PTV", DoseGy = 54 },
            new Structure { Id = "CTV_60", Color = "#AF54C2", TargetKind = "CTV" }, new Structure { Id = "Lungs", Color = "#2E9E8F" }, new Structure { Id = "Heart", Color = "#C4572B" },
            new Structure { Id = "Esophagus", Color = "#C78B1E" }, new Structure { Id = "SpinalCord", Color = "#137D8D" }, new Structure { Id = "External", Color = "#67768C" }
        };

        /// <summary>Approximate signed distance to the surface in mm; negative inside.</summary>
        public static double Level(string structure, double x, double y, double z)
        {
            Warp(ref x, ref y, ref z);
            switch (structure)
            {
                case "PTV_60": return Primary(x, y, z) - 9;
                case "CTV_60": return Primary(x, y, z) - 4;
                case "PTV_54": return Nodes(x, y, z) - 6;
                case "Lungs": return Math.Max(Lungs(x, y, z), 4 - Primary(x, y, z));
                case "Heart": return Heart(x, y, z);
                case "Esophagus": return Math.Max(Tube(x - 49, y - 34, 8, 6), Math.Abs(z) - 150);
                case "SpinalCord": return Math.Max(Tube(x - Middle, y - 80, 6.5, 5.5), Math.Abs(z) - 165);
                case "External": return Math.Max((BodyScale(x, y, z) - 1) * HalfDepth, Math.Abs(z) - 180);
                default: throw new ArgumentException("Unknown phantom structure.", "structure");
            }
        }

        /// <summary>Two dose levels, steep falloff and a low-dose bath of coplanar arcs.</summary>
        public static double DoseGy(double x, double y, double z)
        {
            if (Level("External", x, y, z) > 0) return 0;
            double ripple = 0.006 * Math.Sin(x / 9 + 1) * Math.Cos(y / 8) * Math.Sin(z / 11 + 2);
            return Math.Max(60 * Falloff(Level("PTV_60", x, y, z), x, y, z, 0, 0, 0, 30), 54 * Falloff(Level("PTV_54", x, y, z), x, y, z, 40, 12, 25, 46)) * (1 + ripple);
        }

        private static double Falloff(double distance, double x, double y, double z, double cx, double cy, double cz, double halfLength)
        {
            if (distance <= 0) return 0.985 + 0.045 * (1 - Math.Exp(distance / 6));
            double angle = Math.Atan2(y - cy, x - cx), beyond = Math.Max(0, Math.Abs(z - cz) - halfLength);
            double bath = 0.40 * Math.Exp(-distance / 62) * (1 + 0.18 * Math.Cos(3 * angle + 0.6) + 0.10 * Math.Cos(7 * angle)) / (1 + 0.18 + 0.10) * Math.Exp(-beyond * beyond / 420);
            double edge = Math.Exp(-Math.Pow(distance / 13, 1.35));
            return 0.985 * (bath + (1 - bath) * edge);
        }

        /// <summary>CT number with tissue texture and image noise.</summary>
        public static double Hu(double px, double py, double pz)
        {
            double couch = Couch(px, py);
            double x = px, y = py, z = pz; Warp(ref x, ref y, ref z);
            double scale = BodyScale(x, y, z), noise = 9 * Noise(px / 1.7, py / 1.7, pz / 1.7, 1) + 7 * Noise(px / 5, py / 5, pz / 5, 2);
            if (scale > 1) return couch + noise * 0.4;
            double tissue = Soft(x, y, z, scale);
            double lungs = Lungs(x, y, z);
            if (lungs < 0) tissue = Blend(LungHu(px, py, pz, x, y, z, lungs), tissue, lungs + 1.2, 1.2);
            double tumor = Primary(x, y, z) + 3.2 * Noise(px / 6, py / 6, pz / 6, 3) + 2 * Noise(px / 2.5, py / 2.5, pz / 2.5, 4);
            if (tumor < 1.5) tissue = Blend(38 + 8 * Noise(px / 7, py / 7, pz / 7, 5), tissue, tumor, 1.5);
            return tissue + noise;
        }

        private static double Soft(double x, double y, double z, double scale)
        {
            if (scale > 0.988) return 5;
            double back = Math.Min(1, Math.Max(0, (y - 62) / 25)) * Math.Min(1, Math.Max(0, (75 - Math.Abs(x - Middle)) / 20));
            double inner = 0.90 + 0.07 * back, tissue = scale > inner ? -98 + 10 * Noise(x / 9, y / 9, z / 9, 6) : 50 + 14 * Noise(x / 11, y / 4, z / 13, 7);
            // Fat between the muscle layers and in the mediastinum.
            if (scale <= inner && scale > 0.86 && Noise(x / 14, y / 6, z / 16, 8) > 0.35) tissue = -60;
            if (scale < 0.72) tissue = 20 + 45 * Noise(x / 10, y / 10, z / 12, 9);
            tissue = Bones(x, y, z, scale, tissue);
            double heart = Heart(x, y, z); if (heart < 0) tissue = heart > -9 ? 95 : 135 + 6 * Noise(x / 12, y / 12, z / 12, 10); else if (heart < 4) tissue = -70;
            double liver = Ellipsoid(x + 8, y - 6, z + 152, 112, 92, 88); if (liver < 0 && scale < 0.80) tissue = 98 + 8 * Noise(x / 8, y / 8, z / 8, 11);
            double spleen = Ellipsoid(x - 128, y - 8, z + 168, 78, 88, 88); if (spleen < 0 && liver > 0 && scale < 0.80) tissue = 88 + 8 * Noise(x / 8, y / 8, z / 8, 12);
            if (Ellipsoid(x - 112, y + 36, z + 122, 30, 20, 17) < 0) tissue = -930;
            if (z < 88 && Tube(x - Middle - 27, y - 48, 12.5, 12.5) < 0) tissue = 168;
            if (z > -8 && z < 72 && Tube(x - Middle + 6, y + 14, 15.5, 15.5) < 0) tissue = 170;
            if (z > 66 && z < 90 && Tube(z - 78, (x - Middle - 10) * 0.2, 12, 12) < 0 && Math.Abs(y - 17) < 36 && Math.Abs(x - Middle - 10) < 24) tissue = 168;
            if (z > 0 && z < 95 && Tube(x - Middle + 28, y + 10, 9, 9) < 0) tissue = 185;
            if (z > 12 && z < 34 && Tube(z - 22, y + 4 - (x - Middle) * 0.12, 11, 11) < 0 && Math.Abs(x - Middle) < 38) tissue = 160;
            double gullet = Tube(x - 49, y - 34, 8, 6); if (gullet < 0) tissue = gullet < -5 ? -300 : 45;
            // Windpipe and main bronchi.
            if (z > 46) { double wall = Tube(x - Middle, y - 13, 9.5, 8.5); if (wall < 0) tissue = -960; else if (wall < 1.8) tissue = 60; }
            else if (z > 2) { double run = 46 - z, wall = Math.Min(Tube(x - Middle + run * 0.75, y - 14, 7.5, 7), Tube(x - Middle - run * 0.95, y - 16, 7, 6.5)); if (wall < 0) tissue = -950; else if (wall < 1.6) tissue = 60; }
            return tissue;
        }

        private static double Bones(double x, double y, double z, double scale, double tissue)
        {
            double side = Math.Abs(x - Middle);
            // Ribs run down towards the front.
            if (scale > 0.795 && scale < 0.875 && z > -165 && z < 150 && !(side < 24 && y < 0))
            {
                double along = Math.Abs(Math.IEEERemainder(z - 0.42 * (y - 60), 27)), across = Math.Abs(scale - 0.835) / 0.040, r = Math.Sqrt(along * along / 36 + across * across);
                if (r < 1 && !(y < -62 && side < 60)) tissue = r > 0.62 ? 720 : 260; else if (r < 1) tissue = 110;
            }
            double sternum = Box(side, y + 80, 17, 6); if (sternum < 0 && z > -62 && z < 100) tissue = sternum > -2 ? 520 : 170;
            double blade = Box((side - 104) * 0.80 + (y - 74) * 0.60, (y - 74) * 0.80 - (side - 104) * 0.60, 34, 4.2); if (blade < 0 && z > 8 && z < 140) tissue = blade > -1.8 ? 640 : 260;
            // Vertebral bodies, discs, arch and processes.
            double level = Math.Abs(Math.IEEERemainder(z - 6, 25)), body = Ellipsoid2(x - Middle, y - 58, 18.5, 15);
            bool disc = level > 10.4;
            if (body < 0) tissue = disc ? 85 : body > -2.2 || level > 8.6 ? 620 : 235 + 60 * Noise(x / 3, y / 3, z / 3, 13);
            double canal = Tube(x - Middle, y - 80, 10.5, 9.5);
            if (canal < 0) return Tube(x - Middle, y - 80, 6.5, 5.5) < 0 ? 42 : 8;
            if (!disc && (canal < 5.5 && y > 66)) return 650;
            if (!disc && y > 74 && Math.Abs(side - 14 - (y - 74) * 0.7) < 24 && Math.Abs(y - 82 - side * 0.18) < 5 && side < 38) return 560;
            if (level < 7 && side < 3.8 && y > 88 && y < 108) return 600;
            return tissue;
        }

        private static double LungHu(double px, double py, double pz, double x, double y, double z, double depth)
        {
            double hub = Math.Min(Length(x - 15, y - 8, z - 18), Length(x - 78, y - 8, z - 18));
            double width = 0.115 - 0.00062 * Math.Min(150, hub), hu = -835 + 0.35 * (y + 40) + 18 * Noise(px / 6, py / 6, pz / 6, 14);
            foreach (double size in new[] { 21.0, 12.0 })
            {
                double a = Noise(px / size, py / size, pz / size, 15 + (int)size), b = Noise(px / size, py / size, pz / size, 40 + (int)size), r = Math.Sqrt(a * a + b * b) / (width * (size > 15 ? 1.5 : 1.15));
                if (r < 1.6) hu = Math.Max(hu, r < 0.7 ? 20 : 20 - 850 * (r - 0.7) / 0.9);
            }
            return hu;
        }

        private static double Couch(double x, double y)
        {
            double top = 121, side = Math.Abs(x - Middle);
            if (side > 235 || y < top || y > top + 50) return -1000;
            double bottom = top + 50 * Math.Sqrt(Math.Max(0, 1 - side * side / (235.0 * 235)));
            if (y > bottom) return -1000;
            return y < top + 2.5 || y > bottom - 2.5 ? -420 : -955;
        }

        private static double Primary(double x, double y, double z) { return Ellipsoid(x, y, z, 19, 16, 20); }
        private static double Nodes(double x, double y, double z) { return Ellipsoid(x - 40, y - 12, z - 25, 27, 21, 40); }
        private static double Heart(double x, double y, double z) { double u = 0.88 * (x - 68) - 0.47 * (y + 26), v = 0.47 * (x - 68) + 0.88 * (y + 26); return Ellipsoid(u, v, z + 52, 57, 42, 46); }

        private static double Lungs(double x, double y, double z)
        {
            double right = Super(x + 37, y - 4, z - 28, 60, 86, 128), left = Super(x - 130, y - 6, z - 28, 56, 84, 126);
            double lung = Math.Max(Math.Min(right, left), (BodyScale(x, y, z) - 0.785) * HalfDepth);
            lung = Math.Max(lung, 3 - Heart(x, y, z));
            lung = Math.Max(lung, 2 - Math.Min(Ellipsoid(x + 8, y - 6, z + 152, 112, 92, 88), Ellipsoid(x - 128, y - 8, z + 168, 78, 88, 88)));
            lung = Math.Max(lung, 2 - Ellipsoid2(x - Middle, y - 60, 20, 18));
            return Math.Max(lung, 2 - Tube(x - Middle - 27, y - 48, 12.5, 12.5));
        }

        private static double BodyScale(double x, double y, double z)
        {
            double shoulder = Smooth((z - 60) / 80), neck = Smooth((z - 150) / 42);
            double width = (HalfWidth + 26 * shoulder) * (1 - neck) + 66 * neck, depth = (HalfDepth - 8 * shoulder) * (1 - neck) + 66 * neck;
            double u = Math.Abs(x - Middle) / width, v = Math.Abs(y - Depth) / depth;
            // Slightly flat back and a shallow groove over the spine.
            if (y > Depth) v *= 1 + 0.05 * Math.Exp(-(x - Middle) * (x - Middle) / 500);
            return Math.Pow(Math.Pow(u, 2.35) + Math.Pow(v, 2.35), 1 / 2.35);
        }

        private static void Warp(ref double x, ref double y, ref double z)
        {
            double a = x, b = y, c = z;
            x += 2.6 * Math.Sin(b / 29 + c / 43) + 1.2 * Math.Sin(c / 17 + 1); y += 2.4 * Math.Sin(a / 37 + c / 51 + 2) + 1.1 * Math.Sin(a / 15 + 4); z += 2.6 * Math.Sin(a / 41 + b / 27 + 1);
        }

        private static double Smooth(double t) { t = Math.Min(1, Math.Max(0, t)); return t * t * (3 - 2 * t); }
        private static double Length(double x, double y, double z) { return Math.Sqrt(x * x + y * y + z * z); }
        private static double Tube(double u, double v, double ru, double rv) { return Ellipsoid2(u, v, ru, rv); }
        private static double Box(double u, double v, double hu, double hv) { return Math.Max(Math.Abs(u) - hu, Math.Abs(v) - hv); }
        private static double Ellipsoid2(double u, double v, double ru, double rv)
        { double k = Math.Sqrt(u * u / (ru * ru) + v * v / (rv * rv)), g = Math.Sqrt(u * u / (ru * ru * ru * ru) + v * v / (rv * rv * rv * rv)); return g < 1e-9 ? -Math.Min(ru, rv) : k * (k - 1) / g; }
        private static double Ellipsoid(double x, double y, double z, double rx, double ry, double rz)
        { double k = Length(x / rx, y / ry, z / rz), g = Length(x / (rx * rx), y / (ry * ry), z / (rz * rz)); return g < 1e-9 ? -Math.Min(rx, Math.Min(ry, rz)) : k * (k - 1) / g; }
        private static double Super(double x, double y, double z, double rx, double ry, double rz)
        { return (Math.Pow(Math.Pow(Math.Abs(x) / rx, 2.4) + Math.Pow(Math.Abs(y) / ry, 2.4) + Math.Pow(Math.Abs(z) / rz, 2.4), 1 / 2.4) - 1) * Math.Min(rx, ry); }
        private static double Blend(double inside, double outside, double distance, double half)
        { double t = Smooth((distance + half) / (2 * half)); return inside * (1 - t) + outside * t; }

        /// <summary>Deterministic smooth noise between -1 and 1.</summary>
        private static double Noise(double x, double y, double z, int seed)
        {
            double fx = Math.Floor(x), fy = Math.Floor(y), fz = Math.Floor(z); int ix = (int)fx, iy = (int)fy, iz = (int)fz;
            double u = Smooth(x - fx), v = Smooth(y - fy), w = Smooth(z - fz), result = 0;
            for (int corner = 0; corner < 8; corner++)
            {
                int dx = corner & 1, dy = corner >> 1 & 1, dz = corner >> 2;
                result += Hash(ix + dx, iy + dy, iz + dz, seed) * (dx == 1 ? u : 1 - u) * (dy == 1 ? v : 1 - v) * (dz == 1 ? w : 1 - w);
            }
            return result;
        }
        private static double Hash(int x, int y, int z, int seed)
        {
            unchecked
            {
                uint h = (uint)(x * 374761393 + y * 668265263 + z * 2147483647 + seed * 1274126177); h = (h ^ h >> 13) * 1274126177u; h ^= h >> 16; h *= 2246822519u; h ^= h >> 13;
                return h / 2147483647.5 - 1;
            }
        }

        // Sampling takes seconds, so every scenario shares one result; the returned objects are new, only the curves and pixels are shared.
        private static readonly Lazy<List<ReviewDvhSeries>> DvhOnce = new Lazy<List<ReviewDvhSeries>>(SampleDvh);
        private static readonly Lazy<List<ReviewPlanImage>> PlanesOnce = new Lazy<List<ReviewPlanImage>>(DrawPlanes);
        internal static List<ReviewDvhSeries> Dvh() { return DvhOnce.Value.Select(Shallow).ToList(); }
        internal static List<ReviewPlanImage> Planes(string planKey)
        {
            return PlanesOnce.Value.Select(source => { var image = Shallow(source); image.PlanKey = planKey; image.Overlays = source.Overlays.Select(Shallow).ToList(); return image; }).ToList();
        }
        private static T Shallow<T>(T source) where T : new()
        {
            var copy = new T(); foreach (var property in typeof(T).GetProperties().Where(item => item.CanRead && item.CanWrite)) property.SetValue(copy, property.GetValue(source, null), null); return copy;
        }

        private static List<ReviewDvhSeries> SampleDvh()
        {
            var counts = Structures.Select(item => new int[Bins]).ToArray();
            for (double z = -180; z <= 180; z += VoxelMm) for (double y = -110; y <= 128; y += VoxelMm) for (double x = -160; x <= 250; x += VoxelMm)
            {
                double dose = -1;
                if (Level("External", x, y, z) > 0) continue;
                dose = DoseGy(x, y, z); int bin = Math.Min(Bins - 1, (int)Math.Floor(dose / BinGy));
                for (int s = 0; s < Structures.Length; s++) if (Level(Structures[s].Id, x, y, z) <= 0) counts[s][bin]++;
            }
            return Structures.Select((item, s) =>
            {
                int total = counts[s].Sum(), above = 0; var points = new ReviewDvhPoint[Bins];
                for (int bin = Bins - 1; bin >= 0; bin--) { above += counts[s][bin]; points[bin] = new ReviewDvhPoint { DoseGy = bin * BinGy, VolumePercent = 100.0 * above / total }; }
                return new ReviewDvhSeries
                {
                    StableId = "dvh-" + item.Id, StructureId = item.Id, DisplayName = item.Id, ColorHex = item.Color, LineStyle = ReviewLineStyleCodes.Solid, Selected = item.Id != "External",
                    Role = item.TargetKind != null ? ReviewDvhRoleCodes.Target : item.Id == "External" ? ReviewDvhRoleCodes.External : ReviewDvhRoleCodes.OrganAtRisk,
                    VolumeCc = total * VoxelMm * VoxelMm * VoxelMm / 1000, Points = points.ToList(), TargetKind = item.TargetKind, RequiredForTargetReview = item.TargetKind != null,
                    TargetSelectionReason = item.TargetKind == "CTV" ? "Defined inside the synthetic PTV." : item.TargetKind == "PTV" ? "Synthetic prescription target." : null
                };
            }).ToList();
        }

        private static List<ReviewPlanImage> DrawPlanes()
        {
            const int size = 501; double center = (size - 1) / 2.0; var result = new List<ReviewPlanImage>();
            foreach (string kind in new[] { "transversal", "coronal", "sagittal" })
            {
                bool axial = kind == "transversal", sagittal = kind == "sagittal"; int rows = axial ? 401 : 361; double middle = (rows - 1) / 2.0;
                var plane = new PlanImagePlane(kind, size, rows, sagittal ? 0 : -center, axial ? -middle : sagittal ? -center : 0, axial ? 0 : middle, 1, 1);
                var image = new ReviewPlanImage
                {
                    Kind = kind, Title = axial ? "Transversal" : sagittal ? "Sagittal" : "Coronal (orthogonal)", Synthetic = true, SourceStatus = ReviewStatusCodes.Available,
                    Caption = "SYNTHETIC generated chest phantom at isocenter; W400 / L40 HU-equivalent. Same 3D dose function as the DVH, not a dose calculation.",
                    WidthPixels = size, HeightPixels = rows, GrayscalePixels = new byte[size * rows], PixelSpacingXMillimeters = 1, PixelSpacingYMillimeters = 1, IsocenterPixelX = center, IsocenterPixelY = middle,
                    LeftOrientation = sagittal ? "A" : "R", RightOrientation = sagittal ? "P" : "L", TopOrientation = axial ? "A" : "S", BottomOrientation = axial ? "P" : "I",
                    OverlaySummary = "Structure surfaces and isodoses of the generated phantom on the displayed plane."
                };
                var dose = new double[size * rows]; double minX = size, maxX = 0, minY = rows, maxY = 0;
                for (int row = 0; row < rows; row++) for (int column = 0; column < size; column++)
                {
                    var p = plane.ToWorld(column, row); int index = row * size + column;
                    image.GrayscalePixels[index] = OrthogonalImageGeometry.WindowHu(Hu(p[0], p[1], p[2]), 40, 400); dose[index] = DoseGy(p[0], p[1], p[2]);
                    if (dose[index] >= 1.2) { minX = Math.Min(minX, column); maxX = Math.Max(maxX, column); minY = Math.Min(minY, row); maxY = Math.Max(maxY, row); }
                }
                image.DosePlane = new ReviewImageDosePlane { Columns = size, Rows = rows, PrescriptionGy = 60, SamplesGy = dose, Source = "Generated phantom dose sampled on the displayed plane" };
                image.DoseFocusRegion = new ReviewImageDoseRegion { PrescriptionPercent = 2, ThresholdGy = 1.2, MinPixelX = minX, MaxPixelX = maxX, MinPixelY = minY, MaxPixelY = maxY, CoverageLimited = false };
                double[] percentages = { 20, 50, 80, 90, 95, 100 }; string[] colors = { "#377EF5", "#21C9DC", "#4EDE70", "#B9D93B", "#FFD84A", "#F58A3C" };
                for (int i = 0; i < percentages.Length; i++)
                {
                    double level = percentages[i] * 0.6;
                    image.Overlays.Add(new ReviewImageOverlay { Kind = "isodose", ColorHex = colors[i], DoseGy = level, Source = "Generated phantom dose", SourceStatus = ReviewStatusCodes.Available,
                        Label = level.ToString("0.##", CultureInfo.InvariantCulture) + " Gy (" + percentages[i].ToString(CultureInfo.InvariantCulture) + "%)", Paths = Contours(dose, size, rows, level) });
                }
                foreach (var item in Structures)
                {
                    var surface = new double[size * rows];
                    for (int row = 0; row < rows; row++) for (int column = 0; column < size; column++) { var p = plane.ToWorld(column, row); surface[row * size + column] = -Level(item.Id, p[0], p[1], p[2]); }
                    var paths = Contours(surface, size, rows, 0); if (paths.Count == 0) continue;
                    image.Overlays.Add(new ReviewImageOverlay { Kind = "structure", Label = item.Id, ColorHex = item.Color, Source = "Generated phantom surface", SourceStatus = ReviewStatusCodes.Available, Paths = paths });
                }
                result.Add(image);
            }
            return result;
        }

        /// <summary>Marching squares; joined to closed or open lines in pixel coordinates.</summary>
        internal static List<ReviewImagePath> Contours(double[] samples, int columns, int rows, double level)
        {
            // An edge is named by its lower grid index and direction, so neighbouring cells share the same crossing.
            var next = new Dictionary<int, List<int>>(); var points = new Dictionary<int, ReviewImagePoint>();
            Func<int, bool, int> cross = (index, down) =>
            {
                int key = index * 2 + (down ? 1 : 0); if (points.ContainsKey(key)) return key;
                double a = samples[index], b = samples[index + (down ? columns : 1)], t = (level - a) / (b - a);
                points[key] = new ReviewImagePoint { X = index % columns + (down ? 0 : t), Y = index / columns + (down ? t : 0) }; return key;
            };
            Action<int, int> join = (a, b) => { if (!next.ContainsKey(a)) next[a] = new List<int>(2); if (!next.ContainsKey(b)) next[b] = new List<int>(2); next[a].Add(b); next[b].Add(a); };
            for (int row = 0; row + 1 < rows; row++) for (int column = 0; column + 1 < columns; column++)
            {
                int i = row * columns + column; bool a = samples[i] >= level, b = samples[i + 1] >= level, c = samples[i + columns + 1] >= level, d = samples[i + columns] >= level;
                if (a == b && b == c && c == d) continue;
                var cuts = new List<int>(4); if (a != b) cuts.Add(cross(i, false)); if (b != c) cuts.Add(cross(i + 1, true)); if (c != d) cuts.Add(cross(i + columns, false)); if (d != a) cuts.Add(cross(i, true));
                if (cuts.Count == 2) join(cuts[0], cuts[1]);
                else { bool centre = (samples[i] + samples[i + 1] + samples[i + columns] + samples[i + columns + 1]) / 4 >= level; if (centre == a) { join(cuts[0], cuts[1]); join(cuts[2], cuts[3]); } else { join(cuts[0], cuts[3]); join(cuts[1], cuts[2]); } }
            }
            var result = new List<ReviewImagePath>(); var seen = new HashSet<int>();
            foreach (int start in next.Keys.OrderBy(key => next[key].Count).ToList())
            {
                if (!seen.Add(start)) continue;
                var path = new ReviewImagePath { Closed = next[start].Count == 2 }; int current = start; path.Points.Add(points[current]);
                while (true) { int step = next[current].FirstOrDefault(key => !seen.Contains(key)); if (step == 0 && !(next[current].Contains(0) && !seen.Contains(0))) break; seen.Add(step); path.Points.Add(points[step]); current = step; }
                if (path.Points.Count > 5) result.Add(path);
            }
            return result;
        }

        private static readonly Lazy<CtVolume> Volume = new Lazy<CtVolume>(() =>
        {
            var volume = new CtVolume { SizeX = 141, SizeY = 81, SizeZ = 121, SpacingX = 3, SpacingY = 3, SpacingZ = 3, Origin = new BeamPoint3D(-165, -112, -180), XAxis = new BeamPoint3D(1, 0, 0),
                YAxis = new BeamPoint3D(0, 1, 0), ZAxis = new BeamPoint3D(0, 0, 1), HounsfieldUnits = new float[141 * 81 * 121] };
            // Without the couch: it would only darken the lateral projections.
            for (int z = 0; z < volume.SizeZ; z++) for (int y = 0; y < volume.SizeY; y++) for (int x = 0; x < volume.SizeX; x++)
            {
                double wx = -165 + 3 * x, wy = -112 + 3 * y, wz = -180 + 3 * z;
                volume.HounsfieldUnits[(z * volume.SizeY + y) * volume.SizeX + x] = Level("External", wx, wy, wz) > 0 ? -1000 : (float)Hu(wx, wy, wz);
            }
            return volume;
        });

        /// <summary>Projection for any control point of the demonstration case.</summary>
        public static BeamEyeViewImage CreateDrr(ReviewBeamAnalysis beam, ReviewControlPointSample cp)
        {
            if (cp == null) throw new ArgumentNullException("cp");
            var frame = SyntheticDrrFactory.CreateHfsFrame(cp.GantryAngleDegrees, cp.CollimatorAngleDegrees, cp.PatientSupportAngleDegrees, 1000);
            var image = CtDrrProjector.Project(Volume.Value, frame, 256, 140, CancellationToken.None);
            image.Synthetic = true; image.ControlPointIndex = cp.Index; image.GantryAngleDegrees = cp.GantryAngleDegrees; image.CollimatorAngleDegrees = cp.CollimatorAngleDegrees;
            image.BldToDisplayRotationDegrees = cp.CollimatorAngleDegrees % 360; image.PatientSupportAngleDegrees = cp.PatientSupportAngleDegrees;
            image.ProjectionDescription = DrrDescription + CtDrrProjector.MethodDescription;
            return image;
        }

        /// <summary>Triangulated surface of a star-shaped target, found along rays from its center.</summary>
        internal static TargetMeshGeometry Mesh(string id)
        {
            const int rings = 24, sectors = 48; double cx = id == "PTV_54" ? 40 : 0, cy = id == "PTV_54" ? 12 : 0, cz = id == "PTV_54" ? 25 : 0; var vertices = new List<BeamPoint3D>(); var triangles = new List<int>();
            for (int ring = 0; ring <= rings; ring++) for (int sector = 0; sector < sectors; sector++)
            {
                double latitude = ring * Math.PI / rings, longitude = sector * 2 * Math.PI / sectors, dx = Math.Sin(latitude) * Math.Cos(longitude), dy = Math.Sin(latitude) * Math.Sin(longitude), dz = Math.Cos(latitude), low = 0, high = 90;
                for (int step = 0; step < 24; step++) { double half = (low + high) / 2; if (Level(id, cx + dx * half, cy + dy * half, cz + dz * half) <= 0) low = half; else high = half; }
                vertices.Add(new BeamPoint3D(cx + dx * low, cy + dy * low, cz + dz * low)); if (ring == rings) continue;
                int a = ring * sectors + sector, b = ring * sectors + (sector + 1) % sectors; triangles.AddRange(new[] { a, b, a + sectors, b, b + sectors, a + sectors });
            }
            return new TargetMeshGeometry { Vertices = vertices, TriangleIndices = triangles.ToArray() };
        }
    }
}
