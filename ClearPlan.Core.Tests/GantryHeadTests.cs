using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading;
using System.Windows.Controls;
using System.Windows.Media.Media3D;
using ClearPlan.Core.Collision;
using ClearPlan.Core.Localization;
using ClearPlan.Core.PlanAnalysis;
using ClearPlan.Core.Simulation;
using ClearPlan.Presentation.ViewModels;
using ClearPlan.Presentation.Views;

namespace ClearPlan.Core.Tests
{
    /// <summary>The gantry head of a C-arm machine must be recognizable in the clearance picture, not only its front edge.</summary>
    internal static class GantryHeadTests
    {
        private const double Reach = 700;

        public static void ClosestApproachJoinsSurfaceAndHead()
        {
            var scene = Scene("TrueBeamHeadSource", 0);
            var line = GantryHeadGeometry.Closest(scene, scene.Poses[0], false);
            TestAssert.NotNull(line);
            TestAssert.Equal("External", line.Role);
            Near(295, line.DistanceMm, 0.01, "Body top at 105 mm, inner head front at 400 mm.");
            Near(-105, line.Surface.Y, 0.01); Near(-400, line.Head.Y, 0.01);
            foreach (double angle in new[] { 40.0, 90, 180, 315 })
            {
                scene = Scene("TrueBeamHeadSource", angle);
                line = GantryHeadGeometry.Closest(scene, scene.Poses[0], false);
                Near(line.DistanceMm, Length(line.Surface, line.Head), 0.001, "The drawn line has the reported length.");
                var frame = CollisionSweep.Evaluate(scene, CancellationToken.None).Frames.Single();
                Near(new[] { frame.BodyClearanceMm, frame.TableClearanceMm }.Where(v => v.HasValue).Min(v => v.Value), line.DistanceMm, 0.01,
                    "Picture and clearance table use the same surface and head.");
            }
            TestAssert.Equal(null, GantryHeadGeometry.Closest(Scene("HalcyonBoreSource", 0), scene.Poses[0], false), "A ring has no moving head.");
        }

        public static void HeadBodyIsTheClosedModelVolume()
        {
            var model = Scene("TrueBeamHeadSource", 0).SourceModel;
            var mesh = (MeshGeometry3D)Static("GantryHead").Invoke(null, new object[] { new Point3D(1, 2, 3), new Vector3D(0, 0, 1), GantryHeadGeometry.Outline(model) });
            double volume = 0, low = double.MaxValue, high = 0;
            for (int i = 0; i < mesh.TriangleIndices.Count; i += 3)
            {
                Vector3D a = Local(mesh, i), b = Local(mesh, i + 1), c = Local(mesh, i + 2);
                volume += Vector3D.DotProduct(a, Vector3D.CrossProduct(b, c)) / 6;
            }
            foreach (var p in mesh.Positions) { low = Math.Min(low, p.Z - 3); high = Math.Max(high, p.Z - 3); }
            double rear = Math.Sqrt(Reach * Reach - 370 * 370), cap = Math.PI * (2 * Reach * Reach * Reach / 3 - Reach * Reach * rear + rear * rear * rear / 3);
            double expected = Math.PI * (200 * 200 * 20 + 370 * 370 * (rear - 420)) + cap;
            TestAssert.True(Math.Abs(volume / expected - 1) < 0.01, "Outward faces of one closed body, no invented housing: " + volume / expected);
            Near(400, low, 0.001); Near(Reach, high, 0.001);
        }

        public static void PictureShowsHeadAxisAndDistance()
        {
            foreach (string language in new[] { "de", "en" })
                using (ReviewLanguage.Scope(language))
                {
                    byte[] picture; var view = Draw("TrueBeamHeadSource", 315, out picture);
                    var overlay = (Canvas)view.FindName("HeadOverlay"); TestAssert.NotNull(overlay);
                    var texts = Texts(overlay);
                    TestAssert.True(texts.Contains(language == "de" ? "Gantry-Kopf" : "Gantry head"), string.Join("|", texts));
                    var model = (CollisionViewModel)view.DataContext;
                    string distance = model.SelectedFrame.MinimumDisplayedDistance.Value.ToString("0.0", System.Globalization.CultureInfo.InvariantCulture) + " mm";
                    TestAssert.True(texts.Contains(distance), "Smallest distance as in the report: " + distance + " / " + string.Join("|", texts));
                    TestAssert.Equal(2, overlay.Children.OfType<System.Windows.Shapes.Line>().Count(line => (string)line.Tag == "axis" || (string)line.Tag == "distance"));
                    foreach (var label in overlay.Children.OfType<Border>())
                    {
                        double x = Canvas.GetLeft(label), y = Canvas.GetTop(label);
                        TestAssert.True(x >= 0 && y >= 0 && x + label.ActualWidth <= overlay.ActualWidth + 0.5 && y + label.ActualHeight <= overlay.ActualHeight + 0.5, "Label inside the picture.");
                    }
                    var everything = Texts(view).Concat(new[] { ((TextBlock)view.FindName("ModulationLegend")).Text }).ToList();
                    TestAssert.False(everything.Any(text => text.Contains("unavailable")), "A fixed gantry needs no note about modulation.");
                    if (language == "de") TestAssert.True(everything.Contains("Frei") && !everything.Contains("Clear") && !everything.Contains("Support"), string.Join("|", everything));
                    using (var pixels = new Bitmap(new MemoryStream(picture)))
                    {
                        int head = 0, all = 0;
                        for (int y = 0; y < pixels.Height; y += 4) for (int x = 0; x < pixels.Width; x += 4)
                        {
                            var c = pixels.GetPixel(x, y); all++;
                            if (c.R > 75 && Math.Abs(c.R - c.G) < 30 && Math.Abs(c.G - c.B) < 30) head++;
                        }
                        TestAssert.True(head > all * 0.04, "The head is a visible body, not a thin ring: " + 100.0 * head / all + " %");
                    }
                }
        }

        public static void PictureLooksAtTheFrontOfTheHead()
        {
            var direction = Static("HeadViewYaw");
            foreach (double gantry in new[] { 0.0, 30, 90, 150, 180, 210, 270, 315, 343 })
            {
                double yaw = (double)direction.Invoke(null, new object[] { Scene("TrueBeamHeadSource", gantry).Poses[0] }) * Math.PI / 180, g = gantry * Math.PI / 180;
                TestAssert.True(Math.Cos(yaw) < -0.8, "View from the foot end towards the gantry, so that the gantry angle reads as at the machine.");
                TestAssert.True(Math.Sin(yaw) * Math.Sin(g) <= 1e-9, "The head stands on the far side and does not hide the patient at gantry " + gantry);
            }
            byte[] picture;
            foreach (double gantry in new[] { 343.0, 90, 180 }) Draw("TrueBeamHeadSource", gantry, out picture);
        }

        public static void PictureTextIsReadableInPrint()
        {
            byte[] picture; var view = Draw("TrueBeamHeadSource", 315, out picture);
            foreach (string name in new[] { "SceneHeadingPanel", "SceneLegend" })
                TestAssert.True(((System.Windows.FrameworkElement)view.FindName(name)).LayoutTransform.Value.M11 >= 1.3, name + ": larger text in the report, where the picture is only 9 to 13 cm wide.");
            var viewport = (System.Windows.FrameworkElement)view.FindName("SceneViewport"); var legend = (System.Windows.FrameworkElement)view.FindName("SceneLegend");
            TestAssert.True(viewport.Margin.Bottom >= legend.ActualHeight * legend.LayoutTransform.Value.M22, "The larger legend does not cover the scene.");
            TestAssert.Equal("Frei", ((System.Windows.Documents.Run)view.FindName("SceneSummary")).Text);
            foreach (var item in new[] { Tuple.Create("BodyLegend", "body"), Tuple.Create("CouchLegend", "couch"), Tuple.Create("HeadLegend", "gantry-head") })
                TestAssert.Equal(ClearPlan.Core.Settings.ImageColors.Hex(item.Item2), "#" + ((TextBlock)view.FindName(item.Item1)).Foreground.ToString().Substring(3), item.Item1);
        }

        public static void RingPictureHasNoHead()
        {
            byte[] picture; var view = Draw("HalcyonBoreSource", 315, out picture);
            TestAssert.Equal(0, ((Canvas)view.FindName("HeadOverlay")).Children.Count);
            TestAssert.Equal(System.Windows.Visibility.Collapsed, ((TextBlock)view.FindName("HeadLegend")).Visibility);
        }

        public static void ArmIsAClosedBodyBehindTheHead()
        {
            var iso = new Point3D(1, 2, 3); var up = new Vector3D(0, -1, 0);
            var mesh = (MeshGeometry3D)Static("GantryArm").Invoke(null, new object[] { iso, up, Reach });
            double volume = 0;
            for (int i = 0; i < mesh.TriangleIndices.Count; i += 3)
                volume += Vector3D.DotProduct(Local(mesh, i), Vector3D.CrossProduct(Local(mesh, i + 1), Local(mesh, i + 2))) / 6;
            TestAssert.True(volume > 0, "Faces look outward, so that only one translucent layer is drawn.");
            foreach (var p in mesh.Positions)
            {
                double radial = Vector3D.DotProduct(p - iso, up);
                TestAssert.True(radial >= Reach - 0.001 || p.Z - iso.Z >= 700, "The schematic arm never enters the space between head and patient: " + p);
            }
        }

        public static void PictureShowsTheArmOnlyWithARotatedCouch()
        {
            foreach (string language in new[] { "de", "en" })
                using (ReviewLanguage.Scope(language))
                {
                    byte[] picture; var view = Draw("TrueBeamHeadSource", 30, out picture, 60);
                    var legend = (TextBlock)view.FindName("ArmLegend"); TestAssert.NotNull(legend);
                    TestAssert.Equal(System.Windows.Visibility.Visible, legend.Visibility);
                    TestAssert.Equal(language == "de" ? "Arm: Schema, nicht gerechnet" : "Arm: schematic, not calculated", legend.Text);
                    TestAssert.True(Texts((Canvas)view.FindName("HeadOverlay")).Contains("Arm"));
                    using (var pixels = new Bitmap(new MemoryStream(picture)))
                    {
                        int body = 0, all = 0;
                        for (int y = 0; y < pixels.Height; y += 4) for (int x = 0; x < pixels.Width; x += 4)
                        { var c = pixels.GetPixel(x, y); all++; if (c.G > c.R * 1.25 && c.B > c.R * 1.2 && c.G > 80) body++; }
                        TestAssert.True(body > all * 0.02, "The patient stays visible: " + 100.0 * body / all + " %");
                    }
                    view = Draw("TrueBeamHeadSource", 30, out picture);
                    TestAssert.Equal(System.Windows.Visibility.Collapsed, ((TextBlock)view.FindName("ArmLegend")).Visibility, "No arm without couch rotation.");
                    TestAssert.False(Texts((Canvas)view.FindName("HeadOverlay")).Contains("Arm"));
                    view = Draw("HalcyonBoreSource", 30, out picture, 60);
                    TestAssert.Equal(System.Windows.Visibility.Collapsed, ((TextBlock)view.FindName("ArmLegend")).Visibility, "A ring has no arm.");
                }
            byte[] more;
            foreach (var pose in new[] { Tuple.Create(330.0, 90.0), Tuple.Create(210.0, 315.0), Tuple.Create(0.0, 270.0), Tuple.Create(150.0, 20.0), Tuple.Create(270.0, 340.0) })
            {
                var overlay = (Canvas)Draw("TrueBeamHeadSource", pose.Item1, out more, pose.Item2).FindName("HeadOverlay");
                var boxes = overlay.Children.OfType<Border>().Select(b => new System.Windows.Rect(Canvas.GetLeft(b), Canvas.GetTop(b), b.ActualWidth, b.ActualHeight)).ToList();
                for (int i = 0; i < boxes.Count; i++) for (int j = 0; j < i; j++)
                    TestAssert.False(boxes[i].IntersectsWith(boxes[j]), "Labels do not cover each other at gantry " + pose.Item1 + ", couch " + pose.Item2);
            }
        }

        public static void ReportNamesTheArmAsNotCalculated()
        {
            foreach (string language in new[] { "de", "en" })
                using (ReviewLanguage.Scope(language))
                {
                    string expected = language == "de" ? "Gantry-Arm nicht mitgerechnet" : "Gantry arm not included";
                    var beam = new ClearPlan.Core.Review.CollisionReportBeam { HeadModelOnly = true, Rows = new List<ClearPlan.Core.Review.CollisionReportRow> { new ClearPlan.Core.Review.CollisionReportRow { CouchDegrees = 360 } } };
                    TestAssert.False(beam.ScopeNote.Contains(expected), "Couch at 0°.");
                    beam.Rows[0].CouchDegrees = 45; TestAssert.True(beam.ScopeNote.Contains(expected), beam.ScopeNote);
                    beam.HeadModelOnly = false; TestAssert.False(beam.ScopeNote.Contains(expected), "Ring machine.");
                    foreach (string kind in new[] { "TrueBeamHeadSource", "HalcyonBoreSource" })
                    {
                        var snapshot = SyntheticScenarioFactory.Create("baseline-pass"); snapshot.Synthetic = false;
                        var scene = Scene(kind, 30, 60); scene.PlanKey = snapshot.ActivePlanKey;
                        var model = new CollisionViewModel(snapshot); model.SetScene(scene, null, CollisionSweep.Evaluate(scene, CancellationToken.None)); model.IncludeInReport = true;
                        CollisionView.CaptureReportSweep(model);
                        TestAssert.Equal(kind == "TrueBeamHeadSource", snapshot.CollisionBeams.Single().ScopeNote.Contains(expected), kind);
                    }
                }
        }

        public static void LabelsStayReadableAtAShortDistance()
        {
            byte[] picture;
            foreach (double couch in new[] { 0.0, 30, 330 })
                foreach (double gantry in new[] { 0.0, 50, 130, 180, 230, 310 })
                {
                    var overlay = (Canvas)Draw("TrueBeamHeadSource", gantry, out picture, couch, 335).FindName("HeadOverlay");
                    var labels = overlay.Children.OfType<Border>().ToList(); string place = " at gantry " + gantry + ", couch " + couch;
                    TestAssert.True(labels.Count >= (couch == 0 ? 2 : 3), "Head, distance and arm are named" + place);
                    var boxes = labels.Select(b => new System.Windows.Rect(Canvas.GetLeft(b), Canvas.GetTop(b), b.ActualWidth, b.ActualHeight)).ToList();
                    for (int i = 0; i < boxes.Count; i++)
                    {
                        for (int j = 0; j < i; j++) TestAssert.False(boxes[i].IntersectsWith(boxes[j]), "Labels do not cover each other" + place);
                        foreach (var dot in overlay.Children.OfType<System.Windows.Shapes.Ellipse>())
                            TestAssert.False(boxes[i].Contains(new System.Windows.Point(Canvas.GetLeft(dot) + dot.Width / 2, Canvas.GetTop(dot) + dot.Height / 2)), "The distance line stays visible" + place);
                    }
                }
        }

        private static CollisionView Draw(string kind, double angle, out byte[] picture, double couch = 0, double bodyRadius = 0)
        {
            var snapshot = SyntheticScenarioFactory.Create("baseline-pass"); snapshot.Synthetic = false; // native-mode contract, synthetic surfaces
            var scene = Scene(kind, angle, couch, bodyRadius); scene.PlanKey = snapshot.ActivePlanKey;
            var model = new CollisionViewModel(snapshot); model.SetScene(scene, null, CollisionSweep.Evaluate(scene, CancellationToken.None));
            model.IncludeInReport = true;
            var view = new CollisionView { DataContext = model };
            view.Measure(new System.Windows.Size(1340, 800)); view.Arrange(new System.Windows.Rect(0, 0, 1340, 800)); view.UpdateLayout();
            const BindingFlags flags = BindingFlags.NonPublic | BindingFlags.Instance;
            typeof(CollisionView).GetField("captureRequested", flags).SetValue(view, true);
            typeof(CollisionView).GetMethod("DrawScene", flags).Invoke(view, null); view.UpdateLayout();
            picture = model.IllustrationPng; TestAssert.NotNull(picture);
            string folder = Environment.GetEnvironmentVariable("CLEARPLAN_TEST_PICTURES");
            if (!string.IsNullOrEmpty(folder)) File.WriteAllBytes(Path.Combine(folder, kind + "_" + angle + (couch == 0 ? "" : "_T" + couch) + (bodyRadius == 0 ? "" : "_nah") + "_" + ReviewLanguage.Code + ".png"), picture);
            return view;
        }

        internal static CollisionScene Scene(string kind, double angle, double couch = 0, double bodyRadius = 0)
        {
            var scene = SyntheticCollisionFactory.Create("plan"); scene.Synthetic = false; scene.Profile = null; scene.NativeMachineId = "TEST";
            scene.PatientPosition = "HFS"; scene.NominalCoordinatesSupported = true; scene.SupportedCoordinates = true;
            // Fine triangles as in a real structure set: the reported lower bound then equals the drawn distance closely.
            foreach (var surface in scene.Surfaces) surface.Mesh = Refine(surface.Mesh, surface.Role == "Support" ? 6 : 2);
            // A larger body leaves only a few centimeters to the head.
            if (bodyRadius > 0) foreach (var surface in scene.Surfaces.Where(item => item.Role == "External"))
            {
                double wide = surface.Mesh.Vertices.Max(q => Math.Abs(q.X)), high = surface.Mesh.Vertices.Max(q => Math.Abs(q.Y));
                surface.Mesh = new TargetMeshGeometry { TriangleIndices = surface.Mesh.TriangleIndices, Vertices = surface.Mesh.Vertices.Select(v => new BeamPoint3D(v.X * bodyRadius / wide, v.Y * bodyRadius / high, v.Z)).ToList() };
            }
            double a = angle * Math.PI / 180, t = couch * Math.PI / 180;
            scene.Poses = new List<CollisionPose> { new CollisionPose { BeamId = "Field 1", GantryDegrees = angle, PatientSupportAngleDegrees = couch, Isocenter = new BeamPoint3D(0, 0, 0),
                Source = new BeamPoint3D(1000 * Math.Sin(a) * Math.Cos(t), -1000 * Math.Cos(a), -1000 * Math.Sin(a) * Math.Sin(t)) } };
            scene.SourceModel = new SourceCollisionModel { ModelId = "test", Kind = kind };
            if (kind == "TrueBeamHeadSource")
            {
                scene.SourceModel.ReachRadiusMm = Reach; scene.SourceModel.WarningMarginMm = 30; scene.SourceModel.SourceAngularMarginDegrees = 5;
                scene.SourceModel.HeadObstacles = new List<SourceHeadObstacle> { new SourceHeadObstacle { FrontFaceFromIsoMm = 420, RadiusMm = 370 },
                    new SourceHeadObstacle { FrontFaceFromIsoMm = 400, RadiusMm = 200 } };
            }
            else { scene.SourceModel.BoreWarningRadiusMm = 480; scene.SourceModel.BoreLimitRadiusMm = 500; scene.SourceModel.LeadingWarningFromIsoMm = 850; scene.SourceModel.LeadingLimitFromIsoMm = 900; }
            return scene;
        }
        private static TargetMeshGeometry Refine(TargetMeshGeometry mesh, int levels)
        {
            var v = mesh.Vertices.ToList(); var t = mesh.TriangleIndices;
            for (int level = 0; level < levels; level++)
            {
                var middle = new Dictionary<Tuple<int, int>, int>(); var next = new List<int>();
                Func<int, int, int> half = (a, b) =>
                {
                    var key = Tuple.Create(Math.Min(a, b), Math.Max(a, b)); int index;
                    if (!middle.TryGetValue(key, out index))
                    { index = v.Count; v.Add(new BeamPoint3D((v[a].X + v[b].X) / 2, (v[a].Y + v[b].Y) / 2, (v[a].Z + v[b].Z) / 2)); middle.Add(key, index); }
                    return index;
                };
                for (int i = 0; i < t.Length; i += 3)
                { int ab = half(t[i], t[i + 1]), bc = half(t[i + 1], t[i + 2]), ca = half(t[i + 2], t[i]); next.AddRange(new[] { t[i], ab, ca, ab, t[i + 1], bc, ca, bc, t[i + 2], ab, bc, ca }); }
                t = next.ToArray();
            }
            return new TargetMeshGeometry { Vertices = v, TriangleIndices = t };
        }
        private static List<string> Texts(System.Windows.DependencyObject root)
        {
            var result = new List<string>();
            for (int i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(root); i++)
            {
                var child = System.Windows.Media.VisualTreeHelper.GetChild(root, i); var text = child as TextBlock;
                if (text != null && text.IsVisible | text.Visibility == System.Windows.Visibility.Visible) result.Add(text.Text);
                result.AddRange(Texts(child));
            }
            return result;
        }
        private static Vector3D Local(MeshGeometry3D mesh, int index) { return mesh.Positions[mesh.TriangleIndices[index]] - new Point3D(1, 2, 3); }
        private static MethodInfo Static(string name) { var m = typeof(CollisionView).GetMethod(name, BindingFlags.NonPublic | BindingFlags.Static); TestAssert.NotNull(m, name); return m; }
        private static double Length(BeamPoint3D a, BeamPoint3D b) { return Math.Sqrt((a.X - b.X) * (a.X - b.X) + (a.Y - b.Y) * (a.Y - b.Y) + (a.Z - b.Z) * (a.Z - b.Z)); }
        private static void Near(double expected, double actual, double tolerance, string message = "") { TestAssert.True(Math.Abs(expected - actual) <= tolerance, message + " " + expected + " / " + actual); }
    }
}
