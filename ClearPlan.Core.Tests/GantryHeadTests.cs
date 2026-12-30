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
                TestAssert.True(Math.Cos(yaw) < -0.7 && Math.Abs(Math.Sin(yaw)) > 0.6, "View from the foot end and from the side: the gantry angle reads as at the machine, and the path of the head surrounds the treated part, not the legs.");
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

        public static void LabelsStayReadableAtAShortDistance()
        {
            byte[] picture;
            foreach (double couch in new[] { 0.0, 30, 330 })
                foreach (double gantry in new[] { 0.0, 50, 130, 180, 230, 310 })
                {
                    var overlay = (Canvas)Draw("TrueBeamHeadSource", gantry, out picture, couch, 335).FindName("HeadOverlay");
                    var labels = overlay.Children.OfType<Border>().ToList(); string place = " at gantry " + gantry + ", couch " + couch;
                    TestAssert.True(labels.Count >= 2, "Head and distance are named" + place);
                    var boxes = labels.Select(b => new System.Windows.Rect(Canvas.GetLeft(b), Canvas.GetTop(b), b.ActualWidth, b.ActualHeight)).ToList();
                    for (int i = 0; i < boxes.Count; i++)
                    {
                        for (int j = 0; j < i; j++) TestAssert.False(boxes[i].IntersectsWith(boxes[j]), "Labels do not cover each other" + place);
                        foreach (var dot in overlay.Children.OfType<System.Windows.Shapes.Ellipse>())
                            TestAssert.False(boxes[i].Contains(new System.Windows.Point(Canvas.GetLeft(dot) + dot.Width / 2, Canvas.GetTop(dot) + dot.Height / 2)), "The distance line stays visible" + place);
                    }
                }
        }

        public static void ArcIsCheckedEveryFiveDegrees()
        {
            var angles = CollisionSweep.Evaluate(Arc(7, 58, 0), CancellationToken.None).Frames.Select(f => Math.Round(f.Pose.GantryDegrees, 3)).ToList();
            TestAssert.Equal("7|10|15|20|25|30|35|40|45|50|55|58", string.Join("|", angles.Select(a => a.ToString(System.Globalization.CultureInfo.InvariantCulture))));
        }

        public static void ArcPictureShowsStartHeadAndColoredPath()
        {
            foreach (string language in new[] { "de", "en" })
                using (ReviewLanguage.Scope(language))
                {
                    var scene = Arc(180, 40, 0, 335, "TrueBeamHeadSource", 415); byte[] picture; var view = DrawScene(scene, "arc_" + language, out picture);
                    var model = (CollisionViewModel)view.DataContext; var frames = model.BeamFrames;
                    var states = frames.Select(f => f.StatusCode).Distinct().ToList();
                    TestAssert.True(states.Contains("model-hit") && states.Contains("model-clear") && states.Any(state => state == "partial-clear" || state == "uncertain"), "The scene has clear, close and hit positions: " + string.Join("|", states));
                    var overlay = (Canvas)view.FindName("HeadOverlay");
                    TestAssert.Equal(0, overlay.Children.OfType<System.Windows.Shapes.Polygon>().Count(), "No net of lines over the patient.");
                    // One strip per checked position on the path of the head front; its color is the result.
                    var strips = Tagged(view, "sweep").Cast<Model3DGroup>().ToList(); TestAssert.Equal(frames.Count, strips.Count, "One strip per checked position.");
                    Func<Model3DGroup, int, System.Windows.Media.Color> shade = (strip, part) => ((System.Windows.Media.SolidColorBrush)((MaterialGroup)((GeometryModel3D)strip.Children[part]).Material).Children.OfType<EmissiveMaterial>().Single().Brush).Color;
                    Func<string, int> drawn = hex => strips.Count(strip => shade(strip, 0).ToString().EndsWith(hex) && shade(strip, 1).ToString().EndsWith(hex));
                    TestAssert.Equal(frames.Count(f => f.StatusCode == "model-hit" || f.StatusCode == "hit"), drawn("F25F56"), "Red: hit.");
                    TestAssert.Equal(frames.Count(f => CollisionSweepFrameViewModel.IsClear(f.StatusCode)), drawn("46BE73"), "Green: clear.");
                    TestAssert.Equal(frames.Count - drawn("F25F56") - drawn("46BE73"), drawn("F2C45C"), "Yellow: close or uncertain."); TestAssert.True(drawn("F2C45C") > 0, "Yellow occurs.");
                    TestAssert.True(strips.Where(strip => shade(strip, 0).ToString().EndsWith("46BE73")).Max(strip => shade(strip, 0).A) * 3 < strips.Where(strip => !shade(strip, 0).ToString().EndsWith("46BE73")).Min(strip => shade(strip, 0).A), "Clear positions stay in the background, all others stand out.");
                    foreach (var strip in strips) foreach (var p in ((MeshGeometry3D)((GeometryModel3D)strip.Children[0]).Geometry).Positions)
                    { Near(420, Math.Sqrt(p.X * p.X + p.Y * p.Y), 0.01, "Front of the head"); Near(370, Math.Abs(p.Z), 0.01, "Full width of the head along the patient"); }
                    var covered = strips.SelectMany(strip => ((MeshGeometry3D)((GeometryModel3D)strip.Children[0]).Geometry).Positions).Select(p => Math.Round((Math.Atan2(p.X, -p.Y) * 180 / Math.PI + 360) % 360, 3)).ToList();
                    Near(40, covered.Min(), 0.01, "The path covers the arc and nothing else."); Near(180, covered.Max(), 0.01, "The path covers the arc and nothing else.");
                    // The line on the body lies in the plane in which the beam axis turns.
                    var cut = (MeshGeometry3D)((GeometryModel3D)Tagged(view, "plane").Single()).Geometry; TestAssert.True(cut.Positions.Count > 0 && cut.Positions.All(p => Math.Abs(p.Z) < 3.01), "Plane through the isocenter.");
                    string label = language == "de" ? "Gantry-Kopf · Start 180°" : "Gantry head · Start 180°";
                    TestAssert.True(Texts(overlay).Contains(label), string.Join("|", Texts(overlay)));
                    string heading = ((TextBlock)view.FindName("ScenePoseHeading")).Text;
                    TestAssert.True(heading.Contains(language == "de" ? "kleinster Abstand bei Gantry" : "smallest distance at gantry"), heading);
                    TestAssert.True(Texts(view).Contains(language == "de" ? "Rohr: Weg des Kopfes in 5°-Schritten, Farbe = Ergebnis" : "Tube: path of the head in 5° steps, color = result"), string.Join("|", Texts(view)));
                }
            byte[] more; DrawScene(Arc(181, 179, 0), "arc_voll", out more); DrawScene(Arc(180, 20, 330, 335), "arc_T330", out more);
            var ring = DrawScene(Arc(180, 40, 0, 0, "HalcyonBoreSource"), "arc_ring", out more);
            TestAssert.Equal(0, ((Canvas)ring.FindName("HeadOverlay")).Children.Count, "A ring stays one fixed ring.");
        }

        public static void DoseRateCourseIsCompleteOrEmpty()
        {
            var beam = RateBeam(Arc(180, 40, 0)); var course = FieldDoseRate.Segments(beam);
            TestAssert.Equal(beam.ControlPoints.Count - 1, course.Count); TestAssert.True(course.All(s => s.Estimated));
            TestAssert.Equal(beam.ControlPoints[3].EstimatedDoseRateMuPerMin, (double?)course[2].RateMuPerMin, "A value belongs to the interval that ends at its control point.");
            Near(600, course.Max(s => s.RateMuPerMin), 1e-6); TestAssert.Equal(0.0, course.Min(s => s.RateMuPerMin), "Beam off is part of the course.");
            beam.ControlPoints[5].EstimatedDoseRateMuPerMin = null; TestAssert.Equal(0, FieldDoseRate.Segments(beam).Count, "A gap is never drawn as beam off.");
            beam.DoseRateEstimateStatus = "Unavailable"; TestAssert.Equal(0, FieldDoseRate.Segments(beam).Count);
            foreach (var point in beam.ControlPoints) point.PlannedDoseRateMuPerMin = 400;
            TestAssert.True(FieldDoseRate.Segments(beam).All(s => !s.Estimated && s.RateMuPerMin == 400), "Values of the plan come first.");
            TestAssert.Equal(0, FieldDoseRate.Segments(null).Count);
        }

        public static void ArcPictureShowsDoseRateAsPins()
        {
            foreach (string language in new[] { "de", "en" })
                using (ReviewLanguage.Scope(language))
                {
                    var scene = Arc(180, 40, 0, 335, "TrueBeamHeadSource", 415); byte[] picture; var beam = RateBeam(scene); var view = DrawScene(scene, "rate_" + language, out picture, beam);
                    string legend = ((TextBlock)view.FindName("ModulationLegend")).Text;
                    TestAssert.Equal(language == "de" ? "Radiale Striche: Dosisrate (geschätzt) · 0–600 MU/min" : "Radial bars: dose rate (estimated) · 0–600 MU/min", legend);
                    TestAssert.False(Texts((Canvas)view.FindName("HeadOverlay")).Any(text => text.Contains("MU/min")), "The value stands in the legend only.");
                    var overlay = (Canvas)view.FindName("HeadOverlay"); var legendTop = ((System.Windows.FrameworkElement)view.FindName("SceneLegend")).TranslatePoint(new System.Windows.Point(), overlay).Y;
                    foreach (var label in overlay.Children.OfType<Border>()) TestAssert.True(Canvas.GetTop(label) + label.DesiredSize.Height <= legendTop + 0.5, "No label covers the legend: " + ((TextBlock)label.Child).Text);
                    // One pin per control point behind the front of the head; its height follows the rate, beam off has none.
                    CheckPins(view, scene, beam, 420, 460);
                    TestAssert.Equal(29, Tagged(view, "sweep").Count, "The path stays.");
                }
            byte[] more; var full = Arc(181, 179, 0); DrawScene(full, "rate_voll", out more, RateBeam(full)); var turned = Arc(180, 20, 330, 335); DrawScene(turned, "rate_T330", out more, RateBeam(turned));
            // Without a course of the dose rate, MU per degree take the same place and are named as such.
            using (ReviewLanguage.Scope("de"))
            {
                var scene = Arc(180, 40, 0); var beam = RateBeam(scene); beam.DoseRateEstimateStatus = "Unavailable"; var view = DrawScene(scene, "rate_ohne", out more, beam);
                TestAssert.True(((TextBlock)view.FindName("ModulationLegend")).Text.StartsWith("Radiale Striche: MU je Grad Gantrydrehung · 0–"), ((TextBlock)view.FindName("ModulationLegend")).Text); TestAssert.True(Bars(view).Count > 0);
                // A ring machine shows the same pins just inside its bore, with the same unit.
                scene = Arc(180, 40, 0, 0, "HalcyonBoreSource"); beam = RateBeam(scene); view = DrawScene(scene, "rate_ring", out more, beam);
                TestAssert.Equal("Radiale Striche: Dosisrate (geschätzt) · 0–600 MU/min", ((TextBlock)view.FindName("ModulationLegend")).Text);
                CheckPins(view, scene, beam, scene.SourceModel.BoreLimitRadiusMm * 0.78, scene.SourceModel.BoreLimitRadiusMm * 0.82);
                TestAssert.True(Bars(view).Max(pin => PinReach(pin).Max()) < scene.SourceModel.BoreLimitRadiusMm, "Inside the bore.");
                using (ReviewLanguage.Scope("en"))
                {
                    var words = Texts(DrawScene(scene, "rate_ring_en", out more, RateBeam(scene))).ToList();
                    foreach (string german in new[] { "Radial (erfasst)", "Patientenkoordinaten", "Offene Röhre" }) TestAssert.False(words.Any(text => text.Contains(german)), german + " / " + string.Join("|", words));
                }
            }
        }

        /// <summary>Exactly one pin per control point with beam on, at its angle, with a height in proportion to the dose rate.</summary>
        private static void CheckPins(CollisionView view, CollisionScene scene, ReviewBeamAnalysis beam, double nearest, double farthest)
        {
            var pins = Bars(view); var on = Enumerable.Range(1, beam.ControlPoints.Count - 1).Where(i => beam.ControlPoints[i].EstimatedDoseRateMuPerMin > 0).ToList();
            TestAssert.Equal(on.Count, pins.Count, "One pin per control point with beam on."); double full = 0;
            for (int k = 0; k < on.Count; k++) { var reach = PinReach(pins[k]); full = Math.Max(full, (reach.Max() - reach.Min()) * 600 / beam.ControlPoints[on[k]].EstimatedDoseRateMuPerMin.Value); }
            TestAssert.True(full > 60, "The differences are easy to see: " + full);
            for (int k = 0; k < on.Count; k++)
            {
                var pose = scene.Poses[on[k]]; var reach = PinReach(pins[k]); TestAssert.True(reach.Min() > nearest && reach.Min() < farthest, "Start " + reach.Min());
                Near(beam.ControlPoints[on[k]].EstimatedDoseRateMuPerMin.Value / 600, (reach.Max() - reach.Min()) / full, 0.02, "Height of pin " + on[k]);
                var points = ((MeshGeometry3D)pins[k].Geometry).Positions; var mean = new Vector3D(points.Average(p => p.X), points.Average(p => p.Y), points.Average(p => p.Z));
                TestAssert.True(Vector3D.AngleBetween(mean, new Vector3D(pose.Source.X - pose.Isocenter.X, pose.Source.Y - pose.Isocenter.Y, pose.Source.Z - pose.Isocenter.Z)) < 0.1, "Pin stands at the angle of control point " + on[k]);
            }
        }
        private static List<double> PinReach(GeometryModel3D pin) { return ((MeshGeometry3D)pin.Geometry).Positions.Select(p => ((Vector3D)p).Length).ToList(); }
        private static List<GeometryModel3D> Bars(CollisionView view)
        {
            return Tagged(view, "pins").Cast<Model3DGroup>().SelectMany(g => g.Children.OfType<GeometryModel3D>()).ToList();
        }
        private static List<Model3D> Tagged(CollisionView view, string tag)
        {
            var content = (Model3DGroup)((ModelVisual3D)((Viewport3D)view.FindName("SceneViewport")).Children[0]).Content;
            return content.Children.Where(part => (string)part.GetValue(System.Windows.FrameworkElement.TagProperty) == tag).ToList();
        }
        /// <summary>A field with dose rates from 0 to 600 MU/min along the poses of the scene.</summary>
        private static ReviewBeamAnalysis RateBeam(CollisionScene scene)
        {
            var beam = new ReviewBeamAnalysis { BeamId = "Field 1", Technique = "ARC", MetersetMu = 300, NominalDoseRateMuPerMin = 600, DoseRateEstimateStatus = "Estimated", NativeGeometryFingerprint = "beam" };
            double turned = scene.Poses[1].GantryDegrees - scene.Poses[0].GantryDegrees; beam.GantryDirection = turned > 0 && turned < 180 || turned < -180 ? "Clockwise" : "CounterClockwise";
            double sum = 0; beam.ControlPoints = new List<ReviewControlPointSample>();
            for (int i = 0; i < scene.Poses.Count; i++)
            {
                double share = i == 0 ? 0 : i % 25 < 3 ? 0 : i % 25 == 12 ? 1 : 0.25 + 0.7 * Math.Abs(Math.Sin(i * 0.13)); sum += share;
                beam.ControlPoints.Add(new ReviewControlPointSample { Index = i, GantryAngleDegrees = scene.Poses[i].GantryDegrees, CumulativeMetersetWeight = sum,
                    EstimatedDoseRateMuPerMin = i == 0 ? (double?)null : 600 * share, EstimatedSegmentDurationSeconds = i == 0 ? (double?)null : 0.33 });
            }
            foreach (var point in beam.ControlPoints) point.CumulativeMetersetWeight /= sum;
            return beam;
        }

        private static CollisionScene Arc(double from, double to, double couch, double bodyRadius = 0, string kind = "TrueBeamHeadSource", double bodyWidth = 0)
        {
            var scene = Scene(kind, from, couch, bodyRadius, bodyWidth); int index = 0; var poses = new List<CollisionPose>();
            double travel = to - from, step = travel < 0 ? -2 : 2; if (Math.Abs(travel) < 3) { travel = -358; step = -2; }
            for (double moved = 0; ; moved += step)
            {
                bool last = Math.Abs(moved) >= Math.Abs(travel); double angle = ((from + (last ? travel : moved)) % 360 + 360) % 360;
                var pose = Pose(angle, couch); pose.ControlPointIndex = index++; poses.Add(pose); if (last) break;
            }
            scene.Poses = poses; return scene;
        }

        private static CollisionView Draw(string kind, double angle, out byte[] picture, double couch = 0, double bodyRadius = 0)
        {
            return DrawScene(Scene(kind, angle, couch, bodyRadius), kind + "_" + angle + (couch == 0 ? "" : "_T" + couch) + (bodyRadius == 0 ? "" : "_nah") + "_" + ReviewLanguage.Code, out picture);
        }
        private static CollisionView DrawScene(CollisionScene scene, string file, out byte[] picture, ReviewBeamAnalysis beam = null)
        {
            var snapshot = SyntheticScenarioFactory.Create("baseline-pass"); snapshot.Synthetic = false; // native-mode contract, synthetic surfaces
            scene.PlanKey = snapshot.ActivePlanKey;
            if (beam != null)
            {
                snapshot.PlanAnalysis.Beams = new List<ReviewBeamAnalysis> { beam }; snapshot.PlanAnalysis.NativePlanFingerprint = scene.NativePlanFingerprint = "plan";
                scene.NativeBeamFingerprints = new Dictionary<string, string> { { beam.BeamId, beam.NativeGeometryFingerprint } };
            }
            var model = new CollisionViewModel(snapshot); model.SetScene(scene, null, CollisionSweep.Evaluate(scene, CancellationToken.None));
            model.IncludeInReport = true;
            if (model.WorstPoseCommand.CanExecute(null)) model.WorstPoseCommand.Execute(null);
            var view = new CollisionView { DataContext = model };
            view.Measure(new System.Windows.Size(1340, 800)); view.Arrange(new System.Windows.Rect(0, 0, 1340, 800)); view.UpdateLayout();
            const BindingFlags flags = BindingFlags.NonPublic | BindingFlags.Instance;
            typeof(CollisionView).GetField("captureRequested", flags).SetValue(view, true);
            typeof(CollisionView).GetMethod("DrawScene", flags).Invoke(view, null); view.UpdateLayout();
            picture = model.IllustrationPng; TestAssert.NotNull(picture);
            string folder = Environment.GetEnvironmentVariable("CLEARPLAN_TEST_PICTURES");
            if (!string.IsNullOrEmpty(folder)) File.WriteAllBytes(Path.Combine(folder, file + ".png"), picture);
            return view;
        }

        internal static CollisionScene Scene(string kind, double angle, double couch = 0, double bodyRadius = 0, double bodyWidth = 0)
        {
            var scene = SyntheticCollisionFactory.Create("plan"); scene.Synthetic = false; scene.Profile = null; scene.NativeMachineId = "TEST";
            scene.PatientPosition = "HFS"; scene.NominalCoordinatesSupported = true; scene.SupportedCoordinates = true;
            // Fine triangles as in a real structure set: the reported lower bound then equals the drawn distance closely.
            foreach (var surface in scene.Surfaces) surface.Mesh = Refine(surface.Mesh, surface.Role == "Support" ? 6 : 2);
            // A larger body leaves only a few centimeters to the head.
            if (bodyRadius > 0) foreach (var surface in scene.Surfaces.Where(item => item.Role == "External"))
            {
                double wide = surface.Mesh.Vertices.Max(q => Math.Abs(q.X)), high = surface.Mesh.Vertices.Max(q => Math.Abs(q.Y));
                surface.Mesh = new TargetMeshGeometry { TriangleIndices = surface.Mesh.TriangleIndices, Vertices = surface.Mesh.Vertices.Select(v => new BeamPoint3D(v.X * (bodyWidth > 0 ? bodyWidth : bodyRadius) / wide, v.Y * bodyRadius / high, v.Z)).ToList() };
            }
            scene.Poses = new List<CollisionPose> { Pose(angle, couch) };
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
        private static CollisionPose Pose(double angle, double couch)
        {
            double a = angle * Math.PI / 180, t = couch * Math.PI / 180;
            return new CollisionPose { BeamId = "Field 1", GantryDegrees = angle, PatientSupportAngleDegrees = couch, Isocenter = new BeamPoint3D(0, 0, 0),
                Source = new BeamPoint3D(1000 * Math.Sin(a) * Math.Cos(t), -1000 * Math.Cos(a), -1000 * Math.Sin(a) * Math.Sin(t)) };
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
