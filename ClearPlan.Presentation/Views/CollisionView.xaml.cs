using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Media.Media3D;
using System.Windows.Threading;
using ClearPlan.Core.Collision;
using ClearPlan.Core.PlanAnalysis;
using ClearPlan.Core.Review;
using ClearPlan.Presentation.ViewModels;

namespace ClearPlan.Presentation.Views
{
    public partial class CollisionView : UserControl
    {
        private CollisionViewModel model;
        private bool pending;
        private readonly DispatcherTimer playback = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(500) };
        private CollisionScene cachedScene;
        private readonly Dictionary<CollisionSurface, MeshGeometry3D> surfaceMeshes = new Dictionary<CollisionSurface, MeshGeometry3D>();
        private readonly Dictionary<CollisionPose, List<MeshGeometry3D>> envelopeMeshes = new Dictionary<CollisionPose, List<MeshGeometry3D>>();
        private readonly Dictionary<CollisionPose, ClosestApproach> closestApproaches = new Dictionary<CollisionPose, ClosestApproach>();
        private List<Point3D> framingPoints;
        private string framingBeam;
        private bool framingBody, framingTable, framingEnvelope, framingRoom, framingGhosts;
        private bool framingPlayback, renderedPlayback;
        private CollisionPose framingPose;
        private bool captureRequested;
        private bool reportOrientationLayout;
        private const double ReportTextScale = 1.4; // the picture is printed only 9 to 13 cm wide
        private byte[] orientationPng;
        private ReviewBeamAnalysis insetBeam;
        private ReviewControlPointSample insetCp;
        private CollisionScene insetScene;
        private ApertureGeometry insetAperture;
        private Point? orbitStart;
        private void OrbitStart(object sender, MouseButtonEventArgs e)
        {
            if (model == null || !model.HasScene) return;
            model.StopPlayback(); orbitStart = e.GetPosition(IllustrationRoot); IllustrationRoot.CaptureMouse(); e.Handled = true;
        }
        private void OrbitStop(object sender, MouseButtonEventArgs e) { orbitStart = null; IllustrationRoot.ReleaseMouseCapture(); }
        private void OrbitMove(object sender, MouseEventArgs e)
        {
            if (!orbitStart.HasValue || model == null || e.LeftButton != MouseButtonState.Pressed) return;
            var current = e.GetPosition(IllustrationRoot); var delta = current - orbitStart.Value; orbitStart = current;
            model.Yaw = Math.IEEERemainder(model.Yaw + delta.X * 0.35, 360);
            model.Elevation = Math.Max(-75, Math.Min(75, model.Elevation + delta.Y * 0.3));
        }
        private void ZoomScene(object sender, MouseWheelEventArgs e)
        { if (model == null || !model.HasScene) return; model.Zoom = Math.Max(0.6, Math.Min(2, model.Zoom * (e.Delta > 0 ? 1.12 : 1/1.12))); e.Handled = true; }
        public static void CaptureReportSweep(CollisionViewModel source)
        {
            if (source == null) throw new ArgumentNullException(nameof(source));
            if (System.Threading.Thread.CurrentThread.GetApartmentState() != System.Threading.ApartmentState.STA)
                throw new InvalidOperationException("WPF collision capture requires the owner STA.");
            source.StopPlayback(); source.StoreReportSweep(null);
            if (source.Sweep == null || source.Sweep.Frames.Count == 0) { source.StoreIllustration(null); return; }
            if (!source.IncludeInReport || !source.HasScene) return;
            string selectedBeam = source.SelectedBeamId; int selectedPosition = source.PosePosition;
            bool ghosts = source.GhostsVisible;
            var reports = new List<CollisionReportBeam>();
            var view = new CollisionView { DataContext = source, captureRequested = true };
            try
            {
                view.Measure(new Size(1340, 800)); view.Arrange(new Rect(0, 0, 1340, 800)); view.UpdateLayout();
                source.GhostsVisible = true;
                foreach (string beam in source.BeamIds)
                {
                    source.SelectedBeamId = beam;
                    var minimum = source.BeamFrames.Where(f => f.MinimumDisplayedDistance.HasValue).OrderBy(f => f.MinimumDisplayedDistance.Value).FirstOrDefault();
                    source.SelectedFrame = minimum ?? source.BeamFrames.FirstOrDefault();
                    view.DrawScene();
                    var rows = source.BeamFrames.Select(f => new CollisionReportRow {
                        GantryDegrees = f.Frame.Pose.GantryDegrees, Interpolated = f.Frame.Interpolated,
                        CouchDegrees = f.Frame.Pose.PatientSupportAngleDegrees, MinimumDistanceMm = f.MinimumDisplayedDistance,
                        CapturedControlPointIndex = f.Frame.CapturedControlPointIndex,
                        Status = f.StatusCode, BodyDistance = f.BodyDistanceText, TableDistance = f.TableDistanceText,
                        BodyStatus = f.BodyStatusCode, TableStatus = f.TableStatusCode, Reason = f.Reason }).ToList();
                    string status = CollisionSweepFrameViewModel.Aggregate(rows.Select(r => r.Status));
                    reports.Add(new CollisionReportBeam { BeamId = beam, Status = status, RadialOnly = source.IsRadialReview, BodyOnly = !source.HasSeparateSupport, OverviewPng = source.IllustrationPng,
                        OrientationPng = view.orientationPng,
                        FirstCapturedPoseWhenMinimumUnavailable = minimum == null,
                        CtCoverageIncomplete = source.Scene.ExternalTruncatedAtCtBoundary,
                        Summary = source.IsRadialReview ? (source.HasSeparateSupport ? "Open bore: radial gap of captured body/support surfaces; no axial end wall."
                            : "Open bore: radial gap of captured body only; no axial end wall. No separate table model; table clearance not assessed.")
                            : source.HasSeparateSupport ? "Captured body and support surfaces; nominal source model."
                            : "Captured body only; no separate table model. Table clearance is not assessed.", Rows = rows });
                }
            }
            finally
            {
                source.SelectedBeamId = selectedBeam; source.PosePosition = selectedPosition; source.GhostsVisible = ghosts;
                view.DataContext = null;
            }
            CaptureReportIllustration(source); // retain the selected-image compatibility field after restoring GUI state
            source.StoreReportSweep(reports);
        }
        /// <summary>Render the same detached scene as the GUI, without showing a window or accessing ESAPI.</summary>
        public static void CaptureReportIllustration(CollisionViewModel source)
        {
            if (source == null) throw new ArgumentNullException(nameof(source));
            if (System.Threading.Thread.CurrentThread.GetApartmentState() != System.Threading.ApartmentState.STA)
                throw new InvalidOperationException("WPF collision capture requires the owner STA.");
            source.StoreIllustration(null);
            if (!source.IncludeInReport || !source.HasScene || source.IsLoading) return;
            var view = new CollisionView { DataContext = source, captureRequested = true };
            try
            {
                // Explicit layout replaces Loaded/SizeChanged, which a headless export never raises.
                view.Measure(new Size(1340, 800));
                view.Arrange(new Rect(0, 0, 1340, 800));
                view.UpdateLayout();
                view.DrawScene();
            }
            finally { view.DataContext = null; }
        }
        public CollisionView()
        {
            InitializeComponent();
            playback.Tick += (s, e) => { if (model == null || !IsVisible) { playback.Stop(); if (model != null) model.StopPlayback(); } else model.AdvancePlayback(); };
            DataContextChanged += ContextChanged;
            Loaded += (s, e) => { Connect(); if (model != null && model.WorstPoseCommand.CanExecute(null)) model.WorstPoseCommand.Execute(null);
                if (model != null && model.CameraAtStart && model.RoomView && HasHead(model.SelectedPose)) model.Yaw = HeadViewYaw(model.SelectedPose); ScheduleRender(); };
            Unloaded += (s, e) => { playback.Stop(); if (model != null) { model.StopPlayback(); model.SceneChanged -= Changed; model.PropertyChanged -= ModelPropertyChanged; } model = null; };
            IsVisibleChanged += (s, e) => { if (!IsVisible) { playback.Stop(); if (model != null) model.StopPlayback(); } };
            SizeChanged += (s, e) => ScheduleRender();
            Loaded += (s, e) => ClearPlan.Core.Localization.ReviewLanguage.Changed += LanguageChanged;
            Unloaded += (s, e) => ClearPlan.Core.Localization.ReviewLanguage.Changed -= LanguageChanged;
        }
        private void LanguageChanged(object sender, EventArgs args) { ScheduleRender(); }
        private void ContextChanged(object sender, DependencyPropertyChangedEventArgs args) { Connect(); ScheduleRender(); }
        private void Connect()
        {
            playback.Stop();
            if (model != null) { model.StopPlayback(); model.SceneChanged -= Changed; model.PropertyChanged -= ModelPropertyChanged; }
            model = DataContext as CollisionViewModel;
            if (model != null) { model.SceneChanged += Changed; model.PropertyChanged += ModelPropertyChanged; }
        }
        private void ModelPropertyChanged(object sender, PropertyChangedEventArgs args)
        {
            if (model != null && renderedPlayback != model.IsPlaying) { renderedPlayback=model.IsPlaying; ScheduleRender(); }
            if (model != null && model.IsPlaying && IsLoaded && IsVisible) playback.Start();
            else playback.Stop();
        }
        private void Changed(object sender, EventArgs args) { ScheduleRender(); }
        private void ScheduleRender()
        {
            if (pending) return;
            pending = true;
            Dispatcher.BeginInvoke(new Action(() =>
            {
                pending = false;
                if (!IsLoaded) return;
                try { DrawScene(); }
                catch (Exception)
                {
                    SceneViewport.Children.Clear();
                    ClearRoomReference();
                    if (model != null) model.SetFailure("3D-Geometrie konnte nicht sicher dargestellt werden. Daten prüfen und erneut laden.");
                }
            }), DispatcherPriority.Render);
        }
        private void DrawMlcInset()
        {
            var beam = model == null ? null : model.MlcBeam;
            var cp = model == null ? null : model.MlcControlPoint;
            var aperture = cp == null ? null : cp.Aperture;
            var scene = model == null ? null : model.Scene;
            if (ReferenceEquals(insetScene,scene) && ReferenceEquals(insetAperture,aperture) &&
                ReferenceEquals(insetBeam,beam) && ReferenceEquals(insetCp,cp) && MlcInset.Source != null) return;
            insetScene = scene; insetAperture = aperture;
            insetBeam = beam; insetCp = cp; MlcInset.Source = null;
            var bytes = ClearPlan.Rendering.BeamEyeViewRenderer.RenderApertureInset(beam,cp);
            using(var stream = new MemoryStream(bytes,false))
            {
                var image = new BitmapImage(); image.BeginInit(); image.CacheOption = BitmapCacheOption.OnLoad;
                image.StreamSource = stream; image.EndInit(); image.Freeze(); MlcInset.Source = image;
            }
        }
        private void DrawScene()
        {
            SceneViewport.Children.Clear();
            ClearRoomReference();
            DrawMlcInset();
            rateScale = null; ModulationLegend.Text = ""; // filled below when the gantry moves during the beam
            HeadOverlay.Children.Clear();
            HeadLegend.Visibility = AxisLegend.Visibility = Visibility.Collapsed;
            // Live bindings can advance before the queued 3D draw. Keep every
            // label inside the scene on the pose rendered in this same pass.
            ScenePoseHeading.Text = model == null ? "" : ClearPlan.Core.Localization.ReviewLanguage.Display(model.PoseText);
            SceneSummary.Text = model == null ? "" : ClearPlan.Core.Localization.ReviewLanguage.Display(model.IllustrationSummary);
            SceneSummary.Foreground = model == null ? Brushes.White : (Brush)new BrushConverter().ConvertFromString(model.IllustrationSummaryColor);
            SceneActiveStatus.Text = model == null || model.SelectedFrame == null ? "—" : ClearPlan.Core.Localization.ReviewLanguage.Display(model.SelectedFrame.StatusText);
            SceneActiveStatus.Foreground = model == null || model.SelectedFrame == null ? Brushes.White : (Brush)new BrushConverter().ConvertFromString(model.SelectedFrame.StatusColor);
            SceneSampling.Text = model == null ? "" : ClearPlan.Core.Localization.ReviewLanguage.Display(model.SamplingText);
            // One position only: field and position are the same, no second result line.
            bool single = model != null && model.BeamFrames.Count == 1;
            SceneActiveLabel.Text = single ? "" : ClearPlan.Core.Localization.ReviewLanguage.Text(" · Aktiv: ");
            if (single)
            {
                SceneActiveStatus.Text = ""; SceneSampling.Text = "";
                if (!model.IsRadialReview && model.SelectedFrame != null) SceneSummary.Text = ClearPlan.Core.Localization.ReviewLanguage.Display(model.SelectedFrame.StatusText);
            }
            SceneSamplingLegend.Visibility = single ? Visibility.Collapsed : Visibility.Visible;
            if (model == null || !model.HasScene) return;
            BodyLegend.Foreground = ImageBrush("body"); CouchLegend.Foreground = ImageBrush("couch"); HeadLegend.Foreground = ImageBrush("gantry-head");
            if (HasHead(model.SelectedPose)) HeadLegend.Visibility = AxisLegend.Visibility = Visibility.Visible;
            if (!ReferenceEquals(cachedScene, model.Scene)) { cachedScene = model.Scene; surfaceMeshes.Clear(); envelopeMeshes.Clear(); closestApproaches.Clear(); framingPoints = null; }
            var pose = model.SelectedPose;
            // Report picture of an arc: the head stands at the start of the field, all checked positions follow as colored contours.
            // In the interface the head stands at the selected position.
            bool arc = HasHead(pose) && model.BeamFrames.Count > 1;
            var bodyFrame = arc && captureRequested ? model.BeamFrames[0] : model.SelectedFrame; var bodyPose = bodyFrame == null ? pose : bodyFrame.Frame.Pose;
            if (arc && model.GhostsVisible) SceneSamplingLegend.Text = ClearPlan.Core.Localization.ReviewLanguage.Text("Konturen: Kopf alle 5°, Farbe = Ergebnis");
            else SceneSamplingLegend.Text = ClearPlan.Core.Localization.ReviewLanguage.Text("5°: Statuspunkte · ISO: projiziert");
            if (arc && captureRequested)
                ScenePoseHeading.Text = string.Format(System.Globalization.CultureInfo.InvariantCulture, ClearPlan.Core.Localization.ReviewLanguage.Label("{0} · kleinster Abstand bei Gantry {1:0.#}° · Tisch {2:0.#}°", "{0} · smallest distance at gantry {1:0.#}° · couch {2:0.#}°"),
                    pose.BeamId, pose.GantryDegrees, pose.PatientSupportAngleDegrees);
            // Conflicting ring/bore identity must never acquire a C-arm schematic.
            bool boreReference = (model.HasSourceModel && model.Scene.SourceModel.Kind == "HalcyonBoreSource") ||
                (model.Scene.Profile != null && model.Scene.Profile.Kind == "RingBore") ||
                (model.Scene.SourceModel == null && model.Scene.Profile == null && DioramaDisplayModel.IsExplicitRingDisplay(model.Scene.NativeMachineId));
            bool cArm = model.RoomView && pose != null && !boreReference &&
                ((model.HasSourceModel && model.Scene.SourceModel.Kind == "TrueBeamHeadSource") ||
                (model.UsesProfileGeometry && model.Scene.Profile.Kind == "CArmSphere"));
            // A nominal ring schematic does not assert a supported transform for
            // the actual captured anatomy; keep the main viewport in its native frame.
            bool showReference = (model.RoomView || boreReference) && pose != null;
            RoomReferenceRoot.Visibility = showReference ? Visibility.Visible : Visibility.Collapsed;
            RoomReferenceUnavailable.Visibility = cArm || boreReference ? Visibility.Collapsed : Visibility.Visible;
            ConfigureOrientationLayout();
            SceneViewport.Margin = IsoOverlay.Margin = HeadOverlay.Margin = new Thickness(0,50,0,42);
            // The line for the bars is filled while drawing; its height is needed for the layout before.
            if (HasHead(pose) && model.GhostsVisible && model.MlcBeam != null) ModulationLegend.Text = RateLegend(ClearPlan.Core.Localization.ReviewLanguage.Label("Dosisrate (geschätzt)", "dose rate (estimated)"), "0000 MU/min");
            IllustrationRoot.UpdateLayout();
            // Wrapped labels remain outside the patient viewport, in the GUI and in the report picture.
            double textScale = captureRequested ? ReportTextScale : 1;
            SceneViewport.Margin = IsoOverlay.Margin = HeadOverlay.Margin = new Thickness(0, Math.Max(50,SceneHeadingPanel.ActualHeight*textScale+24),
                0,Math.Max(42,SceneLegend.ActualHeight*textScale+20));
            IllustrationRoot.UpdateLayout();
            if ((cArm || boreReference) && pose != null)
            {
                var reference = boreReference ? CreateRingReference(pose) : CreateRoomReference(pose);
                RoomReferenceViewport.Tag = boreReference ? "Ring" : "CArm";
                RoomReferenceViewport.Children.Add(new ModelVisual3D { Content = reference });
                // The Diorama stand sits behind ISO at negative room Z: look
                // from positive Z so the head and couch, not its back, are visible.
                var eye = boreReference || DioramaDisplayModel.Available ? new Vector3D(1.1,-0.75,1.4) : new Vector3D(1.1,-0.75,-1.4); eye.Normalize();
                double roomAspect = captureRequested ? 158d/90d : RoomReferenceViewport.ActualWidth / Math.Max(1, RoomReferenceViewport.ActualHeight);
                var bounds = reference.Bounds;
                var center = new Point3D(bounds.X+bounds.SizeX/2,bounds.Y+bounds.SizeY/2,bounds.Z+bounds.SizeZ/2);
                var rightAxis=Vector3D.CrossProduct(-eye,new Vector3D(0,-1,0));rightAxis.Normalize();
                var upAxis=Vector3D.CrossProduct(rightAxis,-eye);upAxis.Normalize();
                double halfWidth=0,halfHeight=0;
                foreach(double x in new[]{bounds.X,bounds.X+bounds.SizeX})foreach(double y in new[]{bounds.Y,bounds.Y+bounds.SizeY})foreach(double z in new[]{bounds.Z,bounds.Z+bounds.SizeZ})
                {var offset=new Point3D(x,y,z)-center;halfWidth=Math.Max(halfWidth,Math.Abs(Vector3D.DotProduct(offset,rightAxis)));halfHeight=Math.Max(halfHeight,Math.Abs(Vector3D.DotProduct(offset,upAxis)));}
                RoomReferenceViewport.Camera = new OrthographicCamera(center+eye*10000, -eye, upAxis, Math.Max(halfWidth,halfHeight*roomAspect)*2.08);
            }
            if (showReference)
            {
                GantryCompass.Source = CreateAngleCompass(pose.GantryDegrees, false);
                RoomCompass.Source = CreateAngleCompass(pose.PatientSupportAngleDegrees, true);
            }
            var origin = pose == null ? new Point3D() : Point(pose.Isocenter);
            var group = new Model3DGroup();
            group.Children.Add(new AmbientLight(Color.FromRgb(140, 140, 140)));
            group.Children.Add(new DirectionalLight(Colors.White, new Vector3D(-1, 1, -2)));
            double radius = 350;
            double lowZ = origin.Z, highZ = origin.Z;
            foreach (var surface in model.Scene.Surfaces)
            {
                if (surface.Mesh == null || surface.Mesh.Vertices == null) continue;
                foreach (var vertex in surface.Mesh.Vertices)
                {
                    radius = Math.Max(radius, (Point(vertex) - origin).Length);
                    lowZ = Math.Min(lowZ, vertex.Z); highZ = Math.Max(highZ, vertex.Z);
                }
                if ((surface.Role == "External" && !model.BodyVisible) || (surface.Role == "Support" && !model.TableVisible)) continue;
                MeshGeometry3D mesh;
                if (!surfaceMeshes.TryGetValue(surface, out mesh))
                {
                    mesh = new MeshGeometry3D { Positions = new Point3DCollection(surface.Mesh.Vertices.Select(Point)),
                        TriangleIndices = new Int32Collection(surface.Mesh.TriangleIndices) };
                    mesh.Freeze(); surfaceMeshes.Add(surface, mesh);
                }
                Add(group, mesh, (Color)ColorConverter.ConvertFromString(ClearPlan.Core.Settings.ImageColors.Hex(surface.Role == "External" ? "body" : "couch")));
            }
            bool ring = (model.DeviceEnvelopeDrawable && model.Scene.Profile.Kind == "RingBore") ||
                (model.SourceEnvelopeDrawable && model.Scene.SourceModel.Kind == "HalcyonBoreSource");
            // A ring housing is stationary: do not stack coincident transparent cylinders
            // or suggest that the bore rotates with the gantry. The angle rows retain all states.
            if (model.GhostsVisible && !ring && !arc)
                DrawTrajectory(group, origin);
            if (model.GhostsVisible)
                if (HasHead(pose)) DrawDoseRateBars(group); else DrawAngularMeterset(group);
            if (model.HullsVisible && !ring)
            {
                var distinct = new List<CollisionPose>();
                foreach (var frame in model.BeamFrames)
                {
                    var ghost = frame.Frame.Pose;
                    if (ReferenceEquals(frame, model.SelectedFrame) || distinct.Any(previous => SameEnvelopePose(previous, ghost)) || SameEnvelopePose(ghost, pose)) continue;
                    distinct.Add(ghost);
                    radius = Math.Max(radius, DrawEnvelope(group, ghost, frame.StatusCode, false, lowZ, highZ) + (Point(ghost.Isocenter) - origin).Length);
                }
            }
            if (model.SelectedFrame != null)
                radius = Math.Max(radius, DrawEnvelope(group, bodyPose, bodyFrame.StatusCode, true, lowZ, highZ));
            Add(group, Box(origin, 70, 3, 3), Colors.White);
            Add(group, Box(origin, 3, 70, 3), Colors.White);
            Add(group, Box(origin, 3, 3, 70), Colors.White);
            var display = model.RoomView ? RoomDisplayTransform(pose) : Transform3D.Identity;
            group.Transform = display;
            SceneViewport.Children.Add(new ModelVisual3D { Content = group });
            // The report picture has no camera controls: it always looks at the front of the head from the free side.
            double yaw = (captureRequested && HasHead(pose) && model.RoomView ? HeadViewYaw(bodyPose) : model.Yaw) * Math.PI / 180, tilt = model.Elevation * Math.PI / 180;
            var outward = new Vector3D(Math.Sin(yaw)*Math.Cos(tilt), -Math.Sin(tilt), Math.Cos(yaw)*Math.Cos(tilt));
            var right = Vector3D.CrossProduct(-outward, new Vector3D(0,-1,0)); right.Normalize();
            var up = Vector3D.CrossProduct(right, -outward); up.Normalize();
            var framingOrigin = model.BeamFrames.Count == 0 ? origin : Point(model.BeamFrames[0].Frame.Pose.Isocenter);
            double minX=0, maxX=0, minY=0, maxY=0;
            var fitPoints = GetFramingPoints(lowZ, highZ);
            foreach (var point in fitPoints)
            {
                    var relative = point - framingOrigin;
                    // Camera focus only: distant support extensions still render
                    // and all captured surfaces remain in the geometric calculation.
                    if (relative.Length > 1000) continue;
                    double x=Vector3D.DotProduct(relative,right), y=Vector3D.DotProduct(relative,up);
                    minX=Math.Min(minX,x); maxX=Math.Max(maxX,x); minY=Math.Min(minY,y); maxY=Math.Max(maxY,y);
            }
            double aspect = Math.Max(0.1, SceneViewport.ActualWidth / Math.Max(1, SceneViewport.ActualHeight));
            double centerX=(minX+maxX)/2, centerY=(minY+maxY)/2;
            double span = Math.Max(300, Math.Max(maxX-minX,(maxY-minY)*aspect))*1.06/model.Zoom;
            var target = framingOrigin + right*centerX + up*centerY;
            double framingRadius = Math.Max(350, fitPoints.Select(p=>(p-framingOrigin).Length).DefaultIfEmpty(350).Max());
            double distance = framingRadius*3+2000;
            SceneViewport.Camera = new OrthographicCamera(target + outward*distance, -outward, up, span)
                { NearPlaneDistance=1, FarPlaneDistance=distance+framingRadius*5 };
            DrawHeadOverlay(pose, bodyPose, display, world => {
                var offset = world-framingOrigin;
                return new Point(SceneViewport.ActualWidth/2+(Vector3D.DotProduct(offset,right)-centerX)/span*SceneViewport.ActualWidth,
                    SceneViewport.ActualHeight/2+(centerY-Vector3D.DotProduct(offset,up))/(span/aspect)*SceneViewport.ActualHeight); });
            var isoOffset = origin-framingOrigin;
            IsoMarker.RenderTransform = new TranslateTransform((Vector3D.DotProduct(isoOffset,right)-centerX)/span*SceneViewport.ActualWidth,
                (centerY-Vector3D.DotProduct(isoOffset,up))/(span/aspect)*SceneViewport.ActualHeight);
            // Playback changes geometry/material state only, not PNG compression on each tick.
            if (!model.IncludeInReport || !captureRequested || model.IsPlaying) return;
            IllustrationRoot.UpdateLayout();
            // Report-only views retain the horizontal strip and full-width
            // main viewport; the GUI's right rail never changes this capture fit.
            orientationPng = RoomReferenceRoot.Visibility == Visibility.Visible ? CapturePng(RoomReferenceRoot) : null;
            var visibility = RoomReferenceRoot.Visibility;
            try
            {
                RoomReferenceRoot.Visibility = Visibility.Hidden;
                IllustrationRoot.UpdateLayout();
                model.StoreIllustration(CapturePng(IllustrationRoot));
            }
            finally { RoomReferenceRoot.Visibility = visibility; }
        }
        /// <summary>Names the gantry head and marks beam axis and smallest distance. Drawn over the scene, so that nothing hides them.</summary>
        private void DrawHeadOverlay(CollisionPose pose, CollisionPose bodyPose, Transform3D display, Func<Point3D, Point> project)
        {
            if (!HasHead(pose)) return;
            double width = SceneViewport.ActualWidth, height = SceneViewport.ActualHeight; if (width < 2 || height < 2) return;
            bool sphere = model.DeviceEnvelopeDrawable;
            var iso = Point(pose.Isocenter); var axis = Point(bodyPose.Source) - iso; if (axis.Length < 1e-6) return; axis.Normalize();
            double front, center;
            if (sphere) { center = model.Scene.Profile.HeadCenterFromIsoMm; front = center - model.Scene.Profile.HeadRadiusMm; }
            else
            {
                var outline = GantryHeadGeometry.Outline(model.Scene.SourceModel); if (outline.Count == 0) return;
                front = outline[0][0]; center = (front + outline.Last()[0]) / 2;
            }
            double font = captureRequested ? 24 : 13, line = captureRequested ? 3 : 1.8;
            Func<Point3D, Point> at = p => project(display.Transform(p));
            if (model.GhostsVisible && model.BeamFrames.Count > 1) DrawContours(at, captureRequested ? 2 : 1.2);
            Point isoPoint = at(iso), frontPoint = at(iso + axis * front), centerPoint = at(iso + axis * center);
            HeadOverlay.Children.Add(new System.Windows.Shapes.Line { Tag = "axis", X1 = isoPoint.X, Y1 = isoPoint.Y, X2 = frontPoint.X, Y2 = frontPoint.Y,
                Stroke = AxisLegend.Foreground, StrokeThickness = line * 0.8, StrokeDashArray = new DoubleCollection { 4, 3 } });
            DrawDistance(pose, sphere, at, isoPoint, frontPoint, font, line, width, height);
            // The names give way to the distance: first the center of the head, then places around it.
            var outward = centerPoint - isoPoint; if (outward.Length < 1e-6) outward = new Vector(0, -1); outward.Normalize(); var beside = new Vector(-outward.Y, outward.X);
            var places = new List<Point> { centerPoint };
            foreach (double k in new[] { 2.5, 4, 6, 8 }) foreach (var v in new[] { outward, beside, -beside, outward + beside, outward - beside }) places.Add(centerPoint + v * font * k);
            PlaceFree(ClearPlan.Core.Localization.ReviewLanguage.Text("Gantry-Kopf") + (captureRequested && model.BeamFrames.Count > 1 ? " · Start " + bodyPose.GantryDegrees.ToString("0.#", System.Globalization.CultureInfo.InvariantCulture) + "°" : ""), Brushes.White, font, places, width, height);
            DrawRateScale(at, font, width, height);
        }
        /// <summary>Front contour of the head at every checked position in the color of its result. Drawn over the scene, so that each contour stays complete.</summary>
        private void DrawContours(Func<Point3D, Point> at, double thickness)
        {
            foreach (var frame in model.BeamFrames.OrderBy(f => ResultRank(f.StatusCode)))
            {
                double front, size;
                if (!HeadContour(out front, out size)) return;
                var shape = new System.Windows.Shapes.Polygon { Tag = "contour", Stroke = new SolidColorBrush(ResultColor(frame.StatusCode)), StrokeLineJoin = PenLineJoin.Round,
                    StrokeThickness = thickness * (ReferenceEquals(frame, model.SelectedFrame) ? 2 : 1), Opacity = ReferenceEquals(frame, model.SelectedFrame) ? 1 : ResultRank(frame.StatusCode) == 0 ? 0.55 : 0.9 };
                foreach (var point in ContourPoints(frame.Frame.Pose, front, size)) shape.Points.Add(at(point));
                HeadOverlay.Children.Add(shape);
            }
        }
        private static int ResultRank(string status) { return CollisionSweepFrameViewModel.IsClear(status) ? 0 : status == "hit" || status == "model-hit" ? 2 : 1; }
        private static Color ResultColor(string status) { int rank = ResultRank(status); return rank == 0 ? Color.FromRgb(70, 190, 115) : rank == 2 ? Color.FromRgb(242, 95, 86) : Color.FromRgb(242, 196, 92); }
        private bool HeadContour(out double front, out double size)
        {
            front = size = 0;
            if (model.DeviceEnvelopeDrawable) { front = model.Scene.Profile.HeadCenterFromIsoMm; size = model.Scene.Profile.HeadRadiusMm; return true; }
            var widest = model.Scene.SourceModel.HeadObstacles.Where(o => o != null).OrderByDescending(o => o.RadiusMm).ThenBy(o => o.FrontFaceFromIsoMm).FirstOrDefault(); if (widest == null) return false;
            front = widest.FrontFaceFromIsoMm; size = Math.Min(widest.RadiusMm, Math.Sqrt(Math.Max(0, HeadReach() * HeadReach() - front * front))); return size > 0;
        }
        private static IEnumerable<Point3D> ContourPoints(CollisionPose pose, double front, double size)
        {
            var iso = Point(pose.Isocenter); var axis = Point(pose.Source) - iso; if (axis.Length < 1e-6) yield break; axis.Normalize();
            var u = Vector3D.CrossProduct(axis, Math.Abs(axis.Z) < 0.9 ? new Vector3D(0, 0, 1) : new Vector3D(0, 1, 0)); u.Normalize(); var v = Vector3D.CrossProduct(axis, u);
            for (int i = 0; i < 60; i++) { double a = i * Math.PI / 30; yield return iso + axis * front + (u * Math.Cos(a) + v * Math.Sin(a)) * size; }
        }
        private void DrawDistance(CollisionPose pose, bool sphere, Func<Point3D, Point> at, Point isoPoint, Point frontPoint, double font, double line, double width, double height)
        {
            var frame = model.SelectedFrame; double? minimum = frame == null || frame.Frame.RadialReview != null ? null : frame.MinimumDisplayedDistance;
            if (!minimum.HasValue || minimum.Value <= 0) return;
            ClosestApproach closest;
            if (!closestApproaches.TryGetValue(pose, out closest))
                closestApproaches.Add(pose, closest = GantryHeadGeometry.Closest(model.Scene, pose, sphere));
            if (closest == null || (closest.Role == "External" ? !model.BodyVisible : !model.TableVisible)) return;
            Point from = at(Point(closest.Surface)), to = at(Point(closest.Head));
            HeadOverlay.Children.Add(new System.Windows.Shapes.Line { Tag = "distance", X1 = from.X, Y1 = from.Y, X2 = to.X, Y2 = to.Y, Stroke = Brushes.White, StrokeThickness = line });
            foreach (var end in new[] { from, to })
            {
                var dot = new System.Windows.Shapes.Ellipse { Width = line * 3.4, Height = line * 3.4, Fill = Brushes.White };
                Canvas.SetLeft(dot, end.X - dot.Width / 2); Canvas.SetTop(dot, end.Y - dot.Height / 2); HeadOverlay.Children.Add(dot);
            }
            // The value stands beside the line, on the side away from the beam axis.
            var middle = new Point((from.X + to.X) / 2, (from.Y + to.Y) / 2); var direction = to - from;
            var side = direction.Length < 1e-6 ? new Vector(1, 0) : new Vector(-direction.Y, direction.X) / direction.Length;
            var away = middle - new Point((isoPoint.X + frontPoint.X) / 2, (isoPoint.Y + frontPoint.Y) / 2);
            if (away * side < 0) side = -side;
            PlaceLabel(minimum.Value.ToString("0.0", System.Globalization.CultureInfo.InvariantCulture) + " mm", Brushes.White, font, middle, side, width, height);
        }
        /// <summary>Camera angle from the foot end towards the gantry, on the side opposite to the head.</summary>
        private static double HeadViewYaw(CollisionPose pose)
        {
            var room = RoomDisplayTransform(pose); double side = room.Transform(Point(pose.Source)).X - pose.Isocenter.X;
            return side > 1e-6 ? -155 : 155;
        }
        private double HeadReach()
        { return model.DeviceEnvelopeDrawable ? model.Scene.Profile.HeadCenterFromIsoMm + model.Scene.Profile.HeadRadiusMm : model.Scene.SourceModel.ReachRadiusMm; }
        private static Brush ImageBrush(string key) { return (Brush)new BrushConverter().ConvertFromString(ClearPlan.Core.Settings.ImageColors.Hex(key)); }
        private bool HasHead(CollisionPose pose)
        {
            return model != null && pose != null && ((model.DeviceEnvelopeDrawable && model.Scene.Profile.Kind == "CArmSphere") ||
                (model.SourceEnvelopeDrawable && model.Scene.SourceModel.Kind == "TrueBeamHeadSource"));
        }
        /// <summary>Uses the first place where the label covers neither another label nor an end of the distance line.</summary>
        private void PlaceFree(string text, Brush color, double font, IList<Point> places, double width, double height)
        {
            var taken = HeadOverlay.Children.OfType<Border>().Select(b => new Rect(Canvas.GetLeft(b), Canvas.GetTop(b), b.DesiredSize.Width, b.DesiredSize.Height)).ToList();
            taken.AddRange(HeadOverlay.Children.OfType<System.Windows.Shapes.Ellipse>().Select(e => new Rect(Canvas.GetLeft(e), Canvas.GetTop(e), e.Width, e.Height)));
            foreach (var place in places)
            {
                PlaceLabel(text, color, font, place, new Vector(0, 0), width, height);
                var label = (Border)HeadOverlay.Children[HeadOverlay.Children.Count - 1];
                var box = new Rect(Canvas.GetLeft(label), Canvas.GetTop(label), label.DesiredSize.Width, label.DesiredSize.Height); box.Inflate(2, 2);
                if (!taken.Any(box.IntersectsWith)) return;
                HeadOverlay.Children.Remove(label);
            }
            PlaceLabel(text, color, font, places[0], new Vector(0, 0), width, height);
        }
        private void PlaceLabel(string text, Brush color, double font, Point anchor, Vector side, double width, double height)
        {
            var label = new Border { Background = new SolidColorBrush(Color.FromArgb(215, 23, 33, 43)), CornerRadius = new CornerRadius(3), Padding = new Thickness(font * 0.35, font * 0.1, font * 0.35, font * 0.15),
                Child = new TextBlock { Text = text, Foreground = color, FontSize = font, FontWeight = FontWeights.SemiBold } };
            label.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity)); var size = label.DesiredSize;
            double x = anchor.X - size.Width / 2 + side.X * (size.Width / 2 + font * 0.6), y = anchor.Y - size.Height / 2 + side.Y * (size.Height / 2 + font * 0.6);
            Canvas.SetLeft(label, Math.Max(0, Math.Min(width - size.Width, x))); Canvas.SetTop(label, Math.Max(0, Math.Min(height - size.Height, y)));
            HeadOverlay.Children.Add(label);
        }
        private void ConfigureOrientationLayout()
        {
            RoomReferenceColumn.Width = new GridLength(!captureRequested && RoomReferenceRoot.Visibility == Visibility.Visible
                ? Math.Max(124,Math.Min(156,IllustrationRoot.ActualWidth*0.22)) : 0);
            if (!captureRequested || reportOrientationLayout) return;
            reportOrientationLayout = true;
            SceneHeadingPanel.LayoutTransform = SceneLegend.LayoutTransform = new ScaleTransform(ReportTextScale, ReportTextScale);
            Grid.SetColumn(RoomReferenceRoot,0); Grid.SetColumnSpan(RoomReferenceRoot,2);
            RoomReferenceRoot.Width=380; RoomReferenceRoot.Height=132;
            RoomReferenceRoot.HorizontalAlignment=HorizontalAlignment.Center; RoomReferenceRoot.VerticalAlignment=VerticalAlignment.Bottom;
            RoomReferenceRoot.Margin=new Thickness(0,0,0,45);
            Grid.SetColumnSpan(SceneHeadingPanel,2); Grid.SetColumnSpan(SceneLegend,2);
            ScenePoseHeading.TextWrapping=TextWrapping.NoWrap;
            ((TextBlock)SceneHeadingPanel.Children[1]).TextWrapping=TextWrapping.NoWrap;
            OrientationLayout.RowDefinitions.Clear();
            OrientationLayout.RowDefinitions.Add(new RowDefinition {Height=GridLength.Auto});
            OrientationLayout.RowDefinitions.Add(new RowDefinition {Height=new GridLength(1,GridUnitType.Star)});
            OrientationLayout.RowDefinitions.Add(new RowDefinition {Height=GridLength.Auto});
            OrientationLayout.ColumnDefinitions.Clear();
            foreach(double width in new[]{158d,104d,104d}) OrientationLayout.ColumnDefinitions.Add(new ColumnDefinition {Width=new GridLength(width)});
            Grid.SetColumnSpan(OrientationTitle,3); Grid.SetColumnSpan(OrientationFooter,3);
            Grid.SetRow(GantryCompass,1); Grid.SetColumn(GantryCompass,1);
            Grid.SetRow(RoomCompass,1); Grid.SetColumn(RoomCompass,2);
            Grid.SetRow(OrientationFooter,2);
            OrientationTitle.Text=ClearPlan.Core.Localization.ReviewLanguage.Text("Raumorientierung · Schema");
            OrientationFooter.Text=ClearPlan.Core.Localization.ReviewLanguage.Text("Nominal · 0° gestrichelt · kein Kollisionsmodell");
        }
        private static byte[] CapturePng(FrameworkElement element)
        {
            int width = (int)Math.Ceiling(element.ActualWidth), height = (int)Math.Ceiling(element.ActualHeight);
            if (width < 2 || height < 2) return null;
            double scale = Math.Min(2, Math.Sqrt(4000000.0 / ((double)width * height)));
            var bitmap = new RenderTargetBitmap((int)Math.Ceiling(width * scale), (int)Math.Ceiling(height * scale), 96 * scale, 96 * scale, PixelFormats.Pbgra32);
            // Render in the element's local coordinates, excluding its parent offset.
            var visual = new DrawingVisual();
            using (var dc = visual.RenderOpen())
                dc.DrawRectangle(new VisualBrush(element) { Stretch = Stretch.Fill }, null, new Rect(0,0,width,height));
            bitmap.Render(visual);
            var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(bitmap));
            using (var stream = new MemoryStream()) { encoder.Save(stream); return stream.ToArray(); }
        }
        private void ClearRoomReference()
        {
            RoomReferenceViewport.Children.Clear(); RoomReferenceViewport.Tag=null; RoomCompass.Source=null; GantryCompass.Source=null; orientationPng=null;
            RoomReferenceRoot.Visibility=Visibility.Collapsed; RoomReferenceColumn.Width=new GridLength(0);
        }
        private static bool SameEnvelopePose(CollisionPose a, CollisionPose b)
        {
            return a != null && b != null && Math.Abs(Math.IEEERemainder(a.GantryDegrees - b.GantryDegrees, 360)) < 1e-6 &&
                (Point(a.Isocenter) - Point(b.Isocenter)).Length < 1e-6 &&
                (Point(a.Source) - Point(b.Source)).Length < 1e-6;
        }
        private IList<Point3D> GetFramingPoints(double lowZ, double highZ)
        {
            // Manual review/report: fit the selected pose, not empty space for
            // every other gantry angle. Playback: one stable field-wide camera.
            // These points are display-only and never enter distance checks.
            if (framingPoints != null && framingBeam == model.SelectedBeamId && framingBody == model.BodyVisible &&
                framingTable == model.TableVisible && framingEnvelope == model.EnvelopeVisible && framingRoom == model.RoomView && framingGhosts == model.GhostsVisible &&
                framingPlayback == model.IsPlaying && (model.IsPlaying || ReferenceEquals(framingPose,model.SelectedPose)))
                return framingPoints;
            framingPoints = new List<Point3D>(); framingBeam = model.SelectedBeamId;
            framingBody = model.BodyVisible; framingTable = model.TableVisible;
            framingEnvelope = model.EnvelopeVisible; framingRoom = model.RoomView;
            framingGhosts = model.GhostsVisible;
            framingPlayback=model.IsPlaying; framingPose=model.SelectedPose;
            var bodyTransforms = new HashSet<string>();
            if (model.BeamFrames.Count == 0)
                foreach (var surface in surfaceMeshes)
                {
                    if ((surface.Key.Role == "External" && !model.BodyVisible) || (surface.Key.Role == "Support" && !model.TableVisible)) continue;
                    framingPoints.AddRange(surface.Value.Positions);
                }
            var fittedFrames = model.IsPlaying ? (IEnumerable<CollisionSweepFrameViewModel>)model.BeamFrames : model.SelectedFrame == null ? new CollisionSweepFrameViewModel[0] : new[] { model.SelectedFrame };
            foreach (var frame in fittedFrames)
            {
                var pose = frame.Frame.Pose;
                var transform = model.RoomView ? RoomDisplayTransform(pose) : Transform3D.Identity;
                string transformKey = transform.Value.ToString(System.Globalization.CultureInfo.InvariantCulture);
                if (bodyTransforms.Add(transformKey))
                    foreach (var surface in surfaceMeshes)
                    {
                        if ((surface.Key.Role == "External" && !model.BodyVisible) || (surface.Key.Role == "Support" && !model.TableVisible)) continue;
                        framingPoints.AddRange(surface.Value.Positions.Select(p=>transform.Transform(p)));
                    }
                var envelope = new Model3DGroup();
                DrawEnvelope(envelope, pose, frame.StatusCode, true, lowZ, highZ);
                foreach (var geometry in envelope.Children.OfType<GeometryModel3D>())
                    framingPoints.AddRange(((MeshGeometry3D)geometry.Geometry).Positions.Select(p=>transform.Transform(p)));
                framingPoints.Add(Point(pose.Isocenter));
            }
            // All contours of an arc stay inside the picture; the head at the start as well.
            double contourFront, contourSize;
            if (model.BeamFrames.Count > 1 && HasHead(model.SelectedPose) && model.GhostsVisible && HeadContour(out contourFront, out contourSize))
            {
                foreach (var frame in model.BeamFrames) { var transform = model.RoomView ? RoomDisplayTransform(frame.Frame.Pose) : Transform3D.Identity; framingPoints.AddRange(ContourPoints(frame.Frame.Pose, contourFront, contourSize).Select(p => transform.Transform(p))); }
                if (captureRequested)
                {
                    var start = model.BeamFrames[0]; var transform = model.RoomView ? RoomDisplayTransform(start.Frame.Pose) : Transform3D.Identity; var head = new Model3DGroup(); DrawEnvelope(head, start.Frame.Pose, start.StatusCode, true, lowZ, highZ);
                    foreach (var geometry in head.Children.OfType<GeometryModel3D>()) framingPoints.AddRange(((MeshGeometry3D)geometry.Geometry).Positions.Select(p => transform.Transform(p)));
                }
            }
            if(model.GhostsVisible && model.MlcBeam!=null)
                foreach(var pose in model.Scene.Poses.Where(p=>p.BeamId==model.SelectedBeamId))
                {
                    var direction=Point(pose.Source)-Point(pose.Isocenter);if(direction.Length<1e-6)continue;direction.Normalize();
                    bool bars=HasHead(model.SelectedPose);double trackRadius=DisplayTrackRadius();
                    var transform=model.RoomView?RoomDisplayTransform(pose):Transform3D.Identity;
                    framingPoints.Add(transform.Transform(Point(pose.Isocenter)+direction*(bars?RateBarStart()+RateBarHeightMm+20:trackRadius*1.23)));
                }
            return framingPoints;
        }
        private static Transform3D RoomDisplayTransform(CollisionPose pose)
        {
            if (pose == null) return Transform3D.Identity;
            // Display-only rigid frame change. Apply it ONCE to the body, support,
            // native source and model together; native distance inputs are untouched.
            return new RotateTransform3D(new AxisAngleRotation3D(new Vector3D(0,1,0), -pose.PatientSupportAngleDegrees), Point(pose.Isocenter));
        }
        // Display-only room reference, deliberately separate from the patient close-up.
        // The fixed stand and axis never rotate with the couch. Schematic parts
        // are never added to CollisionScene.Surfaces or used for distance checks.
        private static Model3DGroup CreateRoomReference(CollisionPose pose)
        {
            var group = new Model3DGroup();
            group.Children.Add(new AmbientLight(Color.FromRgb(175,175,175)));
            group.Children.Add(new DirectionalLight(Colors.White, new Vector3D(-1,-1,-2)));
            var diorama = DioramaDisplayModel.Create(pose.GantryDegrees);
            if (diorama != null) group.Children.Add(diorama);
            else
            {
            Add(group, Box(new Point3D(0,20,1090), 700,1500,180), Color.FromRgb(96,112,129));
            Add(group, Box(new Point3D(0,810,970), 950,70,650), Color.FromRgb(80,95,112));
            Add(group, Segment(new Point3D(0,0,-200), new Point3D(0,0,920), 10), Color.FromRgb(186,204,216));
            var iso = Point(pose.Isocenter);
            var direction = RoomDisplayTransform(pose).Transform(Point(pose.Source)) - iso;
            double sad=direction.Length;
            if (sad > 1e-6) direction.Normalize();
            var head = new Point3D() + direction*sad;
            var rear = head + new Vector3D(0,0,930);
            var rotor = new Model3DGroup();
            for(int a=10;a<360;a+=20) { double t=a*Math.PI/180, end=(a+10)*Math.PI/180;
                Add(rotor,Segment(new Point3D(Math.Sin(t)*sad,-Math.Cos(t)*sad,0),new Point3D(Math.Sin(end)*sad,-Math.Cos(end)*sad,0),5),Color.FromArgb(180,125,184,222)); }
            Add(rotor, Bar(new Point3D(0,0,930), rear, 360, 150), Color.FromRgb(180,197,210));
            group.Children.Add(rotor);
            Add(group, Bar(rear,head,380,150), Color.FromRgb(169,188,202));
            Add(group, Bar(head-direction*160,head+direction*110,290,300), Color.FromRgb(218,230,238));
            Add(group, Segment(new Point3D(),head,3), Color.FromArgb(170,238,215,148));
            }
            group.Children.Add(CreatePatientAxis(pose, diorama != null));
            Add(group, Marker(new Point3D(),25), Colors.White);
            return group;
        }
        private static Model3DGroup CreatePatientAxis(CollisionPose pose, bool headTowardsNegativeZ)
        {
            var patientAxis = new Model3DGroup();
            Add(patientAxis, Box(new Point3D(0,150,-340),380,65,1650), Color.FromRgb(66,150,147));
            Add(patientAxis, Box(new Point3D(0,480,-880),270,600,280), Color.FromRgb(66,150,147));
            var torso = Sphere(new Point3D(),1);
            for(int i=0;i<torso.Positions.Count;i++) { var p=torso.Positions[i]; torso.Positions[i]=new Point3D(p.X*130,p.Y*95+25,p.Z*330-110); }
            Add(patientAxis, torso, Color.FromRgb(130,215,200));
            Add(patientAxis, Sphere(new Point3D(0,18,320),90), Color.FromRgb(174,238,221));
            Add(patientAxis, Bar(new Point3D(-65,50,-420),new Point3D(-65,65,-1010),70,90), Color.FromRgb(130,215,200));
            Add(patientAxis, Bar(new Point3D(65,50,-420),new Point3D(65,65,-1010),70,90), Color.FromRgb(130,215,200));
            // HFS orientation reference: head points toward the machine stand.
            // The imported Diorama stand is at -Z; the legacy schematic is at +Z.
            patientAxis.Transform = new RotateTransform3D(new AxisAngleRotation3D(new Vector3D(0,1,0),
                (headTowardsNegativeZ ? 180 : 0)-pose.PatientSupportAngleDegrees));
            return patientAxis;
        }
        private static Model3DGroup CreateRingReference(CollisionPose pose)
        {
            var group=new Model3DGroup();
            group.Children.Add(new AmbientLight(Color.FromRgb(175,175,175)));
            group.Children.Add(new DirectionalLight(Colors.White,new Vector3D(-1,-1,2)));
            // Illustrative cutaway housing, NOT commissioned bore dimensions.
            // Draw the opaque patient/couch before the transparent housing.
            group.Children.Add(CreatePatientAxis(pose,true));
            double angle=pose.GantryDegrees*Math.PI/180;
            var head=new Point3D(Math.Sin(angle)*600,-Math.Cos(angle)*600,0);
            Add(group,Box(head,150,150,180),Color.FromRgb(110,205,255));
            Add(group,Segment(new Point3D(),head,3),Color.FromArgb(150,110,205,255));
            var housing=new MeshGeometry3D();const int slices=64;
            // Two concentric rings at each end, with visible inner passage.
            foreach(double z in new[]{-280d,280d})foreach(double radius in new[]{510d,740d})
                for(int i=0;i<slices;i++){double a=i*2*Math.PI/slices;housing.Positions.Add(new Point3D(Math.Sin(a)*radius,-Math.Cos(a)*radius,z));}
            for(int i=0;i<slices;i++)
            {int j=(i+1)%slices;Quad(housing,i,j,slices+j,slices+i);Quad(housing,2*slices+i,3*slices+i,3*slices+j,2*slices+j);
                Quad(housing,i,2*slices+i,2*slices+j,j);Quad(housing,slices+i,slices+j,3*slices+j,3*slices+i);}
            Add(group,housing,Color.FromArgb(45,196,218,237));
            Add(group,BoreOutline(new Point3D(),510,280),Color.FromArgb(115,110,205,255));
            Add(group,Marker(new Point3D(),25),Colors.White);
            return group;
        }
        private static MeshGeometry3D Bar(Point3D a, Point3D b, double width, double height)
        {
            var axis=b-a; if(axis.Length<1e-6)return new MeshGeometry3D(); axis.Normalize();
            var u=Vector3D.CrossProduct(axis, Math.Abs(axis.Y)<0.9 ? new Vector3D(0,1,0) : new Vector3D(0,0,1)); u.Normalize();
            var v=Vector3D.CrossProduct(axis,u); var mesh=new MeshGeometry3D();
            foreach(var end in new[]{a,b}) foreach(var sign in new[]{new[]{-1,-1},new[]{1,-1},new[]{1,1},new[]{-1,1}})
                mesh.Positions.Add(end+u*(sign[0]*width/2)+v*(sign[1]*height/2));
            Quad(mesh,0,1,2,3); Quad(mesh,4,7,6,5);
            for(int i=0;i<4;i++) Quad(mesh,i,(i+1)%4,(i+1)%4+4,i+4);
            return mesh;
        }
        private static ImageSource CreateAngleCompass(double degrees, bool couch)
        {
            var drawing=new DrawingGroup();
            using(var dc=drawing.Open())
            {
                var center=new Point(52,53); var muted=new SolidColorBrush(Color.FromRgb(191,207,217));
                var accent=new SolidColorBrush(couch ? Color.FromRgb(130,215,200) : Color.FromRgb(218,230,238));
                dc.DrawRectangle(Brushes.Transparent,null,new Rect(0,0,104,98));
                bool finite=!double.IsNaN(degrees) && !double.IsInfinity(degrees);
                var title=new FormattedText((couch ? "Couch " : "Gantry ")+(finite ? degrees.ToString("0.#",System.Globalization.CultureInfo.InvariantCulture)+"°" : "—"),
                    System.Globalization.CultureInfo.InvariantCulture,FlowDirection.LeftToRight,new Typeface("Segoe UI"),11,Brushes.White,1);
                dc.DrawText(title,new Point((104-title.Width)/2,0));
                dc.DrawEllipse(null,new Pen(muted,1),center,28,28);
                dc.DrawLine(new Pen(muted,1){DashStyle=DashStyles.Dash},new Point(52,20),new Point(52,85));
                dc.DrawLine(new Pen(muted,1),new Point(21,53),new Point(25,53));
                dc.DrawLine(new Pen(muted,1),new Point(79,53),new Point(83,53));
                var zero=new FormattedText("0°",System.Globalization.CultureInfo.InvariantCulture,FlowDirection.LeftToRight,new Typeface("Segoe UI"),9,muted,1);
                dc.DrawText(zero,new Point(84,16));
                if (finite)
                {
                    dc.PushTransform(new RotateTransform(couch ? -degrees : degrees,52,53));
                    if (couch)
                    {
                        dc.DrawRoundedRectangle(accent,null,new Rect(46,34,12,44),2,2);
                        dc.DrawEllipse(Brushes.White,null,new Point(52,37),3,3);
                    }
                    else
                    {
                        dc.DrawLine(new Pen(accent,1.5),center,new Point(52,25));
                        dc.DrawRectangle(accent,null,new Rect(45,22,14,10));
                    }
                    dc.Pop();
                }
                dc.DrawEllipse(Brushes.White,null,center,2.3,2.3);
                var caption=new FormattedText(ClearPlan.Core.Localization.ReviewLanguage.Text(couch ? "Draufsicht" : "Frontansicht"),System.Globalization.CultureInfo.InvariantCulture,
                    FlowDirection.LeftToRight,new Typeface("Segoe UI"),10,muted,1);
                dc.DrawText(caption,new Point((104-caption.Width)/2,85));
            }
            drawing.Freeze(); return new DrawingImage(drawing);
        }
        private void DrawTrajectory(Model3DGroup group, Point3D origin)
        {
            Point3D? previous = null;
            foreach (var frame in model.BeamFrames)
            {
                var direction=Point(frame.Frame.Pose.Source)-Point(frame.Frame.Pose.Isocenter);
                if (direction.Length < 1e-6) continue;
                direction.Normalize();
                double depth;
                if (model.SourceEnvelopeDrawable && model.Scene.SourceModel.Kind == "TrueBeamHeadSource")
                    depth = model.Scene.SourceModel.HeadObstacles.Min(o=>o.FrontFaceFromIsoMm);
                else if (model.DeviceEnvelopeDrawable && model.Scene.Profile.Kind == "CArmSphere")
                    depth = model.Scene.Profile.HeadCenterFromIsoMm-model.Scene.Profile.HeadRadiusMm;
                else continue; // no inferred device dimensions when no model is drawable
                var marker=Point(frame.Frame.Pose.Isocenter)+direction*depth;
                var color=frame.StatusCode == "body-clear" ? Color.FromRgb(183,231,195) : CollisionSweepFrameViewModel.IsFullyClear(frame.StatusCode) ? Color.FromRgb(105,211,145)
                    : frame.StatusCode == "hit" || frame.StatusCode == "model-hit" ? Color.FromRgb(255,123,114) : Color.FromRgb(242,196,92);
                if (previous.HasValue) Add(group, Segment(previous.Value,marker,1.8), Color.FromArgb(150,180,195,205));
                Add(group, Marker(marker,ReferenceEquals(frame,model.SelectedFrame) ? 12 : 7),color);
                if (ReferenceEquals(frame,model.SelectedFrame) && !HasHead(frame.Frame.Pose)) Add(group,Segment(origin,marker,1.3),Color.FromArgb(180,190,216,225));
                previous=marker;
            }
        }
        private static MeshGeometry3D Marker(Point3D center, double size)
        {
            var mesh=new MeshGeometry3D();
            foreach(var axis in new[] {new Vector3D(size,0,0),new Vector3D(0,size,0),new Vector3D(0,0,size)})
            { mesh.Positions.Add(center+axis); mesh.Positions.Add(center-axis); }
            foreach(int x in new[]{0,1}) foreach(int y in new[]{2,3}) foreach(int z in new[]{4,5})
            {mesh.TriangleIndices.Add(x);mesh.TriangleIndices.Add(y);mesh.TriangleIndices.Add(z);}
            return mesh;
        }
        private static MeshGeometry3D Segment(Point3D a,Point3D b,double radius)
        {
            var mesh=new MeshGeometry3D(); var axis=b-a; if(axis.Length<1e-6)return mesh; axis.Normalize();
            var u=Vector3D.CrossProduct(axis,Math.Abs(axis.Z)<0.9?new Vector3D(0,0,1):new Vector3D(0,1,0)); u.Normalize();
            var v=Vector3D.CrossProduct(axis,u);
            foreach(var point in new[]{a,b}) for(int i=0;i<8;i++)
            {double angle=i*Math.PI/4;mesh.Positions.Add(point+(u*Math.Cos(angle)+v*Math.Sin(angle))*radius);}
            for(int i=0;i<8;i++)Quad(mesh,i,(i+1)%8,(i+1)%8+8,i+8);
            return mesh;
        }
        private double DrawEnvelope(Model3DGroup group, CollisionPose pose, string status, bool active, double lowZ, double highZ)
        {
            if (pose == null || (!model.DeviceEnvelopeDrawable && !model.SourceEnvelopeDrawable)) return 0;
            var origin = Point(pose.Isocenter);
            var profile = model.Scene.Profile;
            double radius = 0;
            if (model.DeviceEnvelopeDrawable)
                radius = profile.Kind == "CArmSphere" ? profile.HeadCenterFromIsoMm + profile.HeadRadiusMm :
                    Math.Sqrt(profile.BoreRadiusMm * profile.BoreRadiusMm + profile.BoreHalfLengthMm * profile.BoreHalfLengthMm);
            else if (model.Scene.SourceModel.Kind == "TrueBeamHeadSource") radius = model.Scene.SourceModel.ReachRadiusMm;
            else radius = Math.Sqrt(Math.Pow(Math.Max(100, (highZ - lowZ) / 2 + 50), 2) + Math.Pow(model.Scene.SourceModel.BoreLimitRadiusMm, 2)) + Math.Abs((lowZ + highZ) / 2 - origin.Z);
            List<MeshGeometry3D> meshes;
            if (!envelopeMeshes.TryGetValue(pose, out meshes))
            {
                meshes = new List<MeshGeometry3D>();
                var direction = Point(pose.Source) - origin;
                if (direction.Length < 1e-6) return radius;
                direction.Normalize();
                if (model.DeviceEnvelopeDrawable)
                {
                    if (profile.Kind == "CArmSphere") meshes.Add(Sphere(origin + direction * profile.HeadCenterFromIsoMm, profile.HeadRadiusMm));
                    else { meshes.Add(Bore(origin, profile.BoreRadiusMm, profile.BoreHalfLengthMm));
                        meshes.Add(BoreOutline(origin, profile.BoreRadiusMm, profile.BoreHalfLengthMm)); }
                }
                else
                {
                    var source = model.Scene.SourceModel;
                    if (source.Kind == "TrueBeamHeadSource")
                    {
                        var outline = GantryHeadGeometry.Outline(source);
                        meshes.Add(GantryHead(origin, direction, outline));
                        meshes.Add(GantryHeadEdges(origin, direction, outline, 3));
                        foreach (var obstacle in source.HeadObstacles)
                        {
                            double? coveredFrom = source.HeadObstacles.Where(other => other.FrontFaceFromIsoMm > obstacle.FrontFaceFromIsoMm && other.RadiusMm >= obstacle.RadiusMm)
                                .Select(other => (double?)other.FrontFaceFromIsoMm).Min();
                            meshes.Add(SourceHeadOutline(origin, direction, obstacle.FrontFaceFromIsoMm, obstacle.RadiusMm, source.ReachRadiusMm, coveredFrom, true));
                        }
                    }
                    else
                    {
                        var center = new Point3D(origin.X, origin.Y, (lowZ + highZ) / 2);
                        double length = Math.Max(100, (highZ - lowZ) / 2 + 50);
                        meshes.Add(Bore(center, source.BoreLimitRadiusMm, length));
                        meshes.Add(BoreOutline(center, source.BoreLimitRadiusMm, length));
                    }
                }
                foreach (var mesh in meshes) mesh.Freeze();
                envelopeMeshes.Add(pose, meshes);
            }
            var color = CollisionSweepFrameViewModel.IsFullyClear(status) ? Color.FromRgb(70, 190, 115) : status == "hit" || status == "model-hit" ? Color.FromRgb(242, 95, 86) : Color.FromRgb(242, 196, 92);
            color.A = active ? (byte)255 : (byte)28;
            bool ring = model.DeviceEnvelopeDrawable ? profile.Kind == "RingBore" : model.Scene.SourceModel.Kind == "HalcyonBoreSource";
            bool sourceHead = !model.DeviceEnvelopeDrawable && model.Scene.SourceModel.Kind == "TrueBeamHeadSource";
            for (int i = 0; i < meshes.Count; i++)
            {
                var materialColor = color;
                if (sourceHead)
                {
                    // Selected angle: the whole head as a translucent body with edges in the status color.
                    // All other angles: thin front edge only, so that many positions do not hide the patient.
                    if (active ? i > 1 : i < 2) continue;
                    if (active && i == 0)
                    {
                        // Front faces only: a second, hidden layer would make the translucent head patchy.
                        var headColor = (Color)ColorConverter.ConvertFromString(ClearPlan.Core.Settings.ImageColors.Hex("gantry-head")); headColor.A = (byte)(model.GhostsVisible && model.BeamFrames.Count > 1 ? 120 : 165); // the contours of an arc stay readable in front of the head
                        group.Children.Add(new GeometryModel3D(meshes[i], new DiffuseMaterial(new SolidColorBrush(headColor))));
                        continue;
                    }
                    if (active)
                    {
                        // Unshaded, so that the status color is the same all around the head.
                        var edge = new MaterialGroup(); edge.Children.Add(new DiffuseMaterial(Brushes.Black)); edge.Children.Add(new EmissiveMaterial(new SolidColorBrush(materialColor)));
                        group.Children.Add(new GeometryModel3D(meshes[i], edge) { BackMaterial = edge });
                        continue;
                    }
                    materialColor.A = 40;
                }
                // The fixed ring is a cage, not an opaque wall over the anatomy.
                // Its active edges remain fully opaque; the shell only indicates the no-fly boundary.
                if (ring && (i == 0 || i == 2)) materialColor.A = 22;
                Add(group, meshes[i], materialColor);
            }
            return radius;
        }
        private static Point3D Point(BeamPoint3D point) { return new Point3D(point.X, point.Y, point.Z); }

        private void DrawAngularMeterset(Model3DGroup group)
        {
            var beam = model.MlcBeam; // Includes native plan/beam fingerprint guards.
            if (beam == null || beam.ControlPoints == null || beam.ControlPoints.Count < 2) return;
            var values = ArcIntervals(beam, (a, b) => AngularMeterset.Density(beam, a, b));
            if(values.Count==0)return;
            double maximum=values.Max(v=>v.Item3);
            ModulationLegend.Text=string.Format(System.Globalization.CultureInfo.InvariantCulture, ClearPlan.Core.Localization.ReviewLanguage.Label("Radiale Striche: MU je Grad Gantrydrehung · 0–{0:0.##} MU/°", "Radial bars: MU per degree of gantry rotation · 0–{0:0.##} MU/°"), maximum);
            foreach(var interval in values)
            {
                var a=interval.Item1;var b=interval.Item2;
                var u=Point(a.Source)-Point(a.Isocenter);var v=Point(b.Source)-Point(b.Isocenter);
                if(u.Length<1e-6||v.Length<1e-6)continue;
                u.Normalize();v.Normalize();double angle=Math.Acos(Math.Max(-1,Math.Min(1,Vector3D.DotProduct(u,v))));
                int steps=Math.Max(1,(int)Math.Ceiling(interval.Item4));
                for(int k=0;k<steps;k++)
                {
                    double t=k/(double)steps;
                    var direction=angle<1e-6?u:(u*Math.Sin((1-t)*angle)+v*Math.Sin(t*angle))/Math.Sin(angle);
                    direction.Normalize();var iso=Point(a.Isocenter)+(Point(b.Isocenter)-Point(a.Isocenter))*t;
                    double radius=DisplayTrackRadius();
                    // Display-only radial scale, separate from model distances.
                    double length=maximum>0?radius*.23*interval.Item3/maximum:0;
                    if(length>0)Add(group,Segment(iso+direction*radius,iso+direction*(radius+length),1.5),Color.FromRgb(110,205,255));
                }
            }
        }
        /// <summary>Intervals of the selected field with a value, a known gantry travel and matching poses.</summary>
        private List<Tuple<CollisionPose, CollisionPose, double, double>> ArcIntervals(ReviewBeamAnalysis beam, Func<ReviewControlPointSample, ReviewControlPointSample, double?> value)
        {
            var values = new List<Tuple<CollisionPose, CollisionPose, double, double>>();
            for (int i=1;i<beam.ControlPoints.Count;i++)
            {
                var a=beam.ControlPoints[i-1]; var b=beam.ControlPoints[i];
                double? density=value(a,b), travel=AngularMeterset.Travel(beam,a,b);
                if(!density.HasValue || !travel.HasValue || Math.Abs(travel.Value)>=180)continue;
                var pa=model.Scene.Poses.Where(p=>p.BeamId==beam.BeamId && p.ControlPointIndex==a.Index).ToArray();
                var pb=model.Scene.Poses.Where(p=>p.BeamId==beam.BeamId && p.ControlPointIndex==b.Index).ToArray();
                if(pa.Length!=1||pb.Length!=1||Math.Abs(Math.IEEERemainder(pa[0].PatientSupportAngleDegrees-pb[0].PatientSupportAngleDegrees,360))>0.01)continue;
                values.Add(Tuple.Create(pa[0],pb[0],density.Value,Math.Abs(travel.Value)));
            }
            return values;
        }
        private const double RateBarHeightMm = 150, RateBarHalfWidthMm = 45;
        /// <summary>The bars stand outside every contour of the head, so that they never cover the colors of the result.</summary>
        private double RateBarStart()
        {
            double front, size; return HeadContour(out front, out size) ? Math.Sqrt(front * front + size * size) + 20 : HeadReach() + 20;
        }
        /// <summary>Dose rate along the arc of a C-arm machine as solid bars: height and brightness follow the value. Display only.</summary>
        private void DrawDoseRateBars(Model3DGroup group)
        {
            ModulationLegend.Text = ""; var beam = model.MlcBeam;
            if (beam == null || beam.ControlPoints == null || beam.ControlPoints.Count < 2) return;
            var course = FieldDoseRate.Segments(beam).ToDictionary(segment => segment.To, segment => segment); bool rate = course.Count > 0;
            var values = rate ? ArcIntervals(beam, (a, b) => course[b].RateMuPerMin) : ArcIntervals(beam, (a, b) => AngularMeterset.Density(beam, a, b));
            double maximum = values.Count == 0 ? 0 : values.Max(v => v.Item3); if (maximum <= 0) return;
            var culture = System.Globalization.CultureInfo.InvariantCulture;
            string quantity = !rate ? ClearPlan.Core.Localization.ReviewLanguage.Label("MU je Grad Gantrydrehung", "MU per degree of gantry rotation")
                : course.Values.First().Estimated ? ClearPlan.Core.Localization.ReviewLanguage.Label("Dosisrate (geschätzt)", "dose rate (estimated)") : ClearPlan.Core.Localization.ReviewLanguage.Label("Dosisrate", "dose rate");
            string top = rate ? maximum.ToString("0", culture) + " MU/min" : maximum.ToString("0.##", culture) + " MU/°";
            ModulationLegend.Text = RateLegend(quantity, top);
            var bars = new Model3DGroup(); double start = RateBarStart();
            foreach (var interval in values.Where(v => v.Item3 > 0))
            {
                double share = interval.Item3 / maximum; Func<double, double, byte> mix = (low, high) => (byte)Math.Round(low + (high - low) * share);
                Add(bars, RateBar(interval.Item1, interval.Item2, interval.Item4, start, RateBarHeightMm * share), Color.FromRgb(mix(30, 120), mix(80, 215), mix(130, 255)));
            }
            group.Children.Add(bars);
            rateScale = Tuple.Create(values, maximum, top);
        }
        private static string RateLegend(string quantity, string top) { return ClearPlan.Core.Localization.ReviewLanguage.Label("Säulen außen: ", "Outer bars: ") + quantity + " · 0–" + top; }
        private Tuple<List<Tuple<CollisionPose, CollisionPose, double, double>>, double, string> rateScale;
        private static Vector3D Toward(CollisionPose pose) { var axis = Point(pose.Source) - Point(pose.Isocenter); if (axis.Length > 1e-6) axis.Normalize(); return axis; }
        private static MeshGeometry3D RateBar(CollisionPose a, CollisionPose b, double degrees, double start, double height)
        {
            var mesh = new MeshGeometry3D(); Vector3D u = Toward(a), v = Toward(b), side = Vector3D.CrossProduct(u, v); if (side.Length < 1e-9) return mesh; side.Normalize();
            double angle = Vector3D.AngleBetween(u, v) * Math.PI / 180; int steps = Math.Max(1, (int)Math.Ceiling(degrees / 2)); var iso = Point(a.Isocenter);
            for (int k = 0; k <= steps; k++)
            {
                double t = k / (double)steps; var direction = (u * Math.Sin((1 - t) * angle) + v * Math.Sin(t * angle)) / Math.Sin(angle);
                foreach (double radius in new[] { start, start + height }) foreach (int s in new[] { -1, 1 }) mesh.Positions.Add(iso + direction * radius + side * (s * RateBarHalfWidthMm));
                if (k == 0) continue; int o = 4 * (k - 1);
                Quad(mesh, o, o + 1, o + 5, o + 4); Quad(mesh, o + 2, o + 6, o + 7, o + 3); Quad(mesh, o, o + 4, o + 6, o + 2); Quad(mesh, o + 1, o + 3, o + 7, o + 5);
            }
            int e = 4 * steps; Quad(mesh, 0, 2, 3, 1); Quad(mesh, e, e + 1, e + 3, e + 2); return mesh;
        }
        /// <summary>Zero line and highest value of the bars, with its number.</summary>
        private void DrawRateScale(Func<Point3D, Point> at, double font, double width, double height)
        {
            if (rateScale == null) return; var blue = ModulationLegend.Foreground; double start = RateBarStart();
            foreach (double level in new[] { 0, RateBarHeightMm })
            {
                System.Windows.Shapes.Polyline line = null; CollisionPose last = null;
                foreach (var interval in rateScale.Item1)
                {
                    if (!ReferenceEquals(last, interval.Item1))
                    {
                        line = new System.Windows.Shapes.Polyline { Tag = "rate", Stroke = blue, StrokeThickness = font / 14, Opacity = level > 0 ? 0.6 : 0.8, StrokeDashArray = level > 0 ? new DoubleCollection { 4, 4 } : null };
                        HeadOverlay.Children.Add(line); line.Points.Add(at(Point(interval.Item1.Isocenter) + Toward(interval.Item1) * (start + level)));
                    }
                    line.Points.Add(at(Point(interval.Item2.Isocenter) + Toward(interval.Item2) * (start + level))); last = interval.Item2;
                }
            }
            // Several bars can reach the highest value: the number stands at the one furthest to the side, where the picture is free.
            Func<Tuple<CollisionPose, CollisionPose, double, double>, Point> top = interval =>
            { var direction = Toward(interval.Item1) + Toward(interval.Item2); direction.Normalize(); return at(Point(interval.Item1.Isocenter) + direction * (start + RateBarHeightMm)); };
            Point center = at(Point(rateScale.Item1[0].Item1.Isocenter));
            Point tip = rateScale.Item1.Where(interval => interval.Item3 >= rateScale.Item2 * 0.995).Select(top).OrderByDescending(p => Math.Abs(p.X - center.X)).First();
            var outward = tip - center; if (outward.Length < 1e-6) return; outward.Normalize(); var beside = new Vector(-outward.Y, outward.X);
            PlaceFree(rateScale.Item3, blue, font * 0.8, new[] { 2.2, 3.5, 5 }.SelectMany(k => new[] { tip + outward * font * k, tip + (outward + beside) * font * k, tip + (outward - beside) * font * k }).ToList(), width, height);
        }
        private double DisplayTrackRadius()
        {
            if (model.Scene.SourceModel != null)
                return model.Scene.SourceModel.Kind == "TrueBeamHeadSource"
                    ? model.Scene.SourceModel.HeadObstacles.Min(o => o.FrontFaceFromIsoMm)
                    : model.Scene.SourceModel.BoreLimitRadiusMm * 0.8;
            return model.Scene.Profile != null && model.Scene.Profile.Kind == "RingBore"
                ? model.Scene.Profile.BoreRadiusMm * 0.8 : 400;
        }
        private static void Add(Model3DGroup group, MeshGeometry3D mesh, Color color)
        {
            var material = new DiffuseMaterial(new SolidColorBrush(color));
            group.Children.Add(new GeometryModel3D(mesh, material) { BackMaterial = material });
        }
        private static MeshGeometry3D Sphere(Point3D center, double radius)
        {
            var mesh = new MeshGeometry3D(); const int slices = 48, rings = 24;
            for (int ring = 0; ring <= rings; ring++)
            for (int slice = 0; slice <= slices; slice++)
            {
                double p = Math.PI * ring / rings, t = 2 * Math.PI * slice / slices;
                mesh.Positions.Add(center + new Vector3D(Math.Sin(p) * Math.Cos(t), Math.Cos(p), Math.Sin(p) * Math.Sin(t)) * radius);
            }
            for (int ring = 0; ring < rings; ring++)
            for (int slice = 0; slice < slices; slice++) Quad(mesh, ring * (slices + 1) + slice, (ring + 1) * (slices + 1) + slice, (ring + 1) * (slices + 1) + slice + 1, ring * (slices + 1) + slice + 1);
            return mesh;
        }
        /// <summary>Closed body of the gantry head around the beam axis, faces outward. Shape and size come from the configured model only.</summary>
        private static MeshGeometry3D GantryHead(Point3D iso, Vector3D axis, IList<double[]> outline)
        {
            var mesh = new MeshGeometry3D(); const int slices = 72;
            if (outline == null || outline.Count < 2 || axis.Length < 1e-6) return mesh;
            axis.Normalize();
            var u = Vector3D.CrossProduct(axis, Math.Abs(axis.Z) < 0.9 ? new Vector3D(0, 0, 1) : new Vector3D(0, 1, 0));
            u.Normalize(); var v = Vector3D.CrossProduct(axis, u);
            for (int n = 1; n < outline.Count; n++)
            {
                // Own points per section keep the edges of the head sharp.
                int offset = mesh.Positions.Count;
                double reach = outline[outline.Count - 1][0]; // the rear follows a sphere around the isocenter
                bool rear = new[] { outline[n - 1], outline[n] }.All(p => Math.Abs(Math.Sqrt(p[0] * p[0] + p[1] * p[1]) - reach) < 1e-6);
                foreach (var ring in new[] { outline[n - 1], outline[n] })
                    for (int i = 0; i <= slices; i++)
                    {
                        double angle = i * 2 * Math.PI / slices; var radial = u * Math.Cos(angle) + v * Math.Sin(angle);
                        mesh.Positions.Add(iso + axis * ring[0] + radial * ring[1]);
                        var normal = rear ? axis * ring[0] + radial * ring[1] : axis * (outline[n - 1][1] - outline[n][1]) + radial * (outline[n][0] - outline[n - 1][0]);
                        normal.Normalize(); mesh.Normals.Add(normal);
                    }
                for (int i = 0; i < slices; i++) Quad(mesh, offset + i, offset + i + 1, offset + slices + 1 + i + 1, offset + slices + 1 + i);
            }
            return mesh;
        }
        /// <summary>Edges of the head as round lines that stay visible from every direction.</summary>
        private static MeshGeometry3D GantryHeadEdges(Point3D iso, Vector3D axis, IList<double[]> outline, double thickness)
        {
            var mesh = new MeshGeometry3D(); const int slices = 72;
            if (outline == null || outline.Count < 2 || axis.Length < 1e-6) return mesh;
            axis.Normalize();
            var u = Vector3D.CrossProduct(axis, Math.Abs(axis.Z) < 0.9 ? new Vector3D(0, 0, 1) : new Vector3D(0, 1, 0));
            u.Normalize(); var v = Vector3D.CrossProduct(axis, u);
            var edges = new List<double[]>();
            for (int n = 1; n < outline.Count; n++) if (Math.Abs(outline[n][0] - outline[n - 1][0]) < 1e-9 && outline[n][1] > outline[n - 1][1]) edges.Add(outline[n]);
            var rear = outline.Where(p => Math.Abs(p[1] - outline.Max(q => q[1])) < 1e-6).Last(); if (!edges.Contains(rear)) edges.Add(rear);
            foreach (var edge in edges)
            {
                int offset = mesh.Positions.Count;
                for (int i = 0; i <= slices; i++)
                {
                    double angle = i * 2 * Math.PI / slices; var direction = u * Math.Cos(angle) + v * Math.Sin(angle);
                    for (int k = 0; k < 6; k++)
                    { double a = k * Math.PI / 3; mesh.Positions.Add(iso + axis * (edge[0] + thickness * Math.Cos(a)) + direction * (edge[1] + thickness * Math.Sin(a))); }
                }
                for (int i = 0; i < slices; i++) for (int k = 0; k < 6; k++)
                    Quad(mesh, offset + 6 * i + k, offset + 6 * i + (k + 1) % 6, offset + 6 * (i + 1) + (k + 1) % 6, offset + 6 * (i + 1) + k);
            }
            return mesh;
        }
        private static MeshGeometry3D SourceHeadOutline(Point3D iso, Vector3D axis, double face, double radius, double reach, double? coveredFrom, bool frontOnly)
        {
            // Display contours of the same source obstacle, not a substitute
            // collision solid. No invented rear housing or patient geometry.
            var mesh = new MeshGeometry3D();
            double radial = Math.Min(radius, Math.Sqrt(Math.Max(0, reach * reach - face * face)));
            if (radial <= 0 || axis.Length < 1e-6) return mesh;
            axis.Normalize();
            var u = Vector3D.CrossProduct(axis, Math.Abs(axis.Z) < 0.9 ? new Vector3D(0,0,1) : new Vector3D(0,1,0));
            u.Normalize(); var v = Vector3D.CrossProduct(axis, u);
            double rear = Math.Sqrt(Math.Max(0, reach * reach - radial * radial));
            if (coveredFrom.HasValue) rear = Math.Min(rear, coveredFrom.Value);
            const int segments = 64; const double halfWidth = 1.5;
            foreach (double depth in frontOnly ? new[] { face } : new[] { face, rear })
            {
                int offset = mesh.Positions.Count;
                for (int i=0; i<=segments; i++)
                {
                    double angle = i * 2 * Math.PI / segments;
                    var direction = u * Math.Cos(angle) + v * Math.Sin(angle);
                    mesh.Positions.Add(iso + axis * depth + direction * Math.Max(0, radial-halfWidth));
                    mesh.Positions.Add(iso + axis * depth + direction * (radial+halfWidth));
                }
                for (int i=0; i<segments; i++) Quad(mesh, offset+2*i, offset+2*i+1, offset+2*i+3, offset+2*i+2);
            }
            if (!frontOnly) for (int i=0; i<4; i++)
            {
                double angle = i * Math.PI/2;
                var direction = u * Math.Cos(angle) + v * Math.Sin(angle);
                var tangent = (v * Math.Cos(angle) - u * Math.Sin(angle)) * halfWidth;
                int offset=mesh.Positions.Count;
                foreach(double depth in new[] { face, rear })
                {
                    mesh.Positions.Add(iso + axis * depth + direction * radial - tangent);
                    mesh.Positions.Add(iso + axis * depth + direction * radial + tangent);
                }
                Quad(mesh, offset, offset+1, offset+3, offset+2);
            }
            return mesh;
        }

        private static MeshGeometry3D Bore(Point3D center, double radius, double length)
        {
            var mesh = new MeshGeometry3D(); const int slices = 80;
            for (int i = 0; i <= slices; i++)
            {
                double angle = 2 * Math.PI * i / slices;
                mesh.Positions.Add(center + new Vector3D(radius * Math.Cos(angle), radius * Math.Sin(angle), -length));
                mesh.Positions.Add(center + new Vector3D(radius * Math.Cos(angle), radius * Math.Sin(angle), length));
            }
            for (int i = 0; i < slices; i++) Quad(mesh, 2 * i, 2 * i + 1, 2 * i + 3, 2 * i + 2);
            return mesh;
        }
        private static MeshGeometry3D BoreOutline(Point3D center, double radius, double length)
        {
            var mesh = new MeshGeometry3D(); const int slices = 80; const double width = 5;
            radius += 1; // lift opaque outlines off the translucent shell to avoid z-fighting
            foreach (double z in new[] { -length, 0.0, length })
            {
                int offset = mesh.Positions.Count;
                for (int i = 0; i <= slices; i++)
                {
                    double angle = 2 * Math.PI * i / slices;
                    foreach (double edge in new[] { -width / 2, width / 2 })
                        mesh.Positions.Add(center + new Vector3D(radius * Math.Cos(angle), radius * Math.Sin(angle), z + edge));
                }
                for (int i = 0; i < slices; i++) Quad(mesh, offset + 2*i, offset + 2*i+1, offset + 2*i+3, offset + 2*i+2);
            }
            for (int i = 0; i < 8; i++)
            {
                double angle = i * Math.PI / 4, delta = width / radius / 2;
                int offset = mesh.Positions.Count;
                foreach (double z in new[] { -length, length }) foreach (double edge in new[] { -delta, delta })
                    mesh.Positions.Add(center + new Vector3D(radius * Math.Cos(angle + edge), radius * Math.Sin(angle + edge), z));
                Quad(mesh, offset, offset + 1, offset + 3, offset + 2);
            }
            return mesh;
        }
        private static MeshGeometry3D LeadingBoundary(Point3D center, double radius, bool outline)
        {
            var mesh = new MeshGeometry3D(); const int slices = 80;
            if (!outline)
            {
                mesh.Positions.Add(center);
                for (int i = 0; i <= slices; i++)
                {
                    double angle = 2 * Math.PI * i / slices;
                    mesh.Positions.Add(center + new Vector3D(radius * Math.Cos(angle), radius * Math.Sin(angle), 0));
                }
                for (int i = 1; i <= slices; i++) { mesh.TriangleIndices.Add(0); mesh.TriangleIndices.Add(i); mesh.TriangleIndices.Add(i+1); }
            }
            else
            {
                center.Z += 1;
                for (int i = 0; i <= slices; i++) foreach (double r in new[] { radius - 2.5, radius + 2.5 })
                {
                    double angle = 2 * Math.PI * i / slices;
                    mesh.Positions.Add(center + new Vector3D(r * Math.Cos(angle), r * Math.Sin(angle), 0));
                }
                for (int i = 0; i < slices; i++) Quad(mesh, 2*i, 2*i+1, 2*i+3, 2*i+2);
            }
            return mesh;
        }
        private static MeshGeometry3D Box(Point3D center, double x, double y, double z)
        {
            var mesh = new MeshGeometry3D();
            foreach (int k in new[] { -1, 1 }) foreach (int j in new[] { -1, 1 }) foreach (int i in new[] { -1, 1 })
                mesh.Positions.Add(center + new Vector3D(i * x / 2, j * y / 2, k * z / 2));
            Quad(mesh, 0, 1, 3, 2); Quad(mesh, 4, 6, 7, 5); Quad(mesh, 0, 4, 5, 1);
            Quad(mesh, 2, 3, 7, 6); Quad(mesh, 0, 2, 6, 4); Quad(mesh, 1, 5, 7, 3); return mesh;
        }
        private static void Quad(MeshGeometry3D mesh, int a, int b, int c, int d)
        { foreach (int index in new[] { a, b, c, a, c, d }) mesh.TriangleIndices.Add(index); }
    }
}
