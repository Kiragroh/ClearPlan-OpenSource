using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.PlanAnalysis;
using VMS.TPS.Common.Model.API;
using VMS.TPS.Common.Model.Types;

namespace ClearPlan.Review
{
    /// <summary>
    /// Reads the setup fields of a plan for the isocenter verification: settings, jaws and the DRR stored at the field in Eclipse.
    /// Read-only. A field without a usable image keeps its settings and is named in the report.
    /// </summary>
    internal static class EsapiSetupFieldBuilder
    {
        private const int ImageSize = 512;

        public static List<ReviewBeamAnalysis> Build(PlanSetup plan)
        {
            var fields = new List<ReviewBeamAnalysis>();
            Tuple<string, double[]> reference = null;
            try { reference = EsapiTreatmentSetupBuilder.ReferencePoint(plan); } catch (Exception) { }
            foreach (Beam beam in plan.Beams.Where(b => b.IsSetupField))
            {
                try { fields.Add(Field(plan, beam, reference)); }
                catch (Exception) { fields.Add(new ReviewBeamAnalysis { BeamId = Text(() => beam.Id), IsSetupField = true, GeometryReason = "Setup field could not be read." }); }
            }
            return fields;
        }

        private static ReviewBeamAnalysis Field(PlanSetup plan, Beam beam, Tuple<string, double[]> reference)
        {
            ControlPoint start = beam.ControlPoints.First();
            VVector iso = beam.IsocenterPosition;
            var cp = new ReviewControlPointSample
            {
                GantryAngleDegrees = start.GantryAngle, CollimatorAngleDegrees = start.CollimatorAngle, PatientSupportAngleDegrees = start.PatientSupportAngle,
                IsocenterMm = new[] { iso.x, iso.y, iso.z }
            };
            var row = new ReviewBeamAnalysis
            {
                BeamId = beam.Id, BeamNumber = beam.BeamNumber, IsSetupField = true, MachineId = beam.TreatmentUnit == null ? null : beam.TreatmentUnit.Id,
                EnergyDisplay = Text(() => beam.EnergyModeDisplayName), Technique = Text(() => beam.Technique.Id), ControlPoints = new List<ReviewControlPointSample> { cp }
            };
            try { if (beam.SSD > 0 && !double.IsInfinity(beam.SSD)) row.SsdMm = beam.SSD; } catch (Exception) { }
            VRect<double> jaws = start.JawPositions;
            if (new[] { jaws.X1, jaws.X2, jaws.Y1, jaws.Y2 }.All(value => !double.IsNaN(value) && !double.IsInfinity(value)) && jaws.X2 > jaws.X1 && jaws.Y2 > jaws.Y1)
            {
                cp.Aperture = new ApertureGeometry { Jaws = new ApertureRectangle(jaws.X1, jaws.Y1, jaws.X2, jaws.Y2) };
                row.HasJaws = true; row.GeometryStatus = "available";
            }
            BeamProjectionFrame frame, unturned;
            double rotation;
            try
            {
                rotation = Rotation(plan, beam, start.CollimatorAngle);
                frame = MeshTargetProjector.CreateFrame(Point(iso), Point(beam.GetSourceLocation(start.GantryAngle)), Point(beam.GetSourceLocation(0)), Point(beam.GetSourceLocation(90)), rotation);
                unturned = MeshTargetProjector.CreateFrame(Point(iso), Point(beam.GetSourceLocation(start.GantryAngle)), Point(beam.GetSourceLocation(0)), Point(beam.GetSourceLocation(90)), 0);
            }
            catch (Exception) { row.GeometryReason = "Beam frame of the setup field is not established; the stored image is not shown."; return row; }
            row.BldToDisplayRotationDegrees = rotation * 180 / Math.PI;
            try
            {
                if (reference != null)
                {
                    cp.ReferencePointMm = MeshTargetProjector.ProjectPoint(new BeamPoint3D(reference.Item2[0], reference.Item2[1], reference.Item2[2]), frame);
                    cp.ReferencePointName = reference.Item1;
                }
            }
            catch (Exception) { cp.ReferencePointMm = null; }
            Image stored = null;
            try { stored = beam.ReferenceImage; } catch (Exception) { }
            if (stored == null) return row;
            try
            {
                double extent = cp.Aperture == null ? 150 : new[] { jaws.X1, jaws.X2, jaws.Y1, jaws.Y2 }.Max(value => Math.Abs(value)) * 1.3;
                var image = ReferenceImageResampler.Create(Plane(stored, unturned), frame, Math.Max(100, Math.Min(260, extent)), ImageSize);
                image.GantryAngleDegrees = cp.GantryAngleDegrees; image.CollimatorAngleDegrees = cp.CollimatorAngleDegrees; image.PatientSupportAngleDegrees = cp.PatientSupportAngleDegrees;
                image.BldToDisplayRotationDegrees = row.BldToDisplayRotationDegrees;
                image.ProjectionDescription = "Image stored at this setup field in Eclipse, drawn in the isocenter plane, centred on the isocenter as Eclipse stores it.";
                cp.BevImage = image;
            }
            catch (Exception) { row.GeometryReason = "The stored image of the setup field does not have the size of a field DRR and is not shown."; }
            return row;
        }

        /// <summary>Collimator at zero needs no calibration; any other angle is measured from paired native outlines, its sign is never guessed.</summary>
        private static double Rotation(PlanSetup plan, Beam beam, double collimator)
        {
            if (Math.Abs(Math.IEEERemainder(collimator, 360)) < 0.01) return 0;
            Structure body = plan.StructureSet.Structures.Where(s => !s.IsEmpty && s.HasSegment).OrderBy(s => s.DicomType == "PTV" ? 0 : s.DicomType == "EXTERNAL" ? 1 : 2).First();
            return MeshTargetProjector.NativeCoordinateRotation(Outline(beam.GetStructureOutlines(body, true)), Outline(beam.GetStructureOutlines(body, false)), collimator);
        }

        private static ReferenceImagePlane Plane(Image image, BeamProjectionFrame unturned)
        {
            int width = image.XSize, height = image.YSize;
            var voxels = new int[width, height];
            image.GetVoxels(0, voxels);
            var values = new float[width * height];
            for (int y = 0; y < height; y++) for (int x = 0; x < width; x++) values[y * width + x] = voxels[x, y];
            // ESAPI returns no position and no axes for these images (NaN), so the storage convention of Eclipse places them.
            return ReferenceImagePlane.CentredOnField(width, height, image.XRes, image.YRes, values, unturned);
        }

        private static List<List<BeamPoint>> Outline(System.Windows.Point[][] outline)
        { return outline.Where(loop => loop != null && loop.Length >= 3).Select(loop => loop.Select(point => new BeamPoint(point.X, point.Y)).ToList()).ToList(); }
        private static BeamPoint3D Point(VVector value) { return new BeamPoint3D(value.x, value.y, value.z); }
        private static string Text(Func<string> value) { try { return value(); } catch (Exception) { return null; } }
    }
}
