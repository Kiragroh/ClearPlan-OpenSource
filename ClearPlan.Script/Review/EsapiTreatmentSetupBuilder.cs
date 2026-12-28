using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.Review;
using ClearPlan.Helpers;
using VMS.TPS.Common.Model.API;
using VMS.TPS.Common.Model.Types;

namespace ClearPlan.Review
{
    /// <summary>Copies user origin, orientations and isocenters of a single plan; the couch shift is calculated in the core. Read-only.</summary>
    internal static class EsapiTreatmentSetupBuilder
    {
        public static ReviewTreatmentSetup Build(PlanningItem item, string reference, string markerNames)
        {
            var plan = item as PlanSetup;
            if (plan == null) return null;
            Image image = Read(() => plan.StructureSet.Image);
            List<Beam> beams = Read(() => plan.Beams.ToList()) ?? new List<Beam>();
            var setup = CouchShiftCalculator.Build(Read(() => plan.TreatmentOrientation.ToString()), Read(() => image.ImagingOrientation.ToString()),
                ReadFlag(() => image.HasUserOrigin), Point(() => image.UserOrigin),
                beams.Select(beam => new CouchShiftField { Id = Label(() => beam.Id), IsSetupField = ReadFlag(() => beam.IsSetupField), IsocenterMm = Point(() => beam.IsocenterPosition) }), reference, Marker(plan, reference, markerNames));
            setup.ImageId = Label(() => image.Id);
            setup.CourseId = Label(() => plan.Course.Id);
            setup.ApprovalStatus = Read(() => plan.ApprovalStatus.ToString());
            setup.PrescriptionName = Label(() => plan.RTPrescription.Name);
            setup.StructureSetId = Label(() => plan.StructureSet.Id);
            // Eclipse fills only the model of the radiation used; all are empty for a dose from another planning system.
            var models = new[] { Label(() => plan.PhotonCalculationModel), Label(() => plan.ElectronCalculationModel), Label(() => plan.ProtonCalculationModel) }.Where(name => name != null).Distinct().ToList();
            setup.CalculationModel = models.Count == 0 ? null : string.Join(" / ", models);
            setup.ImageResolutionMm = Spacing(() => new[] { image.XRes, image.YRes, image.ZRes });
            setup.DoseResolutionMm = Spacing(() => new[] { plan.Dose.XRes, plan.Dose.YRes, plan.Dose.ZRes });
            setup.Creator = PlanHistoryEntry.CreatorName(Read(() => plan.CreationUserName), Read(() => plan.ApprovalHistory.Select(entry => new PlanHistoryEntry {
                Status = entry.ApprovalStatus.ToString(), UserId = entry.UserId, UserName = entry.UserDisplayName, Time = entry.ApprovalDateTime }).ToList()));
            setup.PrescribedPercent = Number(() => plan.TreatmentPercentage * 100);
            setup.PrimaryReferencePointId = Label(() => plan.PrimaryReferencePoint.Id);
            setup.UseGating = ReadFlag(() => plan.UseGating);
            setup.BolusIds = Read(() => beams.SelectMany(beam => beam.Boluses).Select(bolus => Label(() => bolus.Id)).Where(id => id != null).Distinct().ToList()) ?? new List<string>();
            setup.PlanningApprovalDate = Read(() => plan.PlanningApprovalDate);
            setup.TreatmentApprovalDate = Read(() => plan.TreatmentApprovalDate);
            setup.PlanningApprover = Read(() => plan.PlanningApproverDisplayName);
            setup.TreatmentApprover = Read(() => plan.TreatmentApproverDisplayName);
            return setup;
        }

        /// <summary>Marker named in the site settings; read only when the setting asks for one.</summary>
        private static CouchShiftMarker Marker(PlanSetup plan, string reference, string names)
        {
            if (CouchShiftReference.Normalize(reference) != CouchShiftReference.UserOriginOrMarker) return null;
            var structures = Read(() => plan.StructureSet.Structures.ToList()) ?? new List<Structure>();
            var marker = CouchShiftMarker.Find(names, structures.Select(item => Read(() => item.Id)));
            if (marker.Id != null) marker.PositionMm = Point(() => structures.Single(item => item.Id == marker.Id).CenterPoint);
            return marker;
        }

        /// <summary>The point the couch shift starts from, with its name for the setup images; null when the site settings give none.</summary>
        internal static Tuple<string, double[]> ReferencePoint(PlanSetup plan)
        {
            var paths = ClearPlanSettings.Load().Paths; Image image = Read(() => plan.StructureSet.Image);
            string reference = CouchShiftReference.Normalize(paths.CouchShiftReference);
            if (image == null || reference == CouchShiftReference.Off) return null;
            if (ReadFlag(() => image.HasUserOrigin)) return Tuple.Create("User origin", Point(() => image.UserOrigin));
            if (reference == CouchShiftReference.UserOriginOrDicomOrigin) return Tuple.Create("DICOM origin", new double[] { 0, 0, 0 });
            var marker = Marker(plan, reference, paths.CouchShiftMarker);
            return marker == null || marker.PositionMm == null ? null : Tuple.Create("Marker", marker.PositionMm);
        }

        private static string Label(Func<string> value)
        {
            string text = Read(value);
            return string.IsNullOrWhiteSpace(text) ? null : ClinicalReviewValueMapper.SanitizeClinicalLabel(text, "–");
        }
        private static double[] Spacing(Func<double[]> value) { try { return value(); } catch (Exception) { return null; } }

        /// <summary>Resolution and assigned HU of every contoured structure; null when Eclipse does not deliver them.</summary>
        internal static List<StructureDetail> Structures(PlanningItem item)
        {
            try
            {
                var set = item is PlanSum ? ((PlanSum)item).StructureSet : ((PlanSetup)item).StructureSet;
                return set.Structures.Where(structure => !structure.IsEmpty).Select(Detail).ToList();
            }
            catch (Exception) { return null; }
        }

        internal static StructureDetail Detail(Structure structure)
        {
            double hu; bool assigned = structure.GetAssignedHU(out hu);
            return new StructureDetail { Id = ClinicalReviewValueMapper.SanitizeClinicalLabel(structure.Id, "–"), HighResolution = structure.IsHighResolution,
                AssignedHu = assigned ? hu : (double?)null, Couch = string.Equals(structure.DicomType, "SUPPORT", StringComparison.OrdinalIgnoreCase) };
        }
        private static double[] Point(Func<VVector> value) { try { VVector point = value(); return new[] { point.x, point.y, point.z }; } catch (Exception) { return null; } }
        private static T Read<T>(Func<T> value) where T : class { try { return value(); } catch (Exception) { return null; } }
        private static double? Number(Func<double> value) { try { double number = value(); return double.IsNaN(number) || double.IsInfinity(number) || number <= 0 ? (double?)null : number; } catch (Exception) { return null; } }
        private static bool ReadFlag(Func<bool> value) { try { return value(); } catch (Exception) { return false; } }
    }
}
