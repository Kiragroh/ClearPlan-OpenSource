using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.Review;
using VMS.TPS.Common.Model.API;
using VMS.TPS.Common.Model.Types;

namespace ClearPlan.Review
{
    /// <summary>Copies user origin, orientations and isocenters of a single plan; the couch shift is calculated in the core. Read-only.</summary>
    internal static class EsapiTreatmentSetupBuilder
    {
        public static ReviewTreatmentSetup Build(PlanningItem item, string reference)
        {
            var plan = item as PlanSetup;
            if (plan == null) return null;
            Image image = Read(() => plan.StructureSet.Image);
            List<Beam> beams = Read(() => plan.Beams.ToList()) ?? new List<Beam>();
            var setup = CouchShiftCalculator.Build(Read(() => plan.TreatmentOrientation.ToString()), Read(() => image.ImagingOrientation.ToString()),
                ReadFlag(() => image.HasUserOrigin), Point(() => image.UserOrigin),
                beams.Select(beam => new CouchShiftField { Id = Label(() => beam.Id), IsSetupField = ReadFlag(() => beam.IsSetupField), IsocenterMm = Point(() => beam.IsocenterPosition) }), reference);
            setup.ImageId = Label(() => image.Id);
            setup.CourseId = Label(() => plan.Course.Id);
            setup.ApprovalStatus = Read(() => plan.ApprovalStatus.ToString());
            setup.PrescriptionName = Label(() => plan.RTPrescription.Name);
            return setup;
        }

        private static string Label(Func<string> value)
        {
            string text = Read(value);
            return string.IsNullOrWhiteSpace(text) ? null : ClinicalReviewValueMapper.SanitizeClinicalLabel(text, "–");
        }
        private static double[] Point(Func<VVector> value) { try { VVector point = value(); return new[] { point.x, point.y, point.z }; } catch (Exception) { return null; } }
        private static T Read<T>(Func<T> value) where T : class { try { return value(); } catch (Exception) { return null; } }
        private static bool ReadFlag(Func<bool> value) { try { return value(); } catch (Exception) { return false; } }
    }
}
