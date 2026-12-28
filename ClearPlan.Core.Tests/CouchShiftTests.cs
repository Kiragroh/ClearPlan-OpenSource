using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.Localization;
using ClearPlan.Core.Review;
using Newtonsoft.Json;

namespace ClearPlan.Core.Tests
{
    /// <summary>Couch shift from the user origin (laser marks) to each isocenter.</summary>
    internal static class CouchShiftTests
    {
        // DICOM patient axes: x to the patient's left, y posterior, z superior. The point below lies 2 cm left, 5 cm anterior, 3 cm superior.
        private static readonly double[] Origin = { 10, -20, 30 };
        private static readonly double[] Isocenter = { 30, -70, 60 };

        public static void HeadFirstSupineMatchesTheHandCalculation()
        {
            var shift = Shift("HeadFirstSupine");
            // Standing at the couch foot, the patient's left is on the right: the couch goes left, down and out.
            Check(shift, -2, -5, -3);
        }

        public static void EveryOrientationMovesTheIsocenterToTheMachineIsocenter()
        {
            Check(Shift("HeadFirstProne"), 2, 5, -3);
            Check(Shift("FeetFirstSupine"), 2, -5, 3);
            Check(Shift("FeetFirstProne"), -2, 5, 3);
            Check(Shift("HeadFirstDecubitusRight"), 5, -2, -3);
            Check(Shift("HeadFirstDecubitusLeft"), -5, 2, -3);
            Check(Shift("FeetFirstDecubitusRight"), -5, -2, 3);
            Check(Shift("FeetFirstDecubitusLeft"), 5, 2, 3);
        }

        public static void OrientationMappingsAreProperRotations()
        {
            foreach (string orientation in CouchShiftCalculator.SupportedOrientations)
            {
                var columns = new[] { Unit(orientation, 0), Unit(orientation, 1), Unit(orientation, 2) };
                double determinant = columns[0][0] * (columns[1][1] * columns[2][2] - columns[1][2] * columns[2][1])
                    - columns[1][0] * (columns[0][1] * columns[2][2] - columns[0][2] * columns[2][1])
                    + columns[2][0] * (columns[0][1] * columns[1][2] - columns[0][2] * columns[1][1]);
                TestAssert.True(Math.Abs(determinant - 1) < 1e-9, orientation + " must not mirror the patient: " + determinant);
            }
            TestAssert.Equal(8, CouchShiftCalculator.SupportedOrientations.Count);
        }

        public static void UnknownInputGivesNoNumber()
        {
            TestAssert.Equal(null, Shift("Sitting")); TestAssert.Equal(null, Shift("NoOrientation")); TestAssert.Equal(null, Shift(null));
            TestAssert.Equal(null, CouchShiftCalculator.Calculate("HeadFirstSupine", new[] { 0, double.NaN, 0 }, Isocenter));
            TestAssert.Equal(null, CouchShiftCalculator.Calculate("HeadFirstSupine", null, Isocenter));
        }

        public static void WordsFollowTheSign()
        {
            using (ReviewLanguage.Scope("de"))
            {
                TestAssert.Equal("Links|Abwärts|Heraus", Words(-2, -5, -3)); TestAssert.Equal("Rechts|Aufwärts|Hinein", Words(2, 5, 3));
                TestAssert.Equal("keine|keine|keine", Words(0, 0.004, -0.004), "Anything that rounds to 0.00 cm is no shift.");
            }
            using (ReviewLanguage.Scope("en")) TestAssert.Equal("Left|Down|Out", Words(-2, -5, -3));
        }

        public static void FieldsAreGroupedByIsocenter()
        {
            var setup = CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", true, Origin, new[]
            {
                Field("1", false, 30, -70, 60), Field("2", false, 30.04, -70, 60), Field("CBCT", true, 30, -70, 60), Field("3", false, 30, -70, 160), Field("kV", true, 0, 0, 0)
            });
            TestAssert.Equal(3, setup.Shifts.Count); TestAssert.Equal(ReviewStatusCodes.Available, setup.Status);
            TestAssert.Equal("CBCT,1,2", string.Join(",", setup.Shifts[0].FieldIds)); TestAssert.Equal("Iso 1", setup.Shifts[0].Label);
            var mixed = CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", true, Origin, new[] { Field("S2", true, 30, -70, 60), Field("A10", false, 30, -70, 60), Field("S1", true, 30, -70, 60), Field("A2", false, 30, -70, 60) });
            TestAssert.Equal("S1,S2,A2,A10", string.Join(",", mixed.Shifts[0].FieldIds), "Setup fields first, as in the field table, each group by name, whatever order Eclipse gives.");
            TestAssert.Equal<double?>(-13, setup.Shifts[1].LongitudinalCm); TestAssert.False(setup.Shifts[1].SetupFieldsOnly); TestAssert.True(setup.Shifts[2].SetupFieldsOnly);
        }

        public static void MissingOriginIsNamedNotGuessed()
        {
            var setup = CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", false, Origin, new[] { Field("1", false, 30, -70, 60) });
            TestAssert.Equal(ReviewStatusCodes.Unavailable, setup.Status); TestAssert.Equal(null, setup.Shifts[0].LateralCm);
            TestAssert.True(setup.Reason.Contains("Benutzerursprung"), setup.Reason);
            TestAssert.Equal("user-origin:variation,treatment-orientation:pass", Checks(setup));
            setup = CouchShiftCalculator.Build("Sitting", "HeadFirstSupine", true, Origin, new[] { Field("1", false, 30, -70, 60) });
            TestAssert.Equal(ReviewStatusCodes.Unavailable, setup.Status); TestAssert.True(setup.Reason.Contains("Lagerung"), setup.Reason);
        }

        public static void ReferenceCanFallBackToANamedMarker()
        {
            var fields = new[] { new CouchShiftField { Id = "Arc 1", IsocenterMm = new double[] { 30, -70, 60 } } };
            Func<bool, string, CouchShiftMarker, ReviewTreatmentSetup> build = (origin, rule, marker) => CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", origin, Origin, fields, rule, marker);
            var found = CouchShiftMarker.Find("CT-Marker; REF*", new[] { "BODY", "Ref_1", "PTV" }); found.PositionMm = new double[] { 10, -20, 30 };
            TestAssert.Equal("Ref_1", found.Id);
            var setup = build(false, CouchShiftReference.UserOriginOrMarker, found);
            TestAssert.Equal(ReviewStatusCodes.Available, setup.Status); TestAssert.Equal("Ref_1", setup.ReferenceMarkerId); TestAssert.False(setup.FromDicomOrigin);
            TestAssert.Equal<double?>(-2, setup.Shifts[0].LateralCm); TestAssert.Equal<double?>(-5, setup.Shifts[0].VerticalCm);
            TestAssert.True(CouchShiftText.Hint(setup).Contains("Ref_1") && CouchShiftText.ReferenceName(setup).Contains("Ref_1"));
            TestAssert.True(CouchShiftCalculator.Checks(setup).Single(row => row.CheckCode == "user-origin").Message.Contains("Marker"));
            setup = build(true, CouchShiftReference.UserOriginOrMarker, found);
            TestAssert.True(setup.ReferenceMarkerId == null, "A user origin that is set always wins.");
            TestAssert.True(build(false, CouchShiftReference.UserOriginOrDicomOrigin, found).ReferenceMarkerId == null && build(false, CouchShiftReference.UserOrigin, found).Status == ReviewStatusCodes.Unavailable, "Only the site setting allows a replacement.");
            // Never another reference in silence: missing, ambiguous or without position means no shift.
            foreach (var bad in new[] { null, CouchShiftMarker.Find("CT-Marker", new[] { "BODY" }), CouchShiftMarker.Find("Ref*", new[] { "Ref_1", "Ref_2" }), CouchShiftMarker.Find("", new[] { "Ref_1" }), new CouchShiftMarker { Id = "Ref_1" } })
            {
                setup = build(false, CouchShiftReference.UserOriginOrMarker, bad);
                TestAssert.Equal(ReviewStatusCodes.Unavailable, setup.Status); TestAssert.True(setup.Reason.Contains("Marker") && !setup.Shifts[0].Available, setup.Reason);
                TestAssert.Equal(ReviewStatusCodes.Variation, CouchShiftCalculator.Checks(setup).Single(row => row.CheckCode == "user-origin").Status);
            }
            TestAssert.Equal("Ref_1", CouchShiftMarker.Find("ref_1, Ref*", new[] { "Ref_2", "Ref_1" }).Id, "The first name in the list decides.");
        }

        public static void MarkerSettingSurvivesSaving()
        {
            var settings = new ClearPlan.Core.Settings.ClearPlanSettingsModel(); settings.Paths.CouchShiftReference = CouchShiftReference.UserOriginOrMarker; settings.Paths.CouchShiftMarker = "CT-Marker; Ref*";
            string text = ClearPlan.Core.Settings.PathSettingsIni.Serialize(settings); var again = new ClearPlan.Core.Settings.ClearPlanSettingsModel(); ClearPlan.Core.Settings.PathSettingsIni.Apply(again, text);
            TestAssert.Equal("CT-Marker; Ref*", again.Paths.CouchShiftMarker); TestAssert.Equal(CouchShiftReference.UserOriginOrMarker, again.Paths.CouchShiftReference);
        }

        public static void ReferenceCanFallBackToTheDicomOrigin()
        {
            var fields = new[] { Field("1", false, 30, -70, 60) };
            var setup = CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", false, new double[] { 0, 0, 0 }, fields, CouchShiftReference.UserOriginOrDicomOrigin);
            TestAssert.Equal(ReviewStatusCodes.Available, setup.Status); TestAssert.True(setup.FromDicomOrigin);
            TestAssert.Equal("-3|-7|-6", string.Join("|", new[] { setup.Shifts[0].LateralCm, setup.Shifts[0].VerticalCm, setup.Shifts[0].LongitudinalCm }));
            TestAssert.Equal("user-origin:info,treatment-orientation:pass", Checks(setup), "A chosen reference is no finding.");
            TestAssert.True(CouchShiftText.Hint(setup).Contains("DICOM-Ursprung"), CouchShiftText.Hint(setup));
            setup = CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", true, Origin, fields, CouchShiftReference.UserOriginOrDicomOrigin);
            TestAssert.False(setup.FromDicomOrigin, "A user origin that is set always wins."); TestAssert.Equal<double?>(-2, setup.Shifts[0].LateralCm);
            TestAssert.True(CouchShiftText.Hint(setup).Contains("Benutzerursprung") && !CouchShiftText.ReplacesUserOrigin(setup));
        }
        public static void ShiftCanBeSwitchedOff()
        {
            var setup = CouchShiftCalculator.Build("FeetFirstSupine", "HeadFirstSupine", true, Origin, new[] { Field("1", false, 30, -70, 60), Field("2", false, 30, -70, 160) }, "off");
            TestAssert.True(setup.ShiftHidden); TestAssert.Equal(ReviewStatusCodes.Unavailable, setup.Status);
            TestAssert.Equal(2, setup.Shifts.Count, "The field table still needs the isocenters."); TestAssert.Equal(null, setup.Shifts[0].LateralCm);
            TestAssert.Equal("treatment-orientation:variation", Checks(setup), "Orientation is checked without a shift, too.");
        }
        public static void ReferenceIsStoredInTheIniFile()
        {
            var settings = new ClearPlan.Core.Settings.ClearPlanSettingsModel();
            ClearPlan.Core.Settings.PathSettingsIni.Apply(settings, "[Paths]\nLogsDirectory=Logs\n");
            TestAssert.Equal(CouchShiftReference.UserOrigin, CouchShiftReference.Normalize(settings.Paths.CouchShiftReference), "Old files keep the strict rule.");
            settings.Paths.CouchShiftReference = CouchShiftReference.UserOriginOrDicomOrigin;
            string ini = ClearPlan.Core.Settings.PathSettingsIni.Serialize(settings); var again = new ClearPlan.Core.Settings.ClearPlanSettingsModel();
            ClearPlan.Core.Settings.PathSettingsIni.Apply(again, ini);
            TestAssert.Equal(CouchShiftReference.UserOriginOrDicomOrigin, again.Paths.CouchShiftReference);
            TestAssert.Equal(CouchShiftReference.UserOrigin, CouchShiftReference.Normalize("typo"), "An unknown value never relaxes the rule.");
        }
        public static void ChecksCoverOriginAndOrientation()
        {
            var fields = new[] { Field("1", false, 30, -70, 60) };
            TestAssert.Equal("user-origin:pass,treatment-orientation:pass", Checks(CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", true, Origin, fields)));
            TestAssert.Equal("user-origin:info,treatment-orientation:pass", Checks(CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", true, new double[] { 0, 0, 0 }, fields)),
                "An origin at 0/0/0 was probably never set.");
            TestAssert.Equal("user-origin:pass,treatment-orientation:variation", Checks(CouchShiftCalculator.Build("FeetFirstSupine", "HeadFirstSupine", true, Origin, fields)));
            TestAssert.Equal("user-origin:pass", Checks(CouchShiftCalculator.Build("HeadFirstSupine", null, true, Origin, fields)), "No CT orientation, no comparison.");
            string text = CouchShiftCalculator.Checks(CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", true, Origin, fields))[0].Message;
            TestAssert.True(text.Contains("CT-Markierungen") && text.Contains("nicht geprüft"), "A pass must not claim the marks were compared: " + text);
        }

        public static void SetupIsOptionalInStoredJson()
        {
            var snapshot = ClearPlan.Core.Simulation.SyntheticScenarioFactory.Create("mixed-review");
            snapshot.TreatmentSetup = null;
            TestAssert.False(JsonConvert.SerializeObject(snapshot).Contains("treatmentSetup"), "Older snapshots stay byte-identical.");
            snapshot.TreatmentSetup = CouchShiftCalculator.Build("HeadFirstSupine", "HeadFirstSupine", true, Origin, new[] { Field("1", false, 30, -70, 60) });
            var copy = JsonConvert.DeserializeObject<ReviewSnapshot>(JsonConvert.SerializeObject(snapshot));
            TestAssert.Equal<double?>(-5, copy.TreatmentSetup.Shifts[0].VerticalCm);
            TestAssert.True(ReviewSnapshotValidator.Validate(copy).IsValid);
        }

        private static string Checks(ReviewTreatmentSetup setup) { return string.Join(",", CouchShiftCalculator.Checks(setup).Select(row => row.CheckCode + ":" + row.Status)); }
        private static string Words(double lateral, double vertical, double longitudinal)
        { return CouchShiftText.Lateral(lateral) + "|" + CouchShiftText.Vertical(vertical) + "|" + CouchShiftText.Longitudinal(longitudinal); }
        private static CouchShiftField Field(string id, bool setup, double x, double y, double z)
        { return new CouchShiftField { Id = id, IsSetupField = setup, IsocenterMm = new[] { x, y, z } }; }
        private static double[] Shift(string orientation) { return CouchShiftCalculator.Calculate(orientation, Origin, Isocenter); }
        private static double[] Unit(string orientation, int axis)
        {
            var point = new double[3]; point[axis] = -10; // minus: the couch moves against the isocenter offset
            double[] shift = CouchShiftCalculator.Calculate(orientation, new double[3], point);
            return new[] { shift[0], shift[2], shift[1] }; // right-handed room axes: lateral, longitudinal, vertical
        }
        private static void Check(double[] shift, double lateral, double vertical, double longitudinal)
        {
            TestAssert.NotNull(shift);
            TestAssert.True(Math.Abs(shift[0] - lateral) < 1e-9 && Math.Abs(shift[1] - vertical) < 1e-9 && Math.Abs(shift[2] - longitudinal) < 1e-9,
                string.Join("/", shift) + " instead of " + lateral + "/" + vertical + "/" + longitudinal);
        }
    }
}
