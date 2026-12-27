using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using ClearPlan.Core.Review;
using ClearPlan.Core.Settings;

namespace ClearPlan.Core.Tests
{
    public static class LocalPlanRulesTests
    {
        private static readonly DateTime Now = new DateTime(2026, 1, 15, 10, 0, 0);
        private const string Gate = "{\"schemaVersion\":1,\"gating\":{\"enabled\":true,\"nameContains\":[\"4D\",\"avg\"]}}";
        private const string Device = "{\"schemaVersion\":1,\"implant\":{\"enabled\":true,\"structureNameContains\":[\"pacemaker\"],\"maximumPhotonEnergyMv\":6,\"reportFlatteningFilterFree\":true}}";
        private const string Table = "{\"schemaVersion\":1,\"couch\":{\"enabled\":true,\"structureNameContains\":[\"couch\"]}}";
        private const string Visit = "{\"schemaVersion\":1,\"appointment\":{\"enabled\":true,\"csvPath\":\"visits.csv\",\"separator\":\";\",\"patientIdColumn\":\"Id\",\"dateTimeColumn\":\"Start\",\"dateTimeFormat\":\"yyyy-MM-dd HH:mm\",\"machineColumn\":\"Machine\",\"maximumFileAgeHours\":1,\"machineNames\":[{\"treatmentUnit\":\"UNIT_A\",\"appointmentName\":\"Linac 1\"}]}}";

        private static LocalPlanObservation Plan(Action<LocalPlanObservation> change = null)
        {
            var plan = new LocalPlanObservation { PatientId = "SYN-0815", PlanId = "Lung", PlanLabel = "Lung", StructureSetId = "CT 4D avg", GatingEnabled = false,
                HasArcModulatedBeam = true, TreatmentUnits = new List<string> { "UNIT_A", "UNIT_A" }, BeamEnergies = new List<string> { "6X" },
                StructureIds = new List<string> { "BODY", "PTV" } };
            if (change != null) change(plan);
            return plan;
        }
        private static List<ReviewCheckRow> Run(string json, LocalPlanObservation plan, Func<string, string> path = null) { return LocalPlanRules.Parse(json).Evaluate(plan, Now, path); }
        private static string One(string json, Action<LocalPlanObservation> change = null) { return Run(json, Plan(change)).Single().Status; }
        private static string Root()
        {
            string root = AppDomain.CurrentDomain.BaseDirectory;
            while (!File.Exists(Path.Combine(root, "ClearPlan.sln"))) root = Directory.GetParent(root).FullName;
            return root;
        }

        public static void StarterRunsNothing()
        {
            var starter = LocalPlanRules.Load(Path.Combine(Root(), "ClearPlan.Script/Distribution/LocalPlanRules.json"));
            TestAssert.Equal(ReviewStatusCodes.NotConfigured, starter.Status);
            TestAssert.Equal(0, starter.Evaluate(Plan(), Now).Count);
            TestAssert.Equal(0, LocalPlanRules.Load(Path.Combine(Root(), "does-not-exist.json")).Evaluate(Plan(), Now).Count);
        }

        public static void InvalidNeverPasses()
        {
            foreach (string json in new[] { "{", "{}", Gate.Replace("\"schemaVersion\":1", "\"schemaVersion\":2"), Gate.Replace("[\"4D\",\"avg\"]", "[]"), Gate.Replace("\"4D\"", "\"\""),
                Gate.Replace("\"enabled\":true,", ""), Gate.Replace("nameContains", "unknown"), Device.Replace(":6,", ":0,"), Device.Replace(",\"reportFlatteningFilterFree\":true", ""),
                Visit.Replace("\";\"", "\"\""), Visit.Replace("\"maximumFileAgeHours\":1,", "") })
                TestAssert.Equal(ReviewStatusCodes.NotEvaluated, Run(json, Plan()).Single().Status);
        }

        public static void Gating()
        {
            TestAssert.Equal(ReviewStatusCodes.Fail, One(Gate));
            TestAssert.Equal(ReviewStatusCodes.Pass, One(Gate, p => p.GatingEnabled = true));
            TestAssert.Equal(ReviewStatusCodes.NotEvaluated, One(Gate, p => p.GatingEnabled = null));
            TestAssert.Equal(ReviewStatusCodes.Fail, One(Gate, p => { p.StructureSetId = "CT1"; p.SeriesDescription = "Thorax 4d"; }));
            TestAssert.Equal(0, Run(Gate, Plan(p => p.StructureSetId = "CT1")).Count);
        }

        public static void Implant()
        {
            Action<LocalPlanObservation, string[]> set = (p, energies) => { p.StructureIds.Add("Pacemaker_L"); p.BeamEnergies = energies.ToList(); };
            TestAssert.Equal(ReviewStatusCodes.Pass, One(Device, p => set(p, new[] { "6X", "6X" })));
            TestAssert.Equal(ReviewStatusCodes.Fail, One(Device, p => set(p, new[] { "6X", "15X" })));
            TestAssert.Equal(ReviewStatusCodes.Fail, One(Device, p => set(p, new[] { "6X-FFF" })));
            TestAssert.Equal(ReviewStatusCodes.Fail, One(Device, p => set(p, new[] { "10X", "9E" })));
            TestAssert.Equal(ReviewStatusCodes.NotEvaluated, One(Device, p => set(p, new[] { "9E" })));
            TestAssert.Equal(ReviewStatusCodes.NotEvaluated, One(Device, p => set(p, new[] { "6X", null })));
            TestAssert.Equal(ReviewStatusCodes.NotEvaluated, One(Device, p => set(p, new string[0])));
            TestAssert.Equal(ReviewStatusCodes.NotEvaluated, One(Device, p => p.StructureIds = null));
            TestAssert.Equal(0, Run(Device, Plan()).Count);
        }

        public static void Couch()
        {
            TestAssert.Equal(ReviewStatusCodes.Variation, One(Table));
            TestAssert.Equal(ReviewStatusCodes.Pass, One(Table, p => p.StructureIds.Add("CouchSurface")));
            TestAssert.Equal(ReviewStatusCodes.Pass, One(Table, p => { p.StructureIds.Add("Board"); p.SupportStructureIds.Add("Board"); }));
            TestAssert.Equal(ReviewStatusCodes.NotEvaluated, One(Table, p => p.StructureIds = null));
            TestAssert.Equal(0, Run(Table, Plan(p => p.HasArcModulatedBeam = false)).Count);
        }

        private static ReviewCheckRow Appointment(string csv, Action<LocalPlanObservation> change = null, double ageHours = 0.5, Encoding encoding = null, string json = Visit)
        {
            string file = Path.Combine(Path.GetTempPath(), "clearplan-visits-" + Guid.NewGuid().ToString("N") + ".csv");
            try
            {
                if (csv != null) { File.WriteAllText(file, csv, encoding ?? new UTF8Encoding(false)); File.SetLastWriteTime(file, Now.AddHours(-ageHours)); }
                return Run(json, Plan(change), name => { TestAssert.Equal("visits.csv", name); return file; }).Single();
            }
            finally { File.Delete(file); }
        }

        public static void AppointmentMatchAndMismatch()
        {
            const string head = "Id;Start;Machine\n";
            TestAssert.Equal(ReviewStatusCodes.Pass, Appointment(head + "SYN-0815;2026-01-16 08:00;linac 1\n").Status);
            TestAssert.Equal(ReviewStatusCodes.Fail, Appointment(head + "SYN-0815;2026-01-16 08:00;Linac 2\n").Status);
            // Past appointments and other patients do not count; the earliest upcoming one decides, whatever the row order.
            TestAssert.Equal(ReviewStatusCodes.Fail, Appointment(head + "SYN-0815;2026-01-20 08:00;Linac 1\nSYN-0815;2026-01-14 08:00;Linac 1\nSYN-08;2026-01-15 09:00;Linac 1\nSYN-0815;2026-01-16 08:00;Linac 2\n").Status);
            TestAssert.Equal(ReviewStatusCodes.Pass, Appointment(head + "SYN-0815;2026-01-15 08:00;Linac 1\nSYN-0815;2026-01-16 08:00;Linac 2\n").Status);
            TestAssert.Equal(ReviewStatusCodes.Pass, Appointment("Note;Machine;Id;Start\n\"a;b\";\"Linac 1\";SYN-0815;2026-01-16 08:00\n", encoding: Encoding.Unicode).Status);
            TestAssert.Equal(ReviewStatusCodes.Fail, Appointment(head + "SYN-0815;2026-01-16 08:00;Linac 1\n", p => p.TreatmentUnits = new List<string> { "UNIT_B" }).Status);
        }

        public static void AppointmentGapsNeverPass()
        {
            const string good = "Id;Start;Machine\nSYN-0815;2026-01-16 08:00;Linac 1\n";
            TestAssert.Equal(ReviewStatusCodes.Pass, Appointment(good).Status);
            foreach (var row in new[] { Appointment(null), Appointment(good, ageHours: 1.5), Appointment(good.Replace("Machine", "Room")), Appointment(good.Replace("2026-01-16 08:00", "16.01.2026")),
                Appointment(good.Replace("SYN-0815", "SYN-1")), Appointment(good.Replace("2026-01-16", "2026-01-14")), Appointment(good.Replace("Linac 1", "")), Appointment(good + "SYN-0815;2026-01-16 08:00;Linac 2\n"),
                Appointment(good + "SYN-0815;soon;Linac 2\n"), Appointment(good, p => p.PatientId = null), Appointment(good, p => p.TreatmentUnits.Add("UNIT_B")), Appointment(good, p => p.TreatmentUnits.Clear()) })
                TestAssert.Equal(ReviewStatusCodes.NotEvaluated, row.Status);
        }

        public static void AppointmentPreview()
        {
            Func<string, string[], string> rows = (machine, days) => string.Concat(days.Select(day => "SYN-0815;2026-01-" + day + ";" + machine + "\n"));
            Action<string, string> has = (text, part) => TestAssert.True(text.Contains(part), "'" + part + "' is missing in: " + text);
            const string head = "Id;Start;Machine\n";
            // Friday to Wednesday: the weekend is not a gap, Wednesday 21 is; two appointments on one day are one day.
            string plan = head + rows("Linac 1", new[] { "16 08:00", "19 08:00", "20 08:00", "20 14:30", "22 08:00", "14 08:00" });
            var row = Appointment(plan);
            TestAssert.Equal(ReviewStatusCodes.Pass, row.Status);
            has(row.Message, "Next: 2026-01-16 08:00"); has(row.Message, "Last in export: 2026-01-22 08:00");
            has(row.Message, "5 appointments on 4 days"); has(row.Message, "Weekdays without appointment in between: 1 (2026-01-21)");
            TestAssert.False(row.Message.Contains("another machine"), "All appointments are on the planned machine.");
            // A later change of machine keeps the status of the next appointment, but is named.
            row = Appointment(plan + rows("Linac 2", new[] { "23 08:00" }));
            TestAssert.Equal(ReviewStatusCodes.Pass, row.Status);
            has(row.Message, "Appointments on another machine: 1, first 2026-01-23 08:00");
            has(Appointment(head + rows("Linac 1", new[] { "16 08:00" })).Message, "Weekdays without appointment in between: 0.");
            has(Appointment(head + rows("Linac 2", new[] { "16 08:00", "19 08:00" })).Message, "Next: 2026-01-16 08:00");
            // Only the first five free days are listed.
            has(Appointment(head + rows("Linac 1", new[] { "16 08:00", "30 08:00" })).Message, "in between: 9 (2026-01-19, 2026-01-20, 2026-01-21, 2026-01-22, 2026-01-23, ...)");
        }

        public static void NoPatientIdInRows()
        {
            foreach (string csv in new[] { "Id;Start;Machine\nSYN-0815;2026-01-16 08:00;Linac 2\n", "Id;Start;Machine\n" })
            {
                var row = Appointment(csv);
                TestAssert.False((row.Message + row.ObservedValue + row.ExpectedValue).Contains("0815"), "Patient IDs must stay out of findings.");
            }
        }

        public static void Wiring()
        {
            var settings = new ClearPlanSettingsModel(); settings.Paths.LocalPlanRulesJsonPath = "Configuration/rules.json";
            var copy = new ClearPlanSettingsModel(); PathSettingsIni.Apply(copy, PathSettingsIni.Serialize(settings));
            TestAssert.Equal("Configuration/rules.json", copy.Paths.LocalPlanRulesJsonPath);
            ClearPlan.ConfigurationContentValidator.Validate("local-plan-rules", Encoding.UTF8.GetBytes(Gate), null);
            TestAssert.Throws<FormatException>(() => ClearPlan.ConfigurationContentValidator.Validate("local-plan-rules", Encoding.UTF8.GetBytes("{}"), null));
            // The inclusion policy must be able to switch each new check off and count it as disabled.
            foreach (string code in new[] { LocalPlanRules.AppointmentCode, LocalPlanRules.GatingCode, LocalPlanRules.ImplantCode, LocalPlanRules.CouchCode, LocalPlanRules.CtCode })
                TestAssert.Equal(code, PlanCheckSelectionConfiguration.BaseCheckCode(code + "-2"));
            string builder = File.ReadAllText(Path.Combine(Root(), "ClearPlan.Script/Review/EsapiReviewSnapshotBuilder.cs"));
            TestAssert.True(builder.IndexOf("EsapiLocalPlanRules.Build", StringComparison.Ordinal) < builder.IndexOf("checkSelection.Filter", StringComparison.Ordinal), "Local rules must run before the inclusion filter.");
        }
    }
}
