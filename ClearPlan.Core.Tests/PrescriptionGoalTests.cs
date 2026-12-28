using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.Review;
using ClearPlan.Core.ReviewLog;

namespace ClearPlan.Core.Tests
{
    /// <summary>Limits of the linked ARIA prescription read as goals; anything ambiguous stays visible but unevaluated.</summary>
    internal static class PrescriptionGoalTests
    {
        public static void MetricsShareOneSpelling()
        {
            Metric("D95%", "D 95.0 %"); Metric("D95%", "D95%[Gy]"); Metric("D95%", "d95,0%");
            Metric("D0.1cm3", "D0.1cc[Gy]"); Metric("D0.1cm3", "D 0,1 cm³"); Metric("D0.1cm3", "D0.10ccm");
            Metric("V20Gy", "V 20.00 Gy"); Metric("V20Gy", "V20Gy[%]"); Metric("V20Gy", "V2000cGy");
            Metric("V95%", "V95%[%]");
            Metric("Dmax", "Max[Gy]"); Metric("Dmax", "D max"); Metric("Dmean", "Mean[Gy]"); Metric("Dmean", "MLD"); Metric("Dmin", "Dmin");
            foreach (string unclear in new[] { "", null, "V20", "CV20Gy[cc]", "V5-10Gy", "R50", "D95" })
            {
                GoalMetric metric;
                TestAssert.False(GoalMetric.TryParse(unclear, out metric), "Must not guess: " + unclear);
            }
        }

        public static void TypedLimitsAreRead()
        {
            Expect(Read(Oar("Rectum", "MaximumDose", "75", "Gy")), "Dmax", "<=", 75, null, "Gy");
            Expect(Read(Oar("Lung", "MaximumMeanDose", "2000", "cGy")), "Dmean", "<=", 20, null, "Gy");
            Expect(Read(Oar("Lung", "MaximumDvhDose", "20", "Gy", "30", "%")), "D30%", "<=", 20, null, "Gy");
            Expect(Read(Oar("Cord", "MaximumDvhDose", "0,1", "cc", "45", "Gy")), "D0.1cm3", "<=", 45, null, "Gy");
        }

        public static void EveryMetricIsMeasuredInTheUnitOfItsLimit()
        {
            var asked = new List<string>();
            var dose = new PrescriptionDoseReader
            {
                DoseAtVolumeGy = (volume, relative) => { asked.Add("D" + volume + (relative ? "%" : "cm3")); return 57; },
                VolumeAtDoseGy = (gray, relative) => { asked.Add("V" + gray + "Gy" + (relative ? "%" : "cm3")); return 12.5; },
                StatisticGy = kind => { asked.Add(kind); return 40; }
            };
            TestAssert.Equal<double?>(57, PrescriptionGoalMeasure.Evaluate(Read(Oar("Cord", "MaximumDvhDose", "45", "Gy", "0.1", "cc")), dose));
            TestAssert.Equal<double?>(57, PrescriptionGoalMeasure.Evaluate(Read(new PrescriptionLimit { Structure = "PTV_60", IsTarget = true, Type = "MinimumDvhDose",
                Value1 = "95", Unit1 = "%", Value2 = "98", Unit2 = "%", TargetDoseGy = 60 }), dose));
            TestAssert.Equal<double?>(40, PrescriptionGoalMeasure.Evaluate(Read(Oar("Lung", "MaximumMeanDose", "20", "Gy")), dose));
            TestAssert.Equal<double?>(12.5, PrescriptionGoalMeasure.Evaluate(new PrescriptionGoal { Metric = Parsed("V20Gy"), Unit = "%" }, dose));
            TestAssert.Equal<double?>(12.5, PrescriptionGoalMeasure.Evaluate(new PrescriptionGoal { Metric = Parsed("V95%"), Unit = "cm3", ReferenceDoseGy = 60 }, dose));
            TestAssert.Equal("D0.1cm3|D98%|Dmean|V20Gy%|V57Gycm3", string.Join("|", asked).Replace(',', '.'));
            TestAssert.False(PrescriptionGoalMeasure.Evaluate(new PrescriptionGoal { Metric = Parsed("V95%"), Unit = "%" }, dose).HasValue, "Percent of an unknown dose is not measured.");
            dose.StatisticGy = kind => double.NaN;
            TestAssert.False(PrescriptionGoalMeasure.Evaluate(Read(Oar("Lung", "MaximumMeanDose", "20", "Gy")), dose).HasValue);
        }

        private static GoalMetric Parsed(string text) { GoalMetric metric; TestAssert.True(GoalMetric.TryParse(text, out metric)); return metric; }

        /// <summary>Unfilled template rows arrive from Eclipse as constraints without any value; they are no limits.</summary>
        public static void EmptyTemplateRowsAreNoLimits()
        {
            var goals = PrescriptionGoalReader.Read(new[] { Oar("Heart", "MaximumDose", "", ""), Oar("Heart", "MaximumMeanDose", null, " "), Oar("Heart", "MaximumDose", "", "Gy"), Oar("Heart", "MaximumMeanDose", "20", "Gy") });
            TestAssert.Equal(1, goals.Count);
            Expect(goals[0], "Dmean", "<=", 20, null, "Gy");
        }

        public static void LevelWordMayFollowTheLimit()
        {
            // The level word may stand in the second text field, behind the limit.
            var second = PrescriptionGoalReader.Read(new[] { Free("Lung", "V20Gy", "30 % (max.)"), Free("Lung", "V20Gy", "20 % (opt.)") });
            TestAssert.Equal(1, second.Count); TestAssert.True(second[0].Goal == 20 && second[0].Variation == 30 && second[0].Unclear == null, second[0].Unclear);
            TestAssert.True(PrescriptionGoalReader.Read(new[] { Free("Lung", "V20Gy opt", "30 % (max.)") }).Single().Unclear != null, "Contradicting words are not resolved by a guess.");
            var goals = PrescriptionGoalReader.Read(new[] { Oar("Parotid", "FreeText", "Dmean < 20 Gy (opt.)", ""), Oar("Parotid", "FreeText", "Dmean < 26 Gy max", "") });
            TestAssert.Equal(1, goals.Count);
            Expect(goals[0], "Dmean", "<", 20, 26, "Gy");
        }

        public static void TargetPercentRefersToItsOwnPrescribedDose()
        {
            var target = new PrescriptionLimit { Structure = "PTV_60", IsTarget = true, Type = "MinimumDvhDose", Value1 = "95", Unit1 = "%", Value2 = "98", Unit2 = "%", TargetDoseGy = 60 };
            var goal = Read(target);
            Expect(goal, "D98%", ">=", 57, null, "Gy");
            TestAssert.Equal<double?>(60, goal.ReferenceDoseGy);
            Expect(Read(new PrescriptionLimit { Structure = "PTV_50", IsTarget = true, Type = "FreeText", Value1 = "V95%", Value2 = ">= 98 %", TargetDoseGy = 50 }), "V47.5Gy", ">=", 98, null, "%");
            target.TargetDoseGy = null;
            TestAssert.NotNull(Read(target).Unclear, "Percent without a known target dose is not evaluated.");
            TestAssert.NotNull(Read(Oar("Rectum", "MaximumDose", "100", "%")).Unclear, "Percent at an organ has no defined dose reference.");
        }

        public static void FreeTextIsReadInEitherFieldOrder()
        {
            Expect(Read(Free("Lung", "V20Gy", "30%")), "V20Gy", "<=", 30, null, "%");
            Expect(Read(Free("Lung", "30%", "V20Gy")), "V20Gy", "<=", 30, null, "%");
            Expect(Read(Free("Bowel", "V45 Gy", "195 cc")), "V45Gy", "<=", 195, null, "cm3");
            Expect(Read(Free("Heart", "Dmean", "< 5 Gy")), "Dmean", "<", 5, null, "Gy");
            Expect(Read(Free("Heart", "Dmean < 5Gy", "")), "Dmean", "<", 5, null, "Gy");
            // D30% <= 20 Gy and V20Gy <= 30 % are the same statement, so a bare volume next to a dose is unambiguous.
            Expect(Read(Free("Lung", "30%", "20Gy")), "D30%", "<=", 20, null, "Gy");
        }

        public static void AmbiguousFreeTextStaysUnevaluated()
        {
            foreach (var pair in new[] { new[] { "V20", "30%" }, new[] { "V20Gy", "30" }, new[] { "V20Gy", "30Gy" }, new[] { "V5-10Gy", "30%" },
                new[] { "V20Gy male", "30%" }, new[] { "D2cm³ (alt)", "50Gy" }, new[] { "so niedrig wie möglich", "" }, new[] { "D2cm³", "5cc" } })
            {
                var goal = Read(Free("Organ", pair[0], pair[1]));
                TestAssert.NotNull(goal.Unclear, "Must stay unevaluated: " + pair[0] + " | " + pair[1]);
                TestAssert.Equal(null, goal.Goal);
                TestAssert.True(goal.Wording.Contains(pair[0]), "The original wording stays visible.");
            }
        }

        public static void OptimalAndMaximalBecomeGoalAndVariation()
        {
            var goals = PrescriptionGoalReader.Read(new[]
            {
                Free("Brainstem (1)", "D0.1cm³ max.", "54Gy"), Free("Brainstem (1)", "D0.1cm³ opt.", "50Gy"),
                Free("Parotid_L", "Dmean (opt)", "20Gy"), Free("Parotid_L", "Dmean (max).", "26Gy"),
                Free("Lung", "V20Gy", "30%"), Free("Lung", "V20Gy", "35%")
            });
            TestAssert.Equal(3, goals.Count);
            Expect(goals[0], "D0.1cm3", "<=", 50, 54, "Gy");
            TestAssert.Equal("Brainstem", goals[0].Structure); TestAssert.Equal("P1", goals[0].Priority);
            Expect(goals[1], "Dmean", "<=", 20, 26, "Gy");
            Expect(goals[2], "V20Gy", "<=", 30, 35, "%");
            TestAssert.Equal(null, goals[2].Priority);
        }

        public static void LevelWordMayStandInTheOrganName()
        {
            var goals = PrescriptionGoalReader.Read(new[] { Oar("Bladder (2) optimal", "MaximumDose", "60", "Gy"), Oar("Bladder maximal", "MaximumDose", "65", "Gy") });
            TestAssert.Equal(1, goals.Count, "Both rows describe the bladder."); TestAssert.Equal("Bladder", goals[0].Structure); TestAssert.Equal("P2", goals[0].Priority);
            TestAssert.Equal<double?>(60, goals[0].Goal); TestAssert.Equal<double?>(65, goals[0].Variation);
            TestAssert.Equal("Climax", Read(Oar("Climax", "MaximumDose", "60", "Gy")).Structure, "Part of a word is no level.");
            TestAssert.Equal("PTV opt", Read(new PrescriptionLimit { Structure = "PTV opt", IsTarget = true, TargetDoseGy = 60, Type = "MaximumDose", Value1 = "60", Unit1 = "Gy" }).Structure, "A target name is never shortened.");
        }
        public static void LocalOrganNamesPointToPlanStructures()
        {
            var syntax = PrescriptionSyntax.Default(); syntax.StructureNames["lens"] = "Lens_L, Lens_R"; syntax.StructureNames["Myelon"] = "SpinalCord"; syntax.Validate();
            syntax = PrescriptionSyntax.Parse(syntax.ToJson());
            var goals = PrescriptionGoalReader.Read(new[] { Oar("Lens (2)", "MaximumDose", "6", "Gy"), Oar("Myelon", "MaximumDose", "45", "Gy"), Oar("Heart", "MaximumDose", "40", "Gy") }, syntax);
            TestAssert.Equal("Lens>Lens_L,Lens>Lens_R,Myelon>SpinalCord,Heart>Heart", string.Join(",", goals.Select(goal => goal.Structure + ">" + goal.PlanStructure)));
            var context = Context(5); context.ResolveStructure = name => name == "Lens_R" ? null : name;
            var rows = PrescriptionGoalRows.Create(goals, context);
            TestAssert.Equal("Lens_L,,SpinalCord,Heart", string.Join(",", rows.Select(row => row.ResolvedStructureId)), "A side that is missing in the plan stays open.");
            TestAssert.Equal(4, rows.Select(row => row.StableId).Distinct().Count()); TestAssert.Equal("Lens", rows[0].TemplateStructure);
            syntax.StructureNames["Lens"] = " "; TestAssert.Throws<System.FormatException>(() => syntax.Validate());
        }
        public static void ContradictoryLimitsAreNotEvaluated()
        {
            var contradictory = PrescriptionGoalReader.Read(new[] { Free("Lung", "Dmean opt.", "20Gy"), Free("Lung", "Dmean max.", "15Gy") });
            TestAssert.Equal(1, contradictory.Count); TestAssert.NotNull(contradictory[0].Unclear);
            var three = PrescriptionGoalReader.Read(new[] { Free("Lung", "Dmean", "20Gy"), Free("Lung", "Dmean", "15Gy"), Free("Lung", "Dmean", "10Gy") });
            TestAssert.Equal(1, three.Count); TestAssert.NotNull(three[0].Unclear);
            var same = PrescriptionGoalReader.Read(new[] { Free("Lung", "Dmean", "20Gy"), Oar("Lung", "MaximumMeanDose", "20", "Gy") });
            TestAssert.Equal(1, same.Count, "The same limit written twice is one goal."); TestAssert.Equal(null, same[0].Variation);
        }

        public static void RowsAreEvaluatedAgainstGoalAndVariation()
        {
            var goals = PrescriptionGoalReader.Read(new[] { Free("Cord", "D0.1cm³ opt.", "45Gy"), Free("Cord", "D0.1cm³ max.", "50Gy") });
            foreach (var expected in new[] { new KeyValuePair<double, string>(45, "pass"), new KeyValuePair<double, string>(45.01, "variation"),
                new KeyValuePair<double, string>(50, "variation"), new KeyValuePair<double, string>(50.01, "fail") })
            {
                var row = PrescriptionGoalRows.Create(goals, Context(expected.Key)).Single();
                TestAssert.Equal(expected.Value, row.Status, "Achieved " + expected.Key);
                TestAssert.Equal<double?>(expected.Key, row.AchievedValue);
            }
            var one = PrescriptionGoalRows.Create(goals, Context(40)).Single();
            TestAssert.True(one.StableId.StartsWith("rx-goal-", System.StringComparison.Ordinal));
            TestAssert.Equal("SpinalCord", one.ResolvedStructureId); TestAssert.Equal("Cord", one.TemplateStructure);
            TestAssert.Equal(ReviewGoalPresentation.PrescriptionKind, ReviewGoalPresentation.SourceKind(one.SourceLabel, one.StableId));
            TestAssert.Equal("prescription_goal", ReviewLogRecordBuilder.SourceKind(one.SourceLabel));
        }

        public static void RowsStayOpenWithoutAReliableBasis()
        {
            var goals = PrescriptionGoalReader.Read(new[] { Free("Cord", "Dmax", "45Gy") });
            var context = Context(40); context.PlanFractions = 5;
            NotEvaluated(PrescriptionGoalRows.Create(goals, context).Single(), "Fraktion");
            context = Context(40); context.PrescriptionFractions = null;
            NotEvaluated(PrescriptionGoalRows.Create(goals, context).Single(), "Fraktion");
            context = Context(40); context.DoseValid = false;
            NotEvaluated(PrescriptionGoalRows.Create(goals, context).Single(), "Dosis");
            context = Context(40); context.ResolveStructure = name => null;
            var unmatched = PrescriptionGoalRows.Create(goals, context).Single();
            NotEvaluated(unmatched, "zugeordnet"); TestAssert.Equal(string.Empty, unmatched.ResolvedStructureId);
            context = Context(40); context.Measure = (id, goal) => null;
            NotEvaluated(PrescriptionGoalRows.Create(goals, context).Single(), "Istwert");
        }

        public static void UnclearRowKeepsItsWordingAndPassesValidation()
        {
            var row = PrescriptionGoalRows.Create(PrescriptionGoalReader.Read(new[] { Free("Bowel", "V20", "30%"), Free("Bowel", "ALARA /x", "") }), Context(1));
            TestAssert.Equal(2, row.Count);
            TestAssert.Equal(ReviewUnitCodes.Text, row[0].Unit); TestAssert.Equal(null, row[0].Goal);
            TestAssert.Equal("V20 · 30%", row[0].Objective);
            TestAssert.True(PrescriptionGoalRows.IsWordingOnly(row[0]));
            var snapshot = ClearPlan.Core.Simulation.SyntheticScenarioFactory.Create("mixed-review");
            snapshot.PqmRows.AddRange(row);
            TestAssert.True(ReviewSnapshotValidator.Validate(snapshot).IsValid, "Prescription rows must pass the publish-safe validation.");
        }

        private static PrescriptionGoalContext Context(double achieved)
        {
            return new PrescriptionGoalContext { PrescriptionLabel = "Rx", PlanFractions = 30, PrescriptionFractions = 30, DoseValid = true,
                ResolveStructure = name => name == "Cord" ? "SpinalCord" : name, Measure = (id, goal) => achieved };
        }

        private static void NotEvaluated(ReviewPqmRow row, string reason)
        {
            TestAssert.Equal(ReviewStatusCodes.NotEvaluated, row.Status); TestAssert.Equal(null, row.AchievedValue);
            TestAssert.True(row.Explanation.Contains(reason), "Reason expected (" + reason + "): " + row.Explanation);
        }

        private static void Metric(string expected, string text)
        {
            GoalMetric metric;
            TestAssert.True(GoalMetric.TryParse(text, out metric), "Not read: " + text); TestAssert.Equal(expected, metric.Key, text);
        }
        private static PrescriptionGoal Read(PrescriptionLimit limit) { return PrescriptionGoalReader.Read(new[] { limit }).Single(); }
        private static void Expect(PrescriptionGoal goal, string metric, string comparator, double value, double? variation, string unit)
        {
            TestAssert.Equal(null, goal.Unclear); TestAssert.Equal(metric, goal.Metric.Key); TestAssert.Equal(comparator, goal.Comparator);
            TestAssert.Equal<double?>(value, goal.Goal); TestAssert.Equal(variation, goal.Variation); TestAssert.Equal(unit, goal.Unit);
        }
        private static PrescriptionLimit Oar(string structure, string type, string value1, string unit1, string value2 = "", string unit2 = "")
        { return new PrescriptionLimit { Structure = structure, Type = type, Value1 = value1, Unit1 = unit1, Value2 = value2, Unit2 = unit2 }; }
        private static PrescriptionLimit Free(string structure, string value1, string value2) { return Oar(structure, "FreeText", value1, "", value2); }
    }
}
