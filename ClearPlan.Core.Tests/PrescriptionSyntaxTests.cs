using System;
using System.IO;
using System.Linq;
using ClearPlan.Core.Localization;
using ClearPlan.Core.Review;

namespace ClearPlan.Core.Tests
{
    /// <summary>Departments write free-text prescription limits differently; the wording rules are a local setting.</summary>
    internal static class PrescriptionSyntaxTests
    {
        public static void ShippedFileEqualsTheBuiltInRules()
        {
            string shipped = File.ReadAllText(Path.Combine("ClearPlan.Script", "Distribution", "PrescriptionSyntax.json"));
            TestAssert.Equal(PrescriptionSyntax.Default().ToJson(), PrescriptionSyntax.Parse(shipped).ToJson(), "Missing file and shipped file must behave the same.");
        }

        public static void LevelWordsAreConfigurable()
        {
            var syntax = PrescriptionSyntax.Default();
            syntax.GoalWords.Add("Ziel"); syntax.VariationWords.Add("tolerabel");
            var goal = Read(syntax, new PrescriptionLimit { Structure = "Bowel", Type = "FreeText", Value1 = "D2cm3 Ziel", Value2 = "50 Gy" },
                new PrescriptionLimit { Structure = "Bowel", Type = "FreeText", Value1 = "D2cm3 (tolerabel)", Value2 = "54 Gy" });
            TestAssert.Equal<double?>(50, goal.Goal); TestAssert.Equal<double?>(54, goal.Variation);
            TestAssert.NotNull(Read(PrescriptionSyntax.Default(), new PrescriptionLimit { Structure = "Bowel", Type = "FreeText", Value1 = "D2cm3 Ziel", Value2 = "50 Gy" }).Unclear, "Unknown words are never guessed.");
        }

        public static void MissingUnitsAndNamesCanBeFixedLocally()
        {
            var limit = new PrescriptionLimit { Structure = "Lung", Type = "FreeText", Value1 = "V20", Value2 = "30 %" };
            TestAssert.NotNull(Read(PrescriptionSyntax.Default(), limit).Unclear, "V20 may mean Gy or percent.");
            var syntax = PrescriptionSyntax.Default(); syntax.UnitForBareV = "Gy"; syntax.UnitForBareD = "%"; syntax.MetricNames["mittlere Dosis"] = "Dmean"; syntax.IgnoredWords.Add("alt");
            TestAssert.Equal("V20Gy", Read(syntax, limit).Metric.Key);
            TestAssert.Equal("D95%", Read(syntax, new PrescriptionLimit { Structure = "X", Type = "FreeText", Value1 = "D95", Value2 = "30 Gy" }).Metric.Key);
            TestAssert.Equal("Dmean", Read(syntax, new PrescriptionLimit { Structure = "X", Type = "FreeText", Value1 = "Mittlere Dosis (alt)", Value2 = "30 Gy" }).Metric.Key);
        }

        public static void OperatorRuleCanBeStrict()
        {
            var limit = new PrescriptionLimit { Structure = "Lung", Type = "FreeText", Value1 = "V20Gy", Value2 = "30 %" };
            TestAssert.Equal("<=", Read(PrescriptionSyntax.Default(), limit).Comparator);
            var syntax = PrescriptionSyntax.Default(); syntax.OrganLimitNeedsOperator = true;
            TestAssert.NotNull(Read(syntax, limit).Unclear); limit.Value2 = "< 30 %"; TestAssert.Equal("<", Read(syntax, limit).Comparator);
        }

        public static void RewriteRulesTranslateHouseStyle()
        {
            var syntax = PrescriptionSyntax.Default();
            syntax.Rewrites.Add(new PrescriptionRewrite { Pattern = @"^höchstens (\d+) Prozent über (\d+) Gy$", Replacement = "V$2Gy <= $1 %" });
            var goal = Read(syntax, new PrescriptionLimit { Structure = "Lung", Type = "FreeText", Value1 = "höchstens 30 Prozent über 20 Gy" });
            TestAssert.Equal("V20Gy", goal.Metric.Key); TestAssert.Equal<double?>(30, goal.Goal);
            TestAssert.True(goal.Wording.Contains("höchstens 30 Prozent"), "The report keeps the original wording.");
        }

        public static void TypedLimitsIgnoreTheSyntax()
        {
            var syntax = PrescriptionSyntax.Default(); syntax.OrganLimitNeedsOperator = true; syntax.GoalWords.Clear(); syntax.VariationWords.Clear();
            TestAssert.Equal<double?>(45, Read(syntax, new PrescriptionLimit { Structure = "Cord", Type = "MaximumDose", Value1 = "45", Unit1 = "Gy" }).Goal);
        }

        public static void InvalidFilesAreRefusedWithAReason()
        {
            foreach (string json in new[] { "", "{", "{\"schemaVersion\":2}", "{\"schemaVersion\":1,\"unknown\":1}", "{\"schemaVersion\":1,\"unitForBareV\":\"kg\"}",
                "{\"schemaVersion\":1,\"goalWords\":[\"max\"],\"variationWords\":[\"max\"]}", "{\"schemaVersion\":1,\"metricNames\":{\"MLD\":\"Quatsch\"}}",
                "{\"schemaVersion\":1,\"rewrites\":[{\"pattern\":\"(\",\"replacement\":\"x\"}]}" })
                TestAssert.Throws<FormatException>(() => PrescriptionSyntax.Parse(json));
            string message;
            TestAssert.Equal(PrescriptionSyntax.Default().ToJson(), PrescriptionSyntax.Load(null, out message).ToJson()); TestAssert.Equal(null, message);
            string path = Path.GetTempFileName();
            try { File.WriteAllText(path, "{"); PrescriptionSyntax.Load(path, out message); TestAssert.True(message != null, "A broken file must be reported, not silently replaced."); }
            finally { File.Delete(path); }
        }

        public static void TestFieldExplainsTheReading()
        {
            using (ReviewLanguage.Scope("de"))
            {
                TestAssert.Equal("D2cm3 ≤ 50 Gy · zulässige Variation", PrescriptionGoalReader.Explain("D2ccm (max.)", "50 Gy", PrescriptionSyntax.Default()));
                TestAssert.Equal("V20Gy ≤ 30 %", PrescriptionGoalReader.Explain("V20Gy < = 30%".Replace("< =", "<="), "", PrescriptionSyntax.Default()));
                TestAssert.True(PrescriptionGoalReader.Explain("V20", "30 %", PrescriptionSyntax.Default()).StartsWith("Nicht eindeutig", StringComparison.Ordinal));
            }
            using (ReviewLanguage.Scope("en")) TestAssert.Equal("D2cm3 ≤ 50 Gy · goal", PrescriptionGoalReader.Explain("D2cc opt.", "50 Gy", PrescriptionSyntax.Default()));
        }

        private static PrescriptionGoal Read(PrescriptionSyntax syntax, params PrescriptionLimit[] limits) { return PrescriptionGoalReader.Read(limits, syntax).Single(); }
    }
}
