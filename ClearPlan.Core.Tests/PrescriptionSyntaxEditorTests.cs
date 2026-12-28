using System;
using System.IO;
using ClearPlan.Core.Localization;
using ClearPlan.Core.Review;
using ClearPlan.Core.Settings;
using ClearPlan.Presentation.ViewModels;

namespace ClearPlan.Core.Tests
{
    internal static class PrescriptionSyntaxEditorTests
    {
        public static void FormRoundTripKeepsTheRules()
        {
            var editor = new PrescriptionSyntaxEditorViewModel(PrescriptionSyntax.Default());
            TestAssert.Equal("optimal, opt, aim", editor.GoalWords); TestAssert.True(editor.MetricNames.Contains("MLD = Dmean"));
            TestAssert.Equal(PrescriptionSyntax.Default().ToJson(), editor.ToJson()); TestAssert.False(editor.IsDirty);
            editor.GoalWords = "opt.; Ziel"; editor.StructureNames = "Lens = Lens_L, Lens_R"; editor.UnitForBareV = "Gy"; editor.Rewrites = "^(\\d+) => D$1%\n"; TestAssert.True(editor.IsDirty);
            var saved = PrescriptionSyntax.Parse(editor.ToJson());
            TestAssert.Equal("opt|Ziel", string.Join("|", saved.GoalWords)); TestAssert.Equal("Gy", saved.UnitForBareV); TestAssert.Equal("D$1%", saved.Rewrites[0].Replacement); TestAssert.Equal("Lens_L, Lens_R", saved.StructureNames["Lens"]);
        }

        public static void TestFieldFollowsTheUnsavedForm()
        {
            using (ReviewLanguage.Scope("de"))
            {
                var editor = new PrescriptionSyntaxEditorViewModel(PrescriptionSyntax.Default()) { TestValue1 = "V20", TestValue2 = "30 %" };
                TestAssert.True(editor.TestResult.StartsWith("Nicht eindeutig", StringComparison.Ordinal));
                editor.UnitForBareV = "Gy"; TestAssert.Equal("V20Gy ≤ 30 %", editor.TestResult);
                editor.MetricNames = "MLD"; TestAssert.True(editor.TestResult.StartsWith("Schreibweise der Verschreibung", StringComparison.Ordinal), "An invalid form explains itself instead of testing old rules.");
                TestAssert.Throws<FormatException>(() => editor.ToJson());
            }
        }

        public static void SettingsPathIsRead()
        {
            var settings = new ClearPlanSettingsModel();
            string ini = Path.Combine("ClearPlan.Script", "Distribution", "settings.ini");
            TestAssert.True(File.ReadAllText(ini).Contains("PrescriptionSyntaxJsonPath=PrescriptionSyntax.json"));
            PathSettingsIni.Apply(settings, File.ReadAllText(ini));
            TestAssert.Equal("PrescriptionSyntax.json", settings.Paths.PrescriptionSyntaxJsonPath);
        }
    }
}
