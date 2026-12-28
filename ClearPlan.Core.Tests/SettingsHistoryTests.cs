using System;
using System.IO;
using System.Linq;
using System.Text;
using ClearPlan.Core.Configuration;
using ClearPlan.Core.Localization;

namespace ClearPlan.Core.Tests
{
    internal static class SettingsHistoryTests
    {
        public static void SavingKeepsTheFormerFileAsVersionAndActivatesTheNewOne()
        {
            InFolder(root =>
            {
                string external = Path.Combine(root, "rules.json"); File.WriteAllText(external, "{\"a\":1}"); string active = external;
                var vm = Workspace(root, () => active, path => active = path);
                TestAssert.Equal("{\"a\":1}", vm.StartText(), "Editing starts from the file in use, not from an empty page.");
                TestAssert.True(vm.SaveText("{\"a\":2}", null), vm.StatusMessage);
                TestAssert.Equal(2, vm.Versions.Count, "The file used so far is kept as first version.");
                TestAssert.Equal("{\"a\":2}", File.ReadAllText(active)); TestAssert.Equal("{\"a\":1}", File.ReadAllText(external), "The original is never changed.");
                TestAssert.True(vm.SaveText("{\"a\":2}", null)); TestAssert.Equal(2, vm.Versions.Count, "Saving without a change adds nothing.");
                vm.SelectedVersion = vm.Versions.Last(); TestAssert.Equal("{\"a\":1}", vm.SelectedVersionText());
                TestAssert.True(vm.RestoreSelected()); TestAssert.Equal(3, vm.Versions.Count); TestAssert.Equal("{\"a\":1}", File.ReadAllText(active));
            });
        }

        public static void FirstSaveStartsFromTheShippedExample()
        {
            InFolder(root =>
            {
                string active = string.Empty; var vm = Workspace(root, () => active, path => active = path);
                vm.SelectedEntry.Example = () => "{\"example\":true}";
                TestAssert.Equal("{\"example\":true}", vm.StartText()); TestAssert.True(vm.Cards.Single().State.Contains("Standard"));
                TestAssert.True(vm.SaveText("{\"example\":false}", "Erstfassung")); TestAssert.Equal(1, vm.Versions.Count); TestAssert.Equal("Erstfassung", vm.Versions[0].ChangeReason);
                TestAssert.True(vm.Cards.Single().State.Contains("Version 1"));
            });
        }

        public static void ExportAndImportMoveOneAreaToAnotherComputer()
        {
            InFolder(root =>
            {
                string first = string.Empty, second = string.Empty, file = Path.Combine(root, "export.json");
                var a = Workspace(Path.Combine(root, "a"), () => first, path => first = path); a.SaveText("{\"a\":7}", null); TestAssert.True(a.Export(file), a.StatusMessage);
                var b = Workspace(Path.Combine(root, "b"), () => second, path => second = path); TestAssert.True(b.ImportFile(file), b.StatusMessage);
                TestAssert.Equal("{\"a\":7}", File.ReadAllText(second)); File.WriteAllText(file, "broken"); TestAssert.False(b.ImportFile(file)); TestAssert.Equal(1, b.Versions.Count);
            });
        }

        public static void ExcelTemplateCanBeSavedWithoutTouchingTheFileInUse()
        {
            InFolder(root =>
            {
                string active = string.Empty, template = Path.Combine(root, "template.xlsx"), target = Path.Combine(root, "mine.xlsx"); File.WriteAllText(template, "x");
                var vm = Workspace(root, () => active, path => active = path); TestAssert.False(vm.Cards.Single().HasTemplateFile);
                vm.SelectedEntry.TemplateFile = () => template; TestAssert.True(vm.Cards.Single().HasTemplateFile);
                TestAssert.True(vm.SaveTemplate(target), vm.StatusMessage); TestAssert.Equal("x", File.ReadAllText(target)); TestAssert.Equal(string.Empty, active);
                TestAssert.False(vm.SaveTemplate(template), "The shipped template is never overwritten."); TestAssert.Equal("x", File.ReadAllText(template));
            });
        }

        public static void TableAssignmentIsAutomaticUntilTheClinicChooses()
        {
            var old = Newtonsoft.Json.JsonConvert.DeserializeObject<ClearPlan.Core.Settings.ConstraintSourceOptions>("{\"mode\":\"Excel\"}");
            TestAssert.Equal(ClearPlan.Core.Constraints.ConstraintTableAssignment.Automatic, old.TableAssignment, "Older settings keep their behavior.");
            old.TableAssignment = ClearPlan.Core.Constraints.ConstraintTableAssignment.CtProtocol; string json = Newtonsoft.Json.JsonConvert.SerializeObject(old);
            TestAssert.True(json.Contains("\"CtProtocol\""), json);
        }

        public static void SettingsWithoutOwnFileAreRecordedWithBothStates()
        {
            InFolder(root =>
            {
                string active = string.Empty; var vm = Workspace(root, () => active, path => active = path);
                vm.Record("rules", "{\"a\":1}", "{\"a\":2}", null); vm.Record("rules", "{\"a\":2}", "{\"a\":3}", null);
                TestAssert.Equal(3, vm.Versions.Count, "First former state, then each new one."); TestAssert.Equal(string.Empty, active, "Recording does not activate anything.");
            });
        }

        public static void FormShowsEveryValueAndWritesTheSameJson()
        {
            const string json = "{\"schemaVersion\":1,\"gating\":{\"enabled\":false,\"nameContains\":[\"4D\",\"avg\"]},\"rules\":[{\"id\":\"x\",\"percent\":95.5,\"note\":null,\"limits\":[1,2.5]}]}";
            var form = JsonForm.Parse(json);
            TestAssert.Equal(json, form.ToJson(), "Untouched values keep their exact form.");
            TestAssert.False(form.Nodes.Any(node => node.Name == "schemaVersion"), "Technical fields are kept but not shown.");
            var gating = form.Nodes.Single(node => node.Name == "gating"); gating.Children.Single(node => node.Name == "enabled").Flag = true;
            gating.Children.Single(node => node.Name == "nameContains").Text = "4D, average"; var rules = form.Nodes.Single(node => node.Name == "rules");
            rules.Children[0].Children.Single(node => node.Name == "percent").Text = "97,5"; rules.Add(); rules.Children[1].Children.Single(node => node.Name == "id").Text = "y";
            string changed = form.ToJson();
            TestAssert.True(changed.Contains("\"enabled\":true") && changed.Contains("[\"4D\",\"average\"]") && changed.Contains("97.5") && changed.Contains("\"id\":\"y\""), changed);
            rules.Children[0].Remove(); TestAssert.False(form.ToJson().Contains("97.5,\"note\":null,\"limits\":[1,2.5]},{"));
            rules.Children[0].Children.Single(node => node.Name == "percent").Text = "viel"; TestAssert.Throws<FormatException>(() => form.ToJson());
        }

        public static void SettingsWindowsSpeakEnglishThroughout()
        {
            using (ReviewLanguage.Scope("en"))
            {
                foreach (string german in new[] { "Übersicht", "Allgemein", "Bearbeiten …", "Verlauf …", "Speichern", "Als JSON anzeigen", "Bemerkung (freiwillig)", "Diesen Stand zurückholen", "Standard, noch nichts geändert",
                    "Allgemein und Anzeige", "Ziele und Verschreibung", "Prüfungen", "Maschine und Kollision", "Bisheriger Stand", "Gespeichert. Der bisherige Stand liegt im Verlauf." })
                    TestAssert.True(ReviewLanguage.Text(german) != german, german);
                TestAssert.Equal("Appointment list (CSV)", JsonFormLabels.For("csvPath"));
                TestAssert.Equal("Highest photon energy [MV]", JsonFormLabels.For("maximumPhotonEnergyMv"));
                TestAssert.Equal("Color", JsonFormLabels.For("colorHex"));
            }
        }

        public static void EmptyListCanBeFilledFromItsTemplate()
        {
            var form = JsonForm.Parse("{\"combinations\":[]}", "{\"combinations\":[{\"id\":\"\",\"enabled\":true}]}");
            var list = form.Nodes.Single(); TestAssert.True(list.CanAdd); list.Add(); list.Children[0].Children[0].Text = "CT-1";
            TestAssert.Equal("{\"combinations\":[{\"id\":\"CT-1\",\"enabled\":true}]}", form.ToJson());
        }

        private static ConfigurationWorkspaceViewModel Workspace(string root, Func<string> path, Action<string> activate)
        {
            var entry = new ConfigurationEntryViewModel { Key = "rules", Title = "Rules", Extension = ".json", SourcePath = path,
                Validate = bytes => { if (!Encoding.UTF8.GetString(bytes).StartsWith("{")) throw new FormatException("Kein JSON."); } };
            return new ConfigurationWorkspaceViewModel(Path.Combine(root, "Configuration"), new[] { entry }, (key, file) => activate(file));
        }

        private static void InFolder(Action<string> test)
        {
            string root = Path.Combine(Path.GetTempPath(), "clearplan-settings-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(root);
            try { test(root); } finally { Directory.Delete(root, true); }
        }
    }
}
