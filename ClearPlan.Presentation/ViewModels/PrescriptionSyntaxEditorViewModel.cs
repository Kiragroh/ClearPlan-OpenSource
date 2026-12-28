using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using ClearPlan.Core.Localization;
using ClearPlan.Core.Review;

namespace ClearPlan.Presentation.ViewModels
{
    /// <summary>Form for the wording rules of free-text prescription limits, with a field to try a text.</summary>
    public sealed class PrescriptionSyntaxEditorViewModel : INotifyPropertyChanged
    {
        private readonly string original;
        private string goalWords, variationWords, ignoredWords, metricNames, structureNames, unitForBareV, unitForBareD, rewrites, testValue1 = "V20Gy", testValue2 = "30 % (max.)";
        private bool organLimitNeedsOperator;

        public PrescriptionSyntaxEditorViewModel(PrescriptionSyntax syntax, string message = null)
        {
            syntax = (syntax ?? PrescriptionSyntax.Default()).Clone(); syntax.Validate();
            goalWords = string.Join(", ", syntax.GoalWords); variationWords = string.Join(", ", syntax.VariationWords); ignoredWords = string.Join(", ", syntax.IgnoredWords);
            metricNames = string.Join(Environment.NewLine, syntax.MetricNames.Select(pair => pair.Key + " = " + pair.Value));
            structureNames = string.Join(Environment.NewLine, syntax.StructureNames.Select(pair => pair.Key + " = " + pair.Value));
            unitForBareV = syntax.UnitForBareV; unitForBareD = syntax.UnitForBareD; organLimitNeedsOperator = syntax.OrganLimitNeedsOperator;
            rewrites = string.Join(Environment.NewLine, syntax.Rewrites.Select(rule => rule.Pattern + " => " + rule.Replacement));
            original = syntax.ToJson(); LoadMessage = ReviewLanguage.Text(message);
        }

        public string GoalWords { get { return goalWords; } set { Set(ref goalWords, value); } }
        public string VariationWords { get { return variationWords; } set { Set(ref variationWords, value); } }
        public string IgnoredWords { get { return ignoredWords; } set { Set(ref ignoredWords, value); } }
        /// <summary>One "name = metric" per line.</summary>
        public string MetricNames { get { return metricNames; } set { Set(ref metricNames, value); } }
        /// <summary>One "name = structure, structure" per line.</summary>
        public string StructureNames { get { return structureNames; } set { Set(ref structureNames, value); } }
        public string UnitForBareV { get { return unitForBareV; } set { Set(ref unitForBareV, value); } }
        public string UnitForBareD { get { return unitForBareD; } set { Set(ref unitForBareD, value); } }
        public bool OrganLimitNeedsOperator { get { return organLimitNeedsOperator; } set { organLimitNeedsOperator = value; Refresh(); } }
        /// <summary>One "pattern => replacement" per line.</summary>
        public string Rewrites { get { return rewrites; } set { Set(ref rewrites, value); } }
        public string TestValue1 { get { return testValue1; } set { Set(ref testValue1, value); } }
        public string TestValue2 { get { return testValue2; } set { Set(ref testValue2, value); } }
        public string LoadMessage { get; private set; }

        public IEnumerable<KeyValuePair<string, string>> UnitsForV { get { return Units("Gy", "%"); } }
        public IEnumerable<KeyValuePair<string, string>> UnitsForD { get { return Units("%", "cm3"); } }

        public string TestResult
        {
            get { try { return PrescriptionGoalReader.Explain(testValue1, testValue2, Build()); } catch (FormatException exception) { return ReviewLanguage.Display(exception.Message); } }
        }

        public bool IsDirty { get { try { return ToJson() != original; } catch (FormatException) { return true; } } }

        /// <exception cref="FormatException">The form contains an invalid entry.</exception>
        public string ToJson() { return Build().ToJson(); }

        private PrescriptionSyntax Build()
        {
            var syntax = new PrescriptionSyntax { SchemaVersion = 1, GoalWords = Words(goalWords), VariationWords = Words(variationWords), IgnoredWords = Words(ignoredWords),
                UnitForBareV = unitForBareV, UnitForBareD = unitForBareD, OrganLimitNeedsOperator = organLimitNeedsOperator };
            foreach (var pair in Pairs(metricNames, "=")) syntax.MetricNames[pair.Key] = pair.Value;
            foreach (var pair in Pairs(structureNames, "=")) syntax.StructureNames[pair.Key] = pair.Value;
            foreach (var pair in Pairs(rewrites, "=>")) syntax.Rewrites.Add(new PrescriptionRewrite { Pattern = pair.Key, Replacement = pair.Value });
            syntax.Validate();
            return syntax;
        }

        private static List<string> Words(string text) { return (text ?? string.Empty).Split(',', ';', '\n').Select(word => word.Trim()).Where(word => word.Length > 0).ToList(); }

        private static IEnumerable<KeyValuePair<string, string>> Pairs(string text, string separator)
        {
            foreach (string line in (text ?? string.Empty).Split('\n').Select(line => line.Trim()).Where(line => line.Length > 0))
            {
                int at = line.LastIndexOf(separator, StringComparison.Ordinal);
                if (at <= 0) throw new FormatException("Schreibweise der Verschreibung: Zeile braucht „" + separator + "“: " + line);
                yield return new KeyValuePair<string, string>(line.Substring(0, at).Trim(), line.Substring(at + separator.Length).Trim());
            }
        }

        private static IEnumerable<KeyValuePair<string, string>> Units(params string[] units)
        { return new[] { new KeyValuePair<string, string>("", ReviewLanguage.Label("nicht bewerten", "do not evaluate")) }.Concat(units.Select(unit => new KeyValuePair<string, string>(unit, unit))); }

        private void Set(ref string field, string value) { field = value ?? string.Empty; Refresh(); }

        private void Refresh()
        {
            var handler = PropertyChanged;
            if (handler != null) foreach (string name in new[] { "TestResult", "IsDirty" }) handler(this, new PropertyChangedEventArgs(name));
        }

        public event PropertyChangedEventHandler PropertyChanged;
    }
}
