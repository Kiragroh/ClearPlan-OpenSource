using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using ClearPlan.Core.Localization;

namespace ClearPlan.Core.Constraints
{
    /// <summary>
    /// Simple workbook: every sheet is one goal table. The lines above the goals say for which prescription, number of
    /// fractions or CT protocol it holds. Anything that cannot be read is named with sheet and cell and stops the import.
    /// </summary>
    internal static class GoalTableWorkbook
    {
        private static readonly Regex LimitPattern = new Regex(@"^\s*(<=|>=|≤|≥|<|>)\s*(\d+(?:[.,]\d+)?)\s*(Gy|%|cc|ccm|cm3|cm³)\s*$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex TolerancePattern = new Regex(@"^\s*(?:<=|>=|≤|≥|<|>)?\s*(\d+(?:[.,]\d+)?)\s*(Gy|%|cc|ccm|cm3|cm³)?\s*$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex MetricPattern = new Regex(@"^(Dmean|Dmax|Dmin|D\d+(\.\d+)?(%|cc)|C?V\d+(\.\d+)?Gy)$", RegexOptions.CultureInvariant);
        private static readonly Regex FractionPattern = new Regex(@"^\s*(\d+)\s*(?:(?:-|–|bis|to)\s*(\d+))?\s*$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Dictionary<string, string> HeadLabels = Labels(
            "table", "zieltabelle|goal table", "prescription", "verschreibung|verschreibungsname|prescription|prescription name",
            "fractions", "fraktionen|fractions", "protocol", "ct-protokoll|ct protokoll|ct protocol|ct-protocol",
            "sum", "summenplan|plansumme|plan sum", "released", "freigegeben|released", "source", "quelle|source");
        private static readonly Dictionary<string, string> ColumnLabels = Labels(
            "structure", "struktur|structure", "metric", "ziel|goal|kriterium|metric", "limit", "grenze|limit",
            "tolerated", "toleriert bis|toleriert|tolerated|tolerated up to", "priority", "priorität|prio|priority", "comment", "bemerkung|kommentar|comment|note");

        public static bool IsMatch(XlsxWorkbookData workbook)
        { return !workbook.Worksheets.ContainsKey("Constraints") && workbook.Worksheets.Values.Any(sheet => sheet.Rows.Any(row => Is(HeadLabels, row.GetCell(0), "table"))); }

        public static void Read(XlsxWorkbookData workbook, ConstraintCatalog catalog)
        {
            foreach (XlsxWorksheetData sheet in workbook.Worksheets.Values)
            {
                bool named = sheet.Rows.Any(row => Is(HeadLabels, row.GetCell(0), "table"));
                var header = sheet.Rows.FirstOrDefault(row => Is(ColumnLabels, row.GetCell(0), "structure"));
                if (!named && header == null) continue; // guide or notes
                if (!named || header == null)
                {
                    Fail(catalog, sheet, "A1", null, named ? Say("Die Zeile mit „Struktur, Ziel, Grenze“ fehlt.", "The line \"Structure, Goal, Limit\" is missing.")
                        : Say("Die Zeile „Zieltabelle“ fehlt.", "The line \"Goal table\" is missing."));
                    continue;
                }
                catalog.Tables.Add(ReadTable(sheet, header, catalog));
            }
            catalog.Statistics.TotalTables = catalog.Statistics.ActiveTables = catalog.Tables.Count;
            catalog.Statistics.TotalConstraints = catalog.Tables.Sum(table => table.Constraints.Count);
            catalog.Statistics.TotalStructures = catalog.Statistics.ActiveStructures = catalog.Structures.Count;
        }

        private static ConstraintTableDefinition ReadTable(XlsxWorksheetData sheet, XlsxRowData header, ConstraintCatalog catalog)
        {
            // Without a release the table is proposed, never applied on its own.
            var table = new ConstraintTableDefinition { TableId = sheet.Name, DisplayName = sheet.Name, Active = true, RequiresConfirmation = true };
            foreach (XlsxRowData row in sheet.Rows.TakeWhile(item => item != header))
            {
                string label = Clean(row.GetCell(0)), value = Clean(row.GetCell(1)), key;
                if (value.Length == 0) continue;
                if (!HeadLabels.TryGetValue(Normal(label), out key))
                { Fail(catalog, sheet, "A" + row.RowNumber, label, Say("Unbekannte Angabe „{0}“.", "Unknown entry \"{0}\".", label)); continue; }
                if (key == "table") table.DisplayName = value;
                else if (key == "source") table.Source = value;
                else if (key == "prescription") foreach (string name in Names(value)) table.PrescriptionLabels.Add(name);
                else if (key == "protocol") foreach (string name in Names(value)) table.CtProtocols.Add(name);
                else if (key == "fractions")
                {
                    Match match = FractionPattern.Match(value); int first, last;
                    if (match.Success && int.TryParse(match.Groups[1].Value, out first) && int.TryParse(match.Groups[2].Success ? match.Groups[2].Value : match.Groups[1].Value, out last) && first > 0 && last >= first && last <= 200)
                    { table.FractionCountMinimum = first; table.FractionCountMaximum = last; }
                    else Fail(catalog, sheet, "B" + row.RowNumber, value, Say("Fraktionen „{0}“ nicht lesbar. Bitte als Text schreiben, z. B. 5 oder 5-8; Excel macht aus 5-8 sonst ein Datum.",
                        "Fractions \"{0}\" not readable. Please write them as text, such as 5 or 5-8; otherwise Excel turns 5-8 into a date.", value));
                }
                else
                {
                    bool? yes = YesNo(value);
                    if (!yes.HasValue) Fail(catalog, sheet, "B" + row.RowNumber, value, Say("Bitte „ja“ oder „nein“ statt „{0}“.", "Please write \"yes\" or \"no\" instead of \"{0}\".", value));
                    else if (key == "sum") table.IsPlanSum = yes.Value;
                    else table.RequiresConfirmation = !yes.Value;
                }
            }

            var columns = new Dictionary<string, int>();
            foreach (KeyValuePair<int, string> cell in header.Cells)
            { string key; if (ColumnLabels.TryGetValue(Normal(cell.Value), out key) && !columns.ContainsKey(key)) columns.Add(key, cell.Key); }
            if (!columns.ContainsKey("metric") || !columns.ContainsKey("limit"))
            { Fail(catalog, sheet, "A" + header.RowNumber, null, Say("Die Spalten „Ziel“ und „Grenze“ fehlen.", "The columns \"Goal\" and \"Limit\" are missing.")); return table; }
            foreach (XlsxRowData row in sheet.Rows.SkipWhile(item => item != header).Skip(1).Where(item => item.Cells.Values.Any(value => !string.IsNullOrWhiteSpace(value))))
                ReadGoal(sheet, row, columns, table, catalog);
            if (table.Constraints.Count == 0 && !catalog.Issues.Any(issue => issue.IsFatal))
                Fail(catalog, sheet, "A" + header.RowNumber, null, Say("Die Tabelle enthält keine Ziele.", "The table has no goals."));
            return table;
        }

        private static void ReadGoal(XlsxWorksheetData sheet, XlsxRowData row, IDictionary<string, int> columns, ConstraintTableDefinition table, ConstraintCatalog catalog)
        {
            Func<string, string> text = key => columns.ContainsKey(key) ? Clean(row.GetCell(columns[key])) : string.Empty;
            Action<string, string, string> fail = (key, german, english) =>
                Fail(catalog, sheet, (columns.ContainsKey(key) ? ((char)('A' + columns[key])).ToString() : "A") + row.RowNumber, text(key), Say(german, english, text(key)));
            var names = Names(text("structure"));
            if (names.Count == 0) { fail("structure", "Der Name der Struktur fehlt.", "The structure name is missing."); return; }
            string metric = ConstraintValueNormalizer.NormalizeMetric(text("metric").Replace("cm3", "cc").Replace("ccm", "cc"));
            if (!MetricPattern.IsMatch(metric))
            {
                fail("metric", "Ziel „{0}“ nicht lesbar. Möglich sind z. B. Dmax, Dmean, D98%, D0.03cc, V20Gy; Dosis immer in Gy.",
                    "Goal \"{0}\" not readable. Possible are for example Dmax, Dmean, D98%, D0.03cc, V20Gy; dose always in Gy."); return;
            }
            Match limit = LimitPattern.Match(text("limit"));
            if (!limit.Success) { fail("limit", "Grenze „{0}“ nicht lesbar. Bitte mit Zeichen und Einheit schreiben, z. B. <= 20 %.", "Limit \"{0}\" not readable. Please write sign and unit, such as <= 20 %."); return; }
            string unit = Unit(limit.Groups[3].Value); bool isDose = metric[0] == 'D';
            if (isDose != (unit == "Gy"))
            {
                fail("limit", isDose ? "Für dieses Ziel bitte die Dosis in Gy angeben statt „{0}“; Prozent wäre bei mehreren Dosisstufen mehrdeutig." : "Für dieses Ziel bitte ein Volumen in % oder cm³ angeben statt „{0}“.",
                    isDose ? "Please give the dose in Gy instead of \"{0}\"; percent would be ambiguous with several dose levels." : "Please give a volume in % or cm³ instead of \"{0}\"."); return;
            }
            string comparator = ConstraintValueNormalizer.NormalizeComparator(limit.Groups[1].Value);
            decimal goal = Number(limit.Groups[2].Value); decimal? tolerated = null; int? priority = null;
            if (text("tolerated").Length > 0)
            {
                Match match = TolerancePattern.Match(text("tolerated"));
                if (match.Success && (!match.Groups[2].Success || Unit(match.Groups[2].Value) == unit)) tolerated = Number(match.Groups[1].Value);
                // Also catches 25 % that Excel stored as 0.25.
                if (!tolerated.HasValue || (comparator[0] == '<' ? tolerated < goal : tolerated > goal))
                { fail("tolerated", "„Toleriert bis“ („{0}“) passt nicht zur Grenze. Bitte als Text mit gleicher Einheit schreiben.", "\"Tolerated up to\" (\"{0}\") does not fit the limit. Please write it as text with the same unit."); return; }
            }
            if (text("priority").Length > 0)
            {
                int number;
                if (!int.TryParse(text("priority"), NumberStyles.None, CultureInfo.InvariantCulture, out number)) { fail("priority", "Priorität „{0}“ ist keine ganze Zahl.", "Priority \"{0}\" is not a whole number."); return; }
                priority = number;
            }
            AddStructure(catalog, names);
            string id = sheet.Name + "!" + row.RowNumber;
            table.Constraints.Add(new ConstraintDefinition
            {
                ConstraintId = id, TableId = table.TableId, StructureId = names[0], StructureName = names[0], RawStructureName = names[0], Metric = metric, Unit = unit, Comparator = comparator,
                ExpectedDirection = comparator[0] == '<' ? ConstraintDirection.LowerIsBetter : ConstraintDirection.HigherIsBetter, Goal = goal, Variation = tolerated, Priority = priority,
                Source = table.Source, Comment = text("comment"), DvhObjective = ExcelConstraintSource.BuildDvhObjective(metric, unit), EvaluationPoint = ExcelConstraintSource.BuildEvaluationPoint(comparator, goal)
            });
        }

        private static void AddStructure(ConstraintCatalog catalog, IList<string> names)
        {
            var structure = catalog.Structures.FirstOrDefault(item => string.Equals(item.StructureId, names[0], StringComparison.OrdinalIgnoreCase));
            if (structure == null) catalog.Structures.Add(structure = new StructureDefinition { StructureId = names[0], CanonicalName = names[0], Active = true });
            foreach (string alias in names.Skip(1).Where(name => !structure.Aliases.Contains(name, StringComparer.OrdinalIgnoreCase))) structure.Aliases.Add(alias);
        }

        private static void Fail(ConstraintCatalog catalog, XlsxWorksheetData sheet, string cell, string raw, string message)
        {
            catalog.Issues.Add(new CatalogValidationIssue { Severity = CatalogIssueSeverity.Error, Field = "goal_table", RawValue = raw, SourceLocation = sheet.Name + "!" + cell,
                Message = Say("Blatt „{0}“, Zelle {1}: ", "Sheet \"{0}\", cell {1}: ", sheet.Name, cell) + message });
        }

        private static string Say(string german, string english, params object[] values) { return string.Format(CultureInfo.InvariantCulture, ReviewLanguage.Label(german, english), values); }
        private static string Clean(string value) { return Regex.Replace((value ?? string.Empty).Replace('\u00a0', ' '), @"\s+", " ").Trim(); }
        private static string Normal(string value) { return Clean(value).TrimEnd(':').Trim().ToLowerInvariant(); }
        private static bool Is(IDictionary<string, string> labels, string text, string key) { string found; return labels.TryGetValue(Normal(text), out found) && found == key; }
        private static IList<string> Names(string value) { return Clean(value).Split(';').Select(item => item.Trim()).Where(item => item.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase).ToList(); }
        private static decimal Number(string value) { return ConstraintValueNormalizer.ParseNullableDecimal(value).Value; }
        private static string Unit(string value) { return value == "%" ? "%" : value.Equals("gy", StringComparison.OrdinalIgnoreCase) ? "Gy" : "cc"; }
        private static bool? YesNo(string value)
        {
            string text = value.ToLowerInvariant();
            return text == "ja" || text == "yes" || text == "true" ? true : text == "nein" || text == "no" || text == "false" ? (bool?)false : null;
        }
        private static Dictionary<string, string> Labels(params string[] pairs)
        {
            var result = new Dictionary<string, string>(StringComparer.Ordinal);
            for (int i = 0; i < pairs.Length; i += 2) foreach (string label in pairs[i + 1].Split('|')) result.Add(label, pairs[i]);
            return result;
        }
    }
}
