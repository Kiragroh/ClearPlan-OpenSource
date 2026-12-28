using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security;
using System.Text;
using ClearPlan.Core.Constraints;

namespace ClearPlan.Core.Tests
{
    /// <summary>One worksheet per goal table; the clinic chooses what decides about the table: prescription, fractions or CT protocol.</summary>
    internal static class GoalTableWorkbookTests
    {
        private static readonly string[] Header = { "Struktur", "Ziel", "Grenze", "Toleriert bis", "Priorität", "Bemerkung" };

        private static string[][] Sheet(string name, string prescription, string fractions, string protocol, params string[][] goals)
        {
            return new[] { new[] { "Zieltabelle", name }, new[] { "Verschreibung", prescription }, new[] { "Fraktionen", fractions },
                new[] { "CT-Protokoll", protocol }, new[] { "Summenplan", "nein" }, new[] { "Freigegeben", "ja" }, new[] { "Quelle", "Test" }, new string[0], Header }.Concat(goals).ToArray();
        }

        private static ConstraintCatalog Load(params KeyValuePair<string, string[][]>[] sheets)
        {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            try
            {
                using (var zip = ZipFile.Open(path, ZipArchiveMode.Create))
                {
                    Action<string, string> part = (name, text) => { using (var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false))) writer.Write(text); };
                    part("xl/workbook.xml", "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>" +
                        string.Concat(sheets.Select((sheet, i) => "<sheet name=\"" + sheet.Key + "\" sheetId=\"" + (i + 1) + "\" r:id=\"r" + i + "\"/>")) + "</sheets></workbook>");
                    part("xl/_rels/workbook.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        string.Concat(sheets.Select((sheet, i) => "<Relationship Id=\"r" + i + "\" Target=\"worksheets/s" + i + ".xml\"/>")) + "</Relationships>");
                    for (int s = 0; s < sheets.Length; s++)
                        part("xl/worksheets/s" + s + ".xml", "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>" + string.Concat(sheets[s].Value.Select((row, r) =>
                            "<row r=\"" + (r + 1) + "\">" + string.Concat(row.Select((cell, c) => string.IsNullOrEmpty(cell) ? "" : "<c r=\"" + (char)('A' + c) + (r + 1) + "\" t=\"inlineStr\"><is><t>" + SecurityElement.Escape(cell) + "</t></is></c>")) + "</row>")) + "</sheetData></worksheet>");
                }
                return new ExcelConstraintSource().Load(path);
            }
            finally { File.Delete(path); }
        }

        private static KeyValuePair<string, string[][]> Named(string name, string[][] rows) { return new KeyValuePair<string, string[][]>(name, rows); }

        public static void EverySheetIsOneTable()
        {
            var catalog = Load(Named("Anleitung", new[] { new[] { "Eine Tabelle je Blatt" } }),
                Named("Prostata 5", Sheet("Prostata SBRT 5 Fraktionen", "SBRT Prostata*; Prostata 5x", "5", "Becken*",
                    new[] { "Rectum; Rektum", "V18Gy", "≤ 20 %", "25 %", "2", "Quelle A" }, new string[0], new[] { "Bladder", "D0,03cc", "< 38 Gy", "", "", "" })),
                Named("Lunge", new[] { new[] { "Goal table", "" }, new[] { "Prescription:", "Lung" }, new[] { "Fractions", "3-8" }, new[] { "Structure", "Goal", "Limit" }, new[] { "Lungs", "V20Gy", "<= 1500 cm³" }, new[] { "PTV", "D98%", ">= 45.5 Gy" } }));
            TestAssert.False(catalog.Issues.Any(issue => issue.IsFatal), string.Join(" ", catalog.Issues.Select(issue => issue.Message)));
            TestAssert.Equal("Prostata SBRT 5 Fraktionen|Lunge", string.Join("|", catalog.Tables.Select(table => table.DisplayName)));
            var first = catalog.Tables[0];
            TestAssert.Equal("SBRT Prostata*|Prostata 5x", string.Join("|", first.PrescriptionLabels)); TestAssert.Equal("Becken*", first.CtProtocols.Single());
            TestAssert.True(first.FractionCountMinimum == 5 && first.FractionCountMaximum == 5 && !first.RequiresConfirmation && !first.IsPlanSum);
            var rectum = first.Constraints[0];
            TestAssert.Equal("Rectum V18Gy <= 20 25 % 2 V18Gy[%] <=20", string.Join(" ", rectum.StructureId, rectum.Metric, rectum.Comparator, rectum.Goal, rectum.Variation, rectum.Unit, rectum.Priority, rectum.DvhObjective, rectum.EvaluationPoint));
            TestAssert.True(catalog.Structures.Single(item => item.StructureId == "Rectum").Aliases.Contains("Rektum"));
            TestAssert.Equal("D0.03cc[Gy]", first.Constraints[1].DvhObjective); TestAssert.Equal<decimal?>(null, first.Constraints[1].Variation);
            TestAssert.True(catalog.Tables[1].RequiresConfirmation, "A table without a release is only proposed."); TestAssert.Equal(3, catalog.Tables[1].FractionCountMinimum.Value); TestAssert.Equal(8, catalog.Tables[1].FractionCountMaximum.Value);
            TestAssert.Equal("cc", catalog.Tables[1].Constraints[0].Unit);
            TestAssert.Equal(2, catalog.Statistics.ActiveTables); TestAssert.Equal(4, catalog.Statistics.TotalConstraints);
        }

        public static void UnclearCellsAreNamedAndStopTheImport()
        {
            var cases = new[]
            {
                new { Row = new[] { "Rectum", "V18Gy", "20 %" }, Cell = "C10" }, new { Row = new[] { "Rectum", "V18Gy", "<= 20" }, Cell = "C10" },
                new { Row = new[] { "Rectum", "V18", "<= 20 %" }, Cell = "B10" }, new { Row = new[] { "", "V18Gy", "<= 20 %" }, Cell = "A10" },
                new { Row = new[] { "PTV", "D98%", ">= 95 %" }, Cell = "C10" }, new { Row = new[] { "PTV", "V95%", ">= 98 %" }, Cell = "B10" },
                new { Row = new[] { "Rectum", "V18Gy", "<= 20 %", "15 %" }, Cell = "D10" }, new { Row = new[] { "Rectum", "V18Gy", "<= 20 %", "0.25" }, Cell = "D10" },
                new { Row = new[] { "Rectum", "V18Gy", "<= 20 %", "", "hoch" }, Cell = "E10" }
            };
            foreach (var item in cases)
            {
                var issue = Load(Named("Blatt1", Sheet("T", "A", "5", "", item.Row))).Issues.FirstOrDefault(i => i.IsFatal);
                TestAssert.True(issue != null && issue.Message.Contains("Blatt1") && issue.Message.Contains(item.Cell), item.Cell + ": " + (issue == null ? "none" : issue.Message));
            }
            TestAssert.True(Load(Named("X", Sheet("T", "A", "45505", "", new[] { "Rectum", "V18Gy", "<= 20 %" }))).Issues.Any(i => i.IsFatal && i.Message.Contains("B3")), "Excel turns 5-8 into a date.");
            TestAssert.True(Load(Named("X", Sheet("T", "A", "5", ""))).Issues.Any(i => i.IsFatal), "A table without goals.");
            var typo = Sheet("T", "A", "5", "", new[] { "Rectum", "V18Gy", "<= 20 %" }); typo[2][0] = "Fraktoinen";
            TestAssert.True(Load(Named("X", typo)).Issues.Any(i => i.IsFatal && i.Message.Contains("Fraktoinen")), "A misspelt assignment line must not get lost.");
            TestAssert.True(Load(Named("X", Sheet("Gleich", "A", "5", "", new[] { "R", "Dmax", "< 1 Gy" })), Named("Y", new[] { Header, new[] { "R", "Dmax", "< 1 Gy" } })).Issues.Any(i => i.IsFatal && i.Message.Contains("Y")), "A goal list without its table line.");
        }

        private static ConstraintTableDefinition Table(string id, string prescription, int? from, int? to, string protocol)
        {
            var table = new ConstraintTableDefinition { TableId = id, DisplayName = id, Active = true, FractionCountMinimum = from, FractionCountMaximum = to };
            if (prescription != null) table.PrescriptionLabels.Add(prescription); if (protocol != null) table.CtProtocols.Add(protocol);
            return table;
        }

        private static string Pick(ConstraintTableAssignment assignment, string prescription, int? fractions, string protocol, params ConstraintTableDefinition[] tables)
        {
            var context = new PlanConstraintContext { Assignment = assignment, FractionCount = fractions, PrescriptionLabels = new List<string> { prescription }, CtProtocols = new List<string> { protocol } };
            var found = ConstraintTableSelector.Select(tables, context);
            TestAssert.Equal(found.SelectedTable == null, found.RequiresConfirmation); TestAssert.False(string.IsNullOrWhiteSpace(found.Reason));
            return found.SelectedTable == null ? "?" + string.Join(",", found.Candidates.Select(item => item.Table.TableId)) : found.SelectedTable.TableId;
        }

        public static void TheClinicChoosesWhatAssignsTheTable()
        {
            var tables = new[] { Table("P5", "SBRT Prostata*", 5, 5, "Becken*"), Table("P20", "Prostata 20x", 20, 20, "Becken Rektum leer"), Table("L", "Lunge*", 3, 8, "Thorax 4D") };
            TestAssert.Equal("P5", Pick(ConstraintTableAssignment.Prescription, "sbrt  prostata Rez.", 5, "Thorax 4D", tables), "Only the prescription counts.");
            TestAssert.Equal("?", Pick(ConstraintTableAssignment.Prescription, "Mamma", 5, "Thorax 4D", tables), "No match is no guess.");
            TestAssert.Equal("?P5", Pick(ConstraintTableAssignment.Prescription, "SBRT Prostata", 20, "", tables), "The fractions of the sheet contradict the plan.");
            TestAssert.Equal("P20", Pick(ConstraintTableAssignment.Fractions, "Lunge", 20, "Thorax 4D", tables));
            TestAssert.Equal("P5", Pick(ConstraintTableAssignment.Fractions, "", 5, "", tables), "An exact number comes before a range.");
            TestAssert.Equal("L", Pick(ConstraintTableAssignment.Fractions, "", 6, "", tables)); TestAssert.Equal("?", Pick(ConstraintTableAssignment.Fractions, "", null, "", tables));
            TestAssert.Equal("P20", Pick(ConstraintTableAssignment.CtProtocol, "", 20, "becken rektum leer", tables), "The full name comes before a wildcard.");
            TestAssert.Equal("L", Pick(ConstraintTableAssignment.CtProtocol, "", 5, "Thorax 4D", tables));
            TestAssert.Equal("?A,B", Pick(ConstraintTableAssignment.Prescription, "X", 5, "", Table("A", "X", null, null, null), Table("B", "X", null, null, null)));
            var open = Table("O", "Mamma", null, null, null); open.RequiresConfirmation = true;
            TestAssert.Equal("?O", Pick(ConstraintTableAssignment.Prescription, "Mamma", 15, "", open), "Not released: proposed only.");
            var sum = Table("S", "Mamma", null, null, null); sum.IsPlanSum = true;
            TestAssert.Equal("?", Pick(ConstraintTableAssignment.Prescription, "Mamma", 15, "", sum));
        }

        public static void TheShippedTemplateIsReadableAndNotReleased()
        {
            foreach (string file in new[] { "ClearPlan_GoalTables_Template.xlsx", "ClearPlan_Zieltabellen_Vorlage.xlsx" })
            {
            var catalog = new ExcelConstraintSource().Load(Path.Combine("ClearPlan.Script", "Distribution", "ConstraintTemplates", file));
            TestAssert.False(catalog.Issues.Any(issue => issue.IsFatal), string.Join(" ", catalog.Issues.Select(issue => issue.Message)));
            TestAssert.True(catalog.Tables.Count >= 3 && catalog.Tables.All(table => table.Constraints.Count >= 4 && table.RequiresConfirmation), "Examples are never applied without a release by the clinic.");
            TestAssert.True(catalog.Tables.All(table => table.PrescriptionLabels.Count > 0 && table.FractionCountMinimum.HasValue && table.CtProtocols.Count > 0), "All three ways are shown.");
            }
        }
    }
}
