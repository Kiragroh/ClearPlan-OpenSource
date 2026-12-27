using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using Newtonsoft.Json;

namespace ClearPlan.Core.Review
{
    /// <summary>Plain values of one plan. No ESAPI object and no patient name.</summary>
    public sealed class LocalPlanObservation
    {
        public string PatientId { get; set; }
        public string PlanLabel { get; set; }
        public string StructureSetId { get; set; }
        public string PlanId { get; set; }
        public string SeriesDescription { get; set; }
        public bool? GatingEnabled { get; set; }
        public bool HasArcModulatedBeam { get; set; }
        public List<string> TreatmentUnits { get; set; } = new List<string>();
        public List<string> BeamEnergies { get; set; } = new List<string>();
        /// <summary>Names of non-empty structures. Null means that the list could not be read.</summary>
        public List<string> StructureIds { get; set; }
        public List<string> SupportStructureIds { get; set; } = new List<string>();
    }

    /// <summary>Optional local rules: appointment, gating, cardiac implant and couch.
    /// All are off in the public starter. Missing data never gives a pass.</summary>
    public sealed class LocalPlanRules
    {
        public const string AppointmentCode = "PC201", GatingCode = "PC202", ImplantCode = "PC203", CouchCode = "PC204", CtCode = "PC205";
        private const int MaximumConfigurationBytes = 131072;
        private const int MaximumAppointmentBytes = 20 * 1024 * 1024;

        public sealed class GatingRule { public bool? Enabled; public List<string> NameContains; }
        public sealed class ImplantRule { public bool? Enabled; public List<string> StructureNameContains; public double? MaximumPhotonEnergyMv; public bool? ReportFlatteningFilterFree; }
        public sealed class CouchRule { public bool? Enabled; public List<string> StructureNameContains; }
        public sealed class AppointmentRule
        {
            public bool? Enabled; public string CsvPath, Separator, PatientIdColumn, DateTimeColumn, DateTimeFormat, MachineColumn;
            public double? MaximumFileAgeHours; public List<MachineName> MachineNames;
        }
        public sealed class MachineName { public string TreatmentUnit, AppointmentName; }
        private sealed class RuleFile
        {
            public int SchemaVersion; public AppointmentRule Appointment; public GatingRule Gating; public ImplantRule Implant; public CouchRule Couch;
        }
        private sealed class Appointment { public DateTime Start; public string Machine; }

        private RuleFile rules;
        public string Status { get; private set; }
        public string Message { get; private set; }

        public static LocalPlanRules Parse(string json)
        {
            if (json == null) return new LocalPlanRules { Status = ReviewStatusCodes.NotConfigured, Message = "Local plan rules are not configured. None of them ran." };
            try
            {
                if (Encoding.UTF8.GetByteCount(json) > MaximumConfigurationBytes) return Invalid();
                var file = JsonConvert.DeserializeObject<RuleFile>(json, new JsonSerializerSettings { MaxDepth = 6,
                    MissingMemberHandling = MissingMemberHandling.Error, TypeNameHandling = TypeNameHandling.None, DateParseHandling = DateParseHandling.None });
                if (file == null || file.SchemaVersion != 1 || !Valid(file)) return Invalid();
                int active = new[] { file.Appointment?.Enabled, file.Gating?.Enabled, file.Implant?.Enabled, file.Couch?.Enabled }.Count(value => value == true);
                return new LocalPlanRules { rules = file, Status = active == 0 ? ReviewStatusCodes.NotConfigured : ReviewStatusCodes.Available,
                    Message = active + " of 4 local plan rules are switched on (appointment, gating, implant, couch)." };
            }
            catch (Exception ex) when (ex is JsonException || ex is ArgumentException || ex is OverflowException) { return Invalid(); }
        }

        public static LocalPlanRules Load(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) return Parse(null);
            bool missing;
            byte[] bytes = ReadBounded(path, MaximumConfigurationBytes, 2, out missing);
            if (missing) return Parse(null);
            try { return bytes == null ? Invalid() : Parse(new UTF8Encoding(false, true).GetString(WithoutBom(bytes))); }
            catch (ArgumentException) { return Invalid(); }
        }

        public List<ReviewCheckRow> Evaluate(LocalPlanObservation plan, DateTime now, Func<string, string> resolvePath = null)
        {
            var rows = new List<ReviewCheckRow>();
            if (plan == null || Status == ReviewStatusCodes.NotConfigured) return rows;
            if (Status != ReviewStatusCodes.Available)
            { rows.Add(Row("local-plan-rules-config", ReviewStatusCodes.NotEvaluated, Message, "unavailable", "Valid local rule file")); return rows; }
            if (rules.Appointment?.Enabled == true) rows.Add(EvaluateAppointment(plan, now, resolvePath));
            if (rules.Gating?.Enabled == true) AddIfNotNull(rows, EvaluateGating(plan));
            if (rules.Implant?.Enabled == true) AddIfNotNull(rows, EvaluateImplant(plan));
            if (rules.Couch?.Enabled == true) AddIfNotNull(rows, EvaluateCouch(plan));
            return rows;
        }

        private ReviewCheckRow EvaluateGating(LocalPlanObservation plan)
        {
            var names = new[] { plan.StructureSetId, plan.PlanId, plan.SeriesDescription };
            if (!names.Any(name => ContainsAny(name, rules.Gating.NameContains))) return null; // Rule does not apply.
            const string expected = "Gating on when a configured name part is found";
            if (!plan.GatingEnabled.HasValue)
                return Row(GatingCode, ReviewStatusCodes.NotEvaluated, Label(plan) + "the name suggests gating, but the gating setting could not be read.", "unavailable", expected);
            return plan.GatingEnabled.Value
                ? Row(GatingCode, ReviewStatusCodes.Pass, Label(plan) + "the name suggests gating and gating is on.", "on", expected)
                : Row(GatingCode, ReviewStatusCodes.Fail, Label(plan) + "the name suggests gating, but gating is off. Confirm how respiratory motion is managed.", "off", expected);
        }

        private ReviewCheckRow EvaluateImplant(LocalPlanObservation plan)
        {
            string expected = "Photon energy at or below " + Number(rules.Implant.MaximumPhotonEnergyMv.Value) + " MV" +
                (rules.Implant.ReportFlatteningFilterFree.Value ? ", no flattening filter-free beam" : "");
            if (plan.StructureIds == null)
                return Row(ImplantCode, ReviewStatusCodes.NotEvaluated, Label(plan) + "structures could not be read; a cardiac implant cannot be excluded.", "unavailable", expected);
            if (!plan.StructureIds.Any(name => ContainsAny(name, rules.Implant.StructureNameContains))) return null;
            var parsed = plan.BeamEnergies.Select(text => new { Text = (text ?? "").Trim(),
                Match = Regex.Match(text ?? "", @"^\s*(\d+(?:\.\d+)?)\s*(X|MV|E|MeV)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant) }).ToList();
            string observed = string.Join(", ", parsed.Select(item => item.Text).Distinct());
            var flagged = parsed.Where(item => item.Match.Success && IsPhoton(item.Match.Groups[2].Value) &&
                (double.Parse(item.Match.Groups[1].Value, CultureInfo.InvariantCulture) > rules.Implant.MaximumPhotonEnergyMv.Value ||
                 (rules.Implant.ReportFlatteningFilterFree.Value && item.Text.IndexOf("FFF", StringComparison.OrdinalIgnoreCase) >= 0))).ToList();
            if (flagged.Any())
                return Row(ImplantCode, ReviewStatusCodes.Fail, Label(plan) + "a contour name suggests a cardiac implant, and the beam energy is outside the local limit. Review under the local implant policy.", observed, expected);
            if (parsed.Count == 0 || parsed.Any(item => !item.Match.Success || !IsPhoton(item.Match.Groups[2].Value)))
                return Row(ImplantCode, ReviewStatusCodes.NotEvaluated, Label(plan) + "a contour name suggests a cardiac implant, but not every beam is a readable photon beam.", observed, expected);
            return Row(ImplantCode, ReviewStatusCodes.Pass, Label(plan) + "a contour name suggests a cardiac implant; beam energies are within the local limit.", observed, expected);
        }

        private ReviewCheckRow EvaluateCouch(LocalPlanObservation plan)
        {
            if (!plan.HasArcModulatedBeam) return null;
            const string expected = "A couch structure in a VMAT plan";
            if (plan.StructureIds == null)
                return Row(CouchCode, ReviewStatusCodes.NotEvaluated, Label(plan) + "structures could not be read.", "unavailable", expected);
            bool found = plan.SupportStructureIds.Any(name => plan.StructureIds.Contains(name)) ||
                plan.StructureIds.Any(name => ContainsAny(name, rules.Couch.StructureNameContains));
            return found ? Row(CouchCode, ReviewStatusCodes.Pass, Label(plan) + "a couch structure is present.", "present", expected)
                : Row(CouchCode, ReviewStatusCodes.Variation, Label(plan) + "VMAT plan without a couch structure.", "none", expected, ReviewSeverityCodes.Warning);
        }

        private ReviewCheckRow EvaluateAppointment(LocalPlanObservation plan, DateTime now, Func<string, string> resolvePath)
        {
            const string expected = "Next appointment on the planned machine";
            Func<string, string, ReviewCheckRow> open = (reason, observed) => Row(AppointmentCode, ReviewStatusCodes.NotEvaluated, Label(plan) + reason, observed, expected);
            var units = plan.TreatmentUnits.Where(unit => !string.IsNullOrWhiteSpace(unit)).Select(unit => unit.Trim()).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            if (units.Count != 1 || string.IsNullOrWhiteSpace(plan.PatientId)) return open("appointment not compared: no single planned machine or no patient ID.", "unavailable");
            string path; DateTime written;
            try
            {
                path = resolvePath == null ? rules.Appointment.CsvPath : resolvePath(rules.Appointment.CsvPath);
                if (!FileTime(path, out written)) return open("appointment export not found or not reachable.", "unavailable");
            }
            catch (Exception ex) when (ex is ArgumentException || ex is NotSupportedException || ex is IOException) { return open("appointment export path is invalid.", "unavailable"); }
            double age = (now - written).TotalHours;
            if (age > rules.Appointment.MaximumFileAgeHours.Value) return open("appointment export is older than the local limit of " + Number(rules.Appointment.MaximumFileAgeHours.Value) + " h.", "outdated");
            bool missing;
            byte[] bytes = ReadBounded(path, MaximumAppointmentBytes, 5, out missing);
            List<Appointment> appointments = bytes == null ? null : ReadAppointments(bytes, plan.PatientId.Trim());
            if (appointments == null) return open("appointment export could not be read with the configured columns and date format.", "unavailable");
            // The whole current day counts, so that an appointment that has just started is still seen.
            var upcoming = appointments.Where(item => item.Start >= now.Date).OrderBy(item => item.Start).ToList();
            if (upcoming.Count == 0) return open("no upcoming appointment in the export.", "none");
            var next = upcoming.Where(item => item.Start == upcoming[0].Start).Select(item => item.Machine).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            if (next.Count != 1 || next[0].Length == 0) return open("the next appointment does not name exactly one machine.", "ambiguous");
            var mapped = (rules.Appointment.MachineNames ?? new List<MachineName>()).FirstOrDefault(item => Same(item.TreatmentUnit, units[0]));
            string planned = mapped == null ? units[0] : mapped.AppointmentName.Trim();
            string text = "Plan: " + Clean(planned) + "; appointment: " + Clean(next[0]);
            string preview = Preview(upcoming, planned);
            return Same(planned, next[0])
                ? Row(AppointmentCode, ReviewStatusCodes.Pass, Label(plan) + "the next appointment is on the planned machine." + preview, text, expected)
                : Row(AppointmentCode, ReviewStatusCodes.Fail, Label(plan) + "the next appointment is on a different machine than planned." + preview, text, expected);
        }

        /// <summary>Information only: the status depends on the next appointment alone. The export holds the appointments
        /// of the patient, not of one plan, and ends at its own horizon. Public holidays count as weekdays.</summary>
        private static string Preview(List<Appointment> upcoming, string planned)
        {
            const string format = "yyyy-MM-dd HH:mm";
            Func<DateTime, string> show = value => value.ToString(format, CultureInfo.InvariantCulture);
            var days = new HashSet<DateTime>(upcoming.Select(item => item.Start.Date));
            DateTime first = upcoming[0].Start, last = upcoming[upcoming.Count - 1].Start;
            var free = new List<string>();
            for (DateTime day = first.Date.AddDays(1); day < last.Date; day = day.AddDays(1))
                if (day.DayOfWeek != DayOfWeek.Saturday && day.DayOfWeek != DayOfWeek.Sunday && !days.Contains(day))
                    free.Add(day.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
            var other = upcoming.Where(item => !Same(item.Machine, planned)).ToList();
            return " Next: " + show(first) + ". Last in export: " + show(last) + ". " + upcoming.Count + (upcoming.Count == 1 ? " appointment on " : " appointments on ") +
                days.Count + (days.Count == 1 ? " day." : " days.") + " Weekdays without appointment in between: " + free.Count +
                (free.Count == 0 ? "." : " (" + string.Join(", ", free.Take(5)) + (free.Count > 5 ? ", ..." : "") + ").") +
                (other.Count == 0 ? "" : " Appointments on another machine: " + other.Count + ", first " + show(other[0].Start) + ".");
        }

        private List<Appointment> ReadAppointments(byte[] bytes, string patientId)
        {
            string text;
            bytes = bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE ? Encoding.Convert(Encoding.Unicode, Encoding.UTF8, bytes, 2, bytes.Length - 2) : WithoutBom(bytes);
            try { text = new UTF8Encoding(false, true).GetString(bytes); }
            catch (DecoderFallbackException) { text = Encoding.GetEncoding(1252).GetString(bytes); }
            var result = new List<Appointment>();
            char separator = rules.Appointment.Separator[0];
            using (var reader = new StringReader(text))
            {
                var header = Split(reader.ReadLine() ?? "", separator).Select(value => value.Trim()).ToList();
                Func<string, int> column = name => header.Count(value => Same(value, name)) == 1 ? header.FindIndex(value => Same(value, name)) : -1;
                int id = column(rules.Appointment.PatientIdColumn), start = column(rules.Appointment.DateTimeColumn), machine = column(rules.Appointment.MachineColumn);
                if (id < 0 || start < 0 || machine < 0) return null;
                string line;
                while ((line = reader.ReadLine()) != null)
                {
                    var values = Split(line, separator);
                    if (values.Count <= id || values[id].Trim() != patientId) continue;
                    DateTime when;
                    // A row of this patient that cannot be read must not lead to a comparison with a later appointment.
                    if (values.Count <= Math.Max(start, machine) || !DateTime.TryParseExact(values[start].Trim(), rules.Appointment.DateTimeFormat,
                        CultureInfo.InvariantCulture, DateTimeStyles.None, out when)) return null;
                    result.Add(new Appointment { Start = when, Machine = values[machine].Trim() });
                }
            }
            return result;
        }

        private static List<string> Split(string line, char separator)
        {
            var values = new List<string>(); var current = new StringBuilder(); bool quoted = false;
            for (int i = 0; i < line.Length; i++)
            {
                if (line[i] == '"') { if (quoted && i + 1 < line.Length && line[i + 1] == '"') { current.Append('"'); i++; } else quoted = !quoted; }
                else if (line[i] == separator && !quoted) { values.Add(current.ToString()); current.Clear(); }
                else current.Append(line[i]);
            }
            values.Add(current.ToString());
            return values;
        }

        private static bool Valid(RuleFile file)
        {
            Func<bool?, bool> flag = value => value.HasValue;
            var a = file.Appointment; var g = file.Gating; var i = file.Implant; var c = file.Couch;
            if (a != null && (!flag(a.Enabled) || (a.Enabled.Value && (new[] { a.CsvPath, a.PatientIdColumn, a.DateTimeColumn, a.DateTimeFormat, a.MachineColumn }.Any(string.IsNullOrWhiteSpace) ||
                a.Separator == null || a.Separator.Length != 1 || !Positive(a.MaximumFileAgeHours) ||
                (a.MachineNames != null && (a.MachineNames.Any(m => m == null || string.IsNullOrWhiteSpace(m.TreatmentUnit) || string.IsNullOrWhiteSpace(m.AppointmentName)) ||
                    a.MachineNames.GroupBy(m => m.TreatmentUnit.Trim(), StringComparer.OrdinalIgnoreCase).Any(group => group.Count() > 1))))))) return false;
            if (g != null && (!flag(g.Enabled) || (g.Enabled.Value && !Terms(g.NameContains, true)))) return false;
            if (i != null && (!flag(i.Enabled) || (i.Enabled.Value && (!Terms(i.StructureNameContains, true) || !Positive(i.MaximumPhotonEnergyMv) || !flag(i.ReportFlatteningFilterFree))))) return false;
            return c == null || (flag(c.Enabled) && (!c.Enabled.Value || Terms(c.StructureNameContains, false)));
        }

        private static bool Terms(List<string> values, bool required)
        { return values == null ? !required : (!required || values.Count > 0) && values.Count <= 100 && values.All(value => !string.IsNullOrWhiteSpace(value) && value.Trim().Length >= 2 && value.Length <= 64); }
        private static bool Positive(double? value) { return value.HasValue && value.Value > 0 && value.Value < 10000; }
        private static bool IsPhoton(string unit) { return Same(unit, "X") || Same(unit, "MV"); }
        private static bool Same(string left, string right) { return string.Equals((left ?? "").Trim(), (right ?? "").Trim(), StringComparison.OrdinalIgnoreCase); }
        private static bool ContainsAny(string name, IEnumerable<string> parts)
        { return !string.IsNullOrWhiteSpace(name) && parts != null && parts.Any(part => name.IndexOf(part.Trim(), StringComparison.OrdinalIgnoreCase) >= 0); }
        private static string Number(double value) { return value.ToString("0.##", CultureInfo.InvariantCulture); }
        private static string Clean(string value) { return ClinicalReviewValueMapper.SanitizeClinicalLabel(value, "unavailable"); }
        private static string Label(LocalPlanObservation plan) { return "Plan '" + Clean(plan.PlanLabel ?? plan.PlanId) + "': "; }
        private static void AddIfNotNull(List<ReviewCheckRow> rows, ReviewCheckRow row) { if (row != null) rows.Add(row); }
        private static byte[] WithoutBom(byte[] bytes)
        { return bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF ? bytes.Skip(3).ToArray() : bytes; }

        private static ReviewCheckRow Row(string code, string status, string message, string observed, string expected, string severity = null)
        {
            return new ReviewCheckRow { CheckCode = code, Category = "PlanCheck", Status = status, Unit = ReviewUnitCodes.Text, Message = message,
                ObservedValue = observed, ExpectedValue = expected, Severity = severity ?? (status == ReviewStatusCodes.Pass ? ReviewSeverityCodes.None :
                    status == ReviewStatusCodes.Fail ? ReviewSeverityCodes.Error : ReviewSeverityCodes.Warning) };
        }

        private static LocalPlanRules Invalid()
        { return new LocalPlanRules { Status = ReviewStatusCodes.Unavailable, Message = "Local plan rules are invalid or unreadable. None of them ran; no pass may be inferred." }; }

        // Network files are read on a worker so that an unreachable share cannot block the ESAPI thread.
        private static bool FileTime(string path, out DateTime written)
        {
            var task = Task.Run(() => File.Exists(path) ? (DateTime?)File.GetLastWriteTime(path) : null);
            bool done; try { done = task.Wait(TimeSpan.FromSeconds(2)); } catch (AggregateException) { done = false; }
            written = done && task.Result.HasValue ? task.Result.Value : default(DateTime);
            return done && task.Result.HasValue;
        }

        private static byte[] ReadBounded(string path, int maximum, int seconds, out bool missing)
        {
            missing = false;
            var task = Task.Run(() =>
            {
                using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                using (var memory = new MemoryStream())
                {
                    if (stream.Length > maximum) return null;
                    stream.CopyTo(memory);
                    return memory.Length > maximum ? null : memory.ToArray();
                }
            });
            try { return task.Wait(TimeSpan.FromSeconds(seconds)) ? task.Result : null; }
            catch (AggregateException ex)
            { missing = ex.InnerException is FileNotFoundException || ex.InnerException is DirectoryNotFoundException; return null; }
        }
    }
}
