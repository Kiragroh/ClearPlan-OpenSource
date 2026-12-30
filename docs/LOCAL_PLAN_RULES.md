# Local plan rules

[Documentation](index.md) · [Configuration guide](configuration-guide.md)

`LocalPlanRulesJsonPath` in `settings.ini` selects one local file with four optional
rules. **All four are off in the public starter file.** Edit it under
**Settings → Configurations & versions → Local plan rules**. No programming is needed.

| Code | Rule | Applies when | Finding |
| --- | --- | --- | --- |
| `PC201` | Appointment | The rule is on | The next appointment is on a different machine than planned |
| `PC202` | Gating | Structure set, plan, or series name contains a configured part | Gating is off |
| `PC203` | Cardiac implant | A contour name contains a configured part | Photon energy above the local limit, or a flattening filter-free beam |
| `PC204` | Couch | The plan has a VMAT beam | No support structure and no configured couch name |
| `PC205` | CT calibration | [CT approvals](CT_COMPATIBILITY.md) are configured | Scanner and calibration curve are not an approved combination |

A rule that applies but lacks data is **not evaluated**. It never passes. Each code can be
excluded from the report in the check selection; the report then counts it as disabled.

## Appointment export

ClearPlan does not query a schedule. It reads a CSV file that your department exports.
A read-only [SQL connector, a FHIR connector and a report](SCHEDULE_EXPORT.md) for ARIA are included. The file needs one header line and three columns:
patient ID, date and time, and machine. Set the column names, separator, and date format.

- `machineNames` maps the treatment unit in the plan to the machine name in the export.
- The earliest appointment from today on is compared. Two machines at the same time,
  an unreadable date, or no appointment give *not evaluated*.
- The finding also shows the next and the last appointment in the export, the number of appointments
  and days, and the weekdays in between without an appointment. Appointments on another machine
  are counted. This is information only: the status depends on the next appointment alone.
- The preview covers all appointments of the patient, not of one plan. Public holidays count as
  weekdays. The last appointment is the last one in the export, so export enough days
  (`-DaysAhead`, by default 30 with SQL and 14 with FHIR).
- `maximumFileAgeHours` limits the age of the export. An older file is not used, because
  an old schedule cannot show a later change.
- The patient ID is only compared. It does not appear in the finding. Keep the export in a
  protected folder.

A report printed before a schedule change cannot show that change. Run the check again
when it matters, for example before the first fraction.

## Limits

Names are hints. A plan may be named "4D" and rightly be treated without gating, and an
implant without a matching contour name is not found. Test every rule locally before use.
The rules only read the plan and are not clinical commissioning.
