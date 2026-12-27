# Schedule export for the appointment rule

[Documentation](index.md) · [Local plan rules](LOCAL_PLAN_RULES.md)

The appointment rule (`PC201`) reads a CSV file. There are two ways to create it from an ARIA
database. Both use the same query and return the same three columns: patient ID, start, machine.

| | SQL connector | Report |
| --- | --- | --- |
| File | `Export-ClearPlanSchedule.ps1` | `ClearPlanSchedule.rdl` |
| Needs | An account that can read the database | A report server with an ARIA data source |
| Runs by | Windows Task Scheduler | Report subscription to a file share |
| Separator in `LocalPlanRules.json` | `;` | `,` |

All files are in [`tools/schedule-export`](../tools/schedule-export). ClearPlan itself never connects
to the database. Reviewers in Eclipse need no database access, and no password is stored in ClearPlan.

## SQL connector

1. Ask your database administrator for an account with read permission on the tables named in
   `appointments.sql`. Do not use an administrator or vendor account.
2. Check the query. It was tested with one ARIA database. Status codes and activities differ between
   departments; the file has a marked place for a local filter.
3. Test without writing a file:

   ```powershell
   .\Export-ClearPlanSchedule.ps1 -Server <server> -CheckOnly
   ```

4. Create a scheduled task, for example every 15 minutes:

   ```powershell
   .\Export-ClearPlanSchedule.ps1 -Server <server> -OutputPath <protected folder>\appointments.csv
   ```

The Windows account of the task is used by default. For a database login, run
`Get-Credential | Export-Clixml <file>` once as the task user and pass `-CredentialPath <file>`.
Windows encrypts the password for this user on this computer. The connection is encrypted. Use
`-TrustServerCertificate` only if your administrator confirms that the server has no trusted certificate.

The file is replaced only after a complete result. After an error or an empty result the old file stays
and the exit code is 1. ClearPlan stops using the file when it is older than `maximumFileAgeHours`.

## Report

1. Upload `ClearPlanSchedule.rdl` to your report server and select your ARIA data source.
2. Run it and compare some appointments with the schedule in ARIA.
3. Create a subscription that writes a CSV file to a protected folder, overwriting the previous one.
4. Set `"separator": ","` in `LocalPlanRules.json`.

After a change to `appointments.sql`, run `python build-rdl.py` to update the report.

## Limits

- The query has been run read-only on one ARIA database, but not yet through the PowerShell script.
  The script was tested without a database. The report has not been run on a report server yet.
- The appointment rule has not been tested in Eclipse.
- Only appointments on radiation devices are exported. Appointments of a planning CT are left out.
- The machine name must match the treatment unit of the plan, or be mapped with `machineNames`.
- The file contains patient IDs. Restrict access to the folder.
- The table structure of ARIA can change with an update. Repeat the check after each update.
- This is not clinical commissioning. Test the rule locally with known matches and mismatches.
