# Schedule export for the appointment rule

[Documentation](index.md) · [Local plan rules](LOCAL_PLAN_RULES.md)

The appointment rule (`PC201`) reads a CSV file. There are three ways to create it from
ARIA. All return the same three columns: patient ID, start, machine. One is enough.

| | SQL connector | FHIR connector | Report |
| --- | --- | --- | --- |
| File | `Export-ClearPlanSchedule.ps1` | `Export-ClearPlanScheduleFhir.ps1` | `ClearPlanSchedule.rdl` |
| Needs | An account that can read the database | The ARIA FHIR service (license) and a client that can read | A report server with an ARIA data source |
| Speed | Seconds | About 0.1 to 0.3 s per appointment | Seconds |
| Runs by | Windows Task Scheduler | Windows Task Scheduler | Report subscription to a file share |
| Separator in `LocalPlanRules.json` | `;` | `;` | `,` |

All files are in [`tools/schedule-export`](../tools/schedule-export). ClearPlan itself never connects
to the schedule. Reviewers in Eclipse need no extra access, and no password is stored in ClearPlan.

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

## FHIR connector

Use this way if your department has the ARIA API (FHIR) but gives no direct access to the database.

1. Ask your ARIA administrator for a FHIR client with these three scopes and no others:
   `system/Appointment.rs`, `system/Device.rs`, `system/Patient.rs`. All three only read. A client that
   can write, for example the one for the [report upload](ARIA_REPORT_UPLOAD.md), should not be reused.
2. As the Windows user of the later task, store client ID and client secret once:

   ```powershell
   Get-Credential | Export-Clixml <protected folder>\fhir-client.xml
   ```

   Windows encrypts the secret for this user on this computer.
3. Test without writing a file:

   ```powershell
   .\Export-ClearPlanScheduleFhir.ps1 -BaseUrl https://<server>:<port>/fhir/r4 -TokenUrl https://<server>:<port>/tokenservice/connect/token -CredentialPath <protected folder>\fhir-client.xml -CheckOnly
   ```

4. Create a scheduled task with the same call, but with `-OutputPath <protected folder>\appointments.csv`
   instead of `-CheckOnly`. Every 30 minutes is a good start. Keep the interval longer than one run and
   shorter than `maximumFileAgeHours`.

The script asks for the devices of the type `RadiationDevice`, then for the appointments of each device.
Canceled appointments, no-shows and machine blocks without a patient are left out. `-Machine "Linac 1,Linac 2"`
limits the export to some machines, `-DaysAhead` sets the period (14 days by default).

If Windows does not trust the server certificate, install your internal root certificate. If that is not
possible, pass the SHA-256 fingerprints confirmed by your administrator with `-FhirCertificateSha256` and
`-TokenCertificateSha256`. Then only these certificates are accepted. The check cannot be switched off.

As with the SQL connector, an error or an incomplete answer never replaces the file.

## Report

1. Upload `ClearPlanSchedule.rdl` to your report server and select your ARIA data source.
2. Run it and compare some appointments with the schedule in ARIA.
3. Create a subscription that writes a CSV file to a protected folder, overwriting the previous one.
4. Set `"separator": ","` in `LocalPlanRules.json`.

After a change to `appointments.sql`, run `python build-rdl.py` to update the report.

## Limits

- The query has been run read-only on one ARIA database, but not yet through the PowerShell script.
  The script was tested without a database. The report has not been run on a report server yet.
- The FHIR connector was compared with the SQL query on one ARIA system on 30 December 2026. For eight days
  and six treatment devices, both returned the same 518 appointments. The start as a scheduled task with a
  stored client was tested only without a server.
- The appointment rule has not been tested in Eclipse.
- Only appointments on radiation devices are exported. Appointments of a planning CT are left out.
- The machine name must match the treatment unit of the plan, or be mapped with `machineNames`.
- The file contains patient IDs. Restrict access to the folder.
- The table structure of ARIA can change with an update. Repeat the check after each update.
- This is not clinical commissioning. Test the rule locally with known matches and mismatches.
