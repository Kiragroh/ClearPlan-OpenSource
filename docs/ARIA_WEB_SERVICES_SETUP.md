# Set up report upload through ARIA Web Services

[Documentation](index.md) · [All ARIA upload details](ARIA_REPORT_UPLOAD.md)

ClearPlan checks the plan, creates the PDF report, and stores it in the patient's
ARIA documents with **An ARIA senden** (*Send to ARIA*). This page sets up that
last step with the ARIA Web Services (ARIA Oncology Services, "Gateway"). If your
clinic uses FHIR instead, follow [the FHIR setup](ARIA_REPORT_UPLOAD.md#site-configuration).

Upload is off until you finish these steps. It writes a document to the patient
record. It does not change or approve the plan.

## 1. What you need

Ask your ARIA administrator or Varian support for:

| Item | Example or note |
|---|---|
| Web Services license and running service | ClearPlan does not install it |
| Service address | `https://<server>:<port>/Gateway/service.svc/interop/rest/Process` |
| API key with permission to insert documents | Request a key for ClearPlan; do not reuse another program's key |
| Document type | The exact name shown in ARIA, for example `Plan report` |
| User rights | Each user needs the ARIA right to create documents |
| A test patient | For step 5 |

The computer or Citrix server that runs Eclipse must reach the server and port.

## 2. Store the API key

Do not write the key into the JSON file. Use one of these two ways:

- an environment variable named `ARIA_GATEWAY_API_KEY`, or
- a text file that only ClearPlan users can read, with this one line:

```text
ARIA_GATEWAY_API_KEY=<your key>
```

## 3. Create the configuration file

Copy `AriaUpload.WebService.example.json` to a protected local folder, for example
as `AriaUpload.json`, and fill it in:

```json
{
  "SchemaVersion": 1,
  "Enabled": true,
  "Route": "WebService",
  "GatewayUrl": "https://aria.example.org:55051/Gateway/service.svc/interop/rest/Process",
  "GatewayCertificateSha256": "",
  "GatewayWindowsAuthentication": true,
  "GatewayUserDomain": "",
  "GatewayLocalTimeAsUtc": false,
  "CredentialEnvironmentVariable": "ARIA_GATEWAY_API_KEY",
  "CredentialEnvFilePath": "D:\\ClearPlan\\Private\\aria-gateway.env",
  "DocumentTypeDisplay": "Plan report",
  "TimeoutSeconds": 45,
  "DocumentDateSafetyMinutes": 0
}
```

| Setting | Meaning |
|---|---|
| `Route` | `WebService` for this route. Without it, ClearPlan uses FHIR |
| `GatewayUrl` | Full HTTPS address, including `/Process` |
| `GatewayCertificateSha256` | Leave blank if Windows trusts the server certificate. For a self-signed certificate, enter its SHA-256 fingerprint (64 characters, no colons), confirmed by your IT team. Certificate checks cannot be switched off |
| `GatewayWindowsAuthentication` | `true` signs in with the Windows account that runs Eclipse. Use `false` only if your service accepts the API key alone |
| `GatewayUserDomain` | Only needed if Eclipse user IDs have no domain. `CLINIC` turns `jdoe` into `CLINIC\jdoe` |
| `GatewayLocalTimeAsUtc` | Set to `true` only if the test document appears in ARIA with a time shifted by your UTC offset |
| `CredentialEnvFilePath` | Path of the key file from step 2. Leave blank if you use the environment variable |
| `DocumentTypeDisplay` | Exact ARIA document type |
| `DocumentDateSafetyMinutes` | Sets the document date back by 0–60 minutes if ARIA rejects it as being in the future |

In JSON, write each backslash twice.

## 4. Tell ClearPlan where the file is

Open **Einstellungen** (*Settings*), section **ARIA · Berichtversand** (*ARIA · Report transfer*),
and enter the path of `AriaUpload.json`. This sets `Paths.AriaUploadConfigJsonPath`
in `settings.ini`. The button **An ARIA senden** is then available for an open plan.
It stays off in privacy mode and in the sandbox.

## 5. Test with a test patient

1. Open a plan of the test patient and choose **An ARIA senden**.
2. Compare patient, plan, document type, template name, and author in the
   confirmation window, then confirm.
3. Open the patient's documents in ARIA. Check that the PDF opens and that patient,
   document type, author, date, and template name are correct.
4. Repeat this with a second user and after every ARIA or ClearPlan update.

Release the upload for routine use only after this test.

## What ClearPlan sends

One `POST` with the header `ApiKey` and this content:

```json
{
  "__type": "InsertDocumentRequest:http://services.varian.com/Patient/Documents",
  "PatientId": { "ID1": "<patient ID>" },
  "DateOfService": "/Date(<milliseconds since 1970, UTC>)/",
  "DateEntered": "/Date(<milliseconds since 1970, UTC>)/",
  "BinaryContent": "<PDF, Base64>",
  "FileFormat": 10,
  "AuthoredByUser": { "SingleUserId": "<DOMAIN>\\<user>" },
  "SupervisedByUser": { "SingleUserId": "<DOMAIN>\\<user>" },
  "EnteredByUser": { "SingleUserId": "<DOMAIN>\\<user>" },
  "TemplateName": "PQM_<plan ID>",
  "DocumentType": { "DocumentTypeDescription": "<document type>" }
}
```

`FileFormat` 10 means PDF. All three user fields contain the user who is signed in
to Eclipse. ClearPlan does not approve the document. The authoritative field
description is the ARIA Oncology Services documentation for your ARIA version,
available to customers through [MyVarian](https://www.myvarian.com/login).

## Results and problems

| Message or symptom | What to do |
|---|---|
| "ARIA hat den Bericht angenommen" (*accepted*) | The service reported no error. ClearPlan does not read the document back on this route, so check it in ARIA |
| Access refused, HTTP 401 or 403 | Check the API key and the user's ARIA rights |
| `GatewayError` | Check the patient ID, exact document type, user ID with domain, and API key |
| Result unclear (*unklar*) | Do not send again. Look in the patient's documents first. ClearPlan blocks another upload for this plan. After the check, an administrator moves the receipt file with that time stamp from `AriaUploads/Receipts` to an archive folder |
| Upload does not start | Check the address, certificate, and key file. If an earlier result is unclear, resolve it first |
| Author is wrong or rejected | Set `GatewayUserDomain` or correct the user link in ARIA |

ClearPlan never repeats an upload by itself. PDFs and receipts are kept in
`ReportsDirectory/AriaUploads`. They are confidential.

## Differences from the FHIR route

| | ARIA Web Services | FHIR |
|---|---|---|
| Sign-in | API key, plus Windows account if required | OAuth client |
| Patient and author | Sent as IDs; ARIA checks them | Looked up and matched before sending |
| After sending | Service answer only | Document and PDF are read back and compared |

## Test status

The request, error handling, and receipts were tested with simulated answers.
In December 2026, the upload client of ClearPlan v3.4.0 sent one PDF report to a test patient on an ARIA server.
ARIA accepted it, and the stored file was identical to the one sent. Document type and time were correct.
The client was started outside Eclipse. The upload button inside Eclipse has not yet been tested with this route.
Step 5 is therefore required at every site.
