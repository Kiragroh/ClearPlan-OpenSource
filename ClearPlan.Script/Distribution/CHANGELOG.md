# Changelog

## [3.8.0.0] Appointments through FHIR

- New read-only FHIR connector for ARIA that writes the CSV file for the appointment rule (PC201). It is an alternative to the SQL connector for departments with the ARIA API. An incomplete answer never replaces the file.
- Calculations, plan checks, reports and interface are unchanged. Not a commissioned clinical release.

## [3.7.1.0] Clearer clearance view
- C-arm machines: the path of the gantry head is drawn as a tube around the isocenter instead of a net of contours. It has one strip per checked position; clear strips are faint, yellow and red strips stand out. The report looks more from the side, so that the rotation is seen around the treated part of the patient. A thin line on the body marks the plane in which the beam axis turns. The edges of the drawn head now have the same color as its strip.
- Ring and C-arm machines show the estimated dose rate in the same way: radial bars in MU/min, one per control point. Before, ring machines showed bars in MU per degree and C-arm machines a band.
- Three labels of the ring view that stayed German in the English view are now translated.
- Calculated distances and results are unchanged. All 41 phantom comparisons were repeated with this version in Eclipse and stayed within the limits. Not a commissioned clinical release.

## [3.7.0.0] Goals from three sources, couch shift, new report layout
- Clinical goals now come from Eclipse, the linked prescription and the configuration. Each source and each goal can be switched on or off; ignored goals are named in the report. See docs/CLINICAL_GOALS_AND_COUCH_SHIFT.md.
- Prescription limits, including free text, are read through ESAPI. The local wording is configurable in the settings; ambiguous limits are quoted, not evaluated. Local organ names can point to one or several plan structures.
- Added the couch shift from the user origin to each isocenter, with drawings, and two setup checks. ClearPlan cannot check whether the user origin lies on the CT markers. Without a user origin, a site setting (`CouchShiftReference`) can allow the DICOM origin or a named marker structure as reference; a missing or ambiguous marker gives no shift.
- Setup fields for isocenter verification: listed in the field table with field size and SSD; stored DRRs are shown in the report and the interface with jaws, scale, isocenter and the reference point of the shift. ClearPlan does not calculate these images.
- New report layout: plain tables, setup and fields on the first page, text pages portrait and image pages landscape. A landscape option remains.
- New section for warnings that Eclipse stored while calculating a plan, in the report (before PlanCheck, number on the first page) and as a page of the interface. Missing logs are named.
- DVH curves at the start: structures with an active goal or a reference point and prescribed targets. Everything can be unticked; the report shows what is ticked. Settings can always add all organs, PTVs, CTVs/ITVs, GTVs or the Eclipse DVH selection. Before, all PTVs and the Eclipse selection were always shown.
- The DVH uses the full page width with round dose steps; its table is smaller and may continue on the next page. The table shows color and line style of each curve instead of a legend in the chart. CT planes are drawn smoothly instead of in blocks.
- Removed requests such as "check before use" from report and interface. The reference of the couch shift is still named.
- Settings: each area has its own window with import, export and history. Saving creates a new version; a former one can be restored. Files are kept in the background.
- Goal tables: one Excel sheet per table, with templates in German and English. The clinic chooses whether prescription name, number of fractions or CT protocol selects the table. A table applies without asking only when it is released.
- Target goals use the dose of each target from the linked prescription and are written with the dose. Missing or unreadable limits can be completed by hand until ClearPlan is closed.
- A goal for a paired organ in a goal table (for example Lens_L/R) now gives one row per side when both sides are contoured. Before, such goals counted as ambiguous and were only included in the number of hidden goals.
- A criterion without a unit, such as D35, is reported as not readable and shows no achieved value. Before, the number of the criterion itself appeared as the achieved value; the goal was already marked as not assessed.
- A goal without an achieved value names the reason when Eclipse samples less than 90% of a small structure, for example a lens.
- Plan checks show a priority (minor, major) and a fixed check ID instead of a category. Folder and key of the review log can be set in the settings.
- Goal tables have one priority column, the priority of the goal itself. Whether a goal is within the tolerated limit or missed is shown by the status alone; "minor" and "major" are now used for plan checks and Eclipse warnings only.
- The first page gives pixel spacing and slice thickness of CT and dose, the dose algorithm (also for electrons), and who created and approved the plan. A dose without an algorithm in Eclipse is marked "Imported dose". Before, the names were lost after the field analysis.
- The DVH table names high-resolution structures and assigned HU values (density overrides). PlanCheck lists both as notes.
- New page per field: smallest modeled distance, BAM, mean opening, and mean and range of the dose rate. CT planes zoom to the 30% isodose plus 1 cm, field pictures to the largest MLC opening plus 3 cm; both can be changed.
- Clearance picture for C-arm machines: the gantry head is drawn as a body with its name, the beam axis, and the smallest distance in mm. The report looks from the foot end towards the gantry, from the side opposite to the head. Before, only the thin front edge of the head was visible. The head has the size of the configured model, and the calculation is unchanged. The German view now says "Frei" instead of "Clear".
- Arcs are checked every 5° instead of every 10°, plus the start and end of the arc. For C-arm machines, the picture shows the head at the start of the field and its front contour at every checked position in green, yellow, or red. The heading names the gantry angle with the smallest distance.
- Clearance picture for C-arm machines: the dose rate along the arc is drawn as one narrow band outside the contours. Its brightness follows the value in MU/min. The legend says whether the course is estimated. Without a course, MU per degree are shown and named. The picture for ring machines is unchanged.
- Colors of all markings in the pictures and the DRR brightness can be changed. Jaws are now orange with a dark edge instead of yellow, and DRRs are drawn at 75% brightness. A dose level has the same color in all CT planes.
- The report is now called Plan Report. Long structure names wrap, fields are listed by name, and static fields share a page in pairs.
- New synthetic chest phantom for demonstration and tests, with two dose levels.
- The review pages are fully available in English. Added an interface gallery (docs/gui-gallery.md).
- Run read-only in Eclipse. The shift agreed with Eclipse for 16 isocenters in three orientations, with the DICOM origin as reference. The position of 45 stored DRRs was compared with the planning CT (head first and feet first, supine). Not yet tested in Eclipse: a plan with a user origin, the marker setting, and a plan with Eclipse Clinical Goals. All 41 phantom comparisons were repeated with this version in Eclipse and stayed within the limits. Not a commissioned clinical release.

## [3.6.0.0] Plan sum report and appointment preview
- Added a report for plan sums: the sum with dose goals, CT planes with isodoses, and dose-volume histogram first, then one chapter per plan with prescription, checks, field views, and collision. Dose goals are read on the sum only for a sequential boost; otherwise the report gives the reason and lists the goals per plan. Physical dose, no EQD2 conversion. See docs/PLAN_SUM_REPORT.md.
- Switching plans: sums are listed first and name their plans, the open plan is preselected, and a plan that cannot be read no longer blocks the list.
- The appointment rule (PC201) also shows the next and last appointment in the export, the number of appointments and days, the weekdays in between without an appointment, and later appointments on another machine. The status still depends on the next appointment alone.
- The plan sum report was run read-only in Eclipse for one sequential boost; sums that are not a boost were tested with synthetic data only. The appointment preview was tested with synthetic appointments only.
- Calculations and checks of single plans are unchanged from 3.5.0. Not a commissioned clinical release. All 41 phantom comparisons were repeated with this version in Eclipse.

## [3.5.0.0] Schedule export for the appointment rule
- Added a read-only SQL connector and a report definition for ARIA that write the CSV file for the appointment rule (PC201). Both use the same query. ClearPlan itself still does not connect to the database. See docs/SCHEDULE_EXPORT.md.
- The query was run read-only against one ARIA database, but not yet through the PowerShell script. The report has not been run on a report server, and the appointment rule has not been tested in Eclipse.
- Calculations, checks, reports and the review interface are unchanged from 3.4.1. Not a commissioned clinical release. All 41 phantom comparisons were repeated with this version in Eclipse.

## [3.4.1.0] Minor and major deviations in the report
- PDF and HTML reports now grade deviations: "Variation (minor)" when a goal is missed but the variation limit is kept, "Not met (major)" when that limit is also missed or none is set. A note below the goal table explains both. Plan checks use the grade of each rule.
- Before, the PDF showed "Warning" and "Error" for the same two grades, and the HTML report showed none. Calculations, goal limits, stored status codes and the review interface are unchanged.
- Not a commissioned clinical release. All 41 phantom comparisons were repeated with this version in Eclipse.

## [3.4.0.0] Local plan rules, field-start view, clinical goals
- Added four optional local rules without programming: appointment on another machine (CSV export), gating, cardiac implant and beam energy, and couch structure. All are off by default; missing data never passes. See docs/LOCAL_PLAN_RULES.md.
- Fixed: the CT approval check now runs for every plan. In v3.3.0 it had no effect with the public calculator, because it waited for a code that only a local calculator produced.
- Added the field-start view with target outlines, both leaf layers and their shared opening, and the smallest modelled distance per field with gantry and couch angle.
- Eclipse Clinical Goals now take precedence; RefDB goals are used when a plan has none. Report texts are available in German and English, with status symbols.
- Added report upload through ARIA Web Services (InsertDocument) next to FHIR, with the same confirmation, single send and receipts. Off by default; tested with simulated answers and one test upload to an ARIA server, not yet from inside Eclipse. See docs/ARIA_WEB_SERVICES_SETUP.md.
- Changed: complementary volume goals such as CV21Gy[cc] now include tissue at exactly the threshold dose, as defined in TG-263. Recheck existing CV goals. See docs/configuration-guide.md.
- Removed: small-aperture fraction from report and review interface. The review log still stores it.
- Not a commissioned clinical release. All 41 phantom comparisons were repeated with this version in Eclipse. The optional local rules and the upload button have not been tested inside Eclipse.

## [3.3.0] Review log and revised review interface
- Added the structured review log (five linked CSV tables, pseudonymised identifiers, rule-set fingerprint, report SHA-256), the SQLite importer with example views and retrospective evaluation with the same rules; see docs/REVIEW_LOG.md.
- Revised the review interface: task-grouped navigation, status chips, summary tiles, consistent spacing and English texts; dose views fitted to a chosen isodose plus 1 cm; BEV modes DRR, PTV contour and MLC only, collimator at its planned angle; collision playback with the MLC opening following the arc.
- Added a DVH statistics table (volume, Dmin, D98, D50, Dmean, D2, Dmax) to the interface and the PDF report, display preferences stored globally and per user, and a sandbox mode for a stored test-plan snapshot marked as non-clinical.
- Phantom check: with the verification configuration, goal entries, plan parameters and check findings were identical to the verified build. This is not a commissioned clinical release.

## [3.2.0-dev.20260916.1] Display language and exact CT approvals
- Added a shared German/English selector, display-only labels and plot refresh. Reports capture their display language independently of later GUI changes; clinical identifiers, numeric values and canonical status codes are not renamed.
- Added a versioned exact manufacturer/model/serial/HU-calibration approval configuration with an empty public starter. Missing, invalid, disabled or absent approvals cannot pass. Native integration is deliberately limited to the documented legacy fallback tuple; other private checks are unchanged.
- Added synthetic CT-policy and GUI/HTML/PDF language round-trip regressions. This remains development source requiring local commissioning; no clinical assets or local approval tuples are distributed.

## [3.2.0-dev.20260915.7] Development source snapshot
- Added editable isodose percentages/colors and visibility, one shared GUI legend, synchronized PDF/HTML presentation, and versioned defaults.
- Added optional read-only sampled geometry playback with body/support distances, a CP-linked MLC inset and separate gantry/couch orientation views. Public catalogs contain no local device dimensions; the display is not clinical collision clearance.
- Compacted field report pages, preserved one main DVH, improved dual-layer MLC colors and fixed-field-opening display, and refined document metadata.
- Kept private PlanCheck implementations, clinical captures, local headless/deployment tooling and site-specific device catalogs outside the public tree. This is not a new commissioned release.

## [3.2.0.0] Integrated plan analysis and publication fixtures (unreleased candidate)
- Expanded the read-only review with target-specific PAM, physical single-/jawless dual-layer MLC geometry, Paddick CI and reciprocal, GI/HI, total MU and distinctly labeled estimated dose-rate trajectories. Automatic PAM compares eligible PTVs without changing TPS assignments.
- Added three-plane CT dose/structure overlays, optional field-start BEV/DRR report panels, compact single-plan PDF and offline HTML quicklook, separate comparison-plan selection and shared structure visibility.
- Improved focused DVH sizing, outside legends, hover contrast and reset behavior; unmatched rows are hidden by default but remain editable in structure mapping.
- Added versioned settings/configuration history for aliases, default constraints, field nomenclature, target rules and enabled checks, with safe restore-as-new-revision and explicit missing/ambiguous states.
- Added two patient-free publication fixtures using coherent analytic phantom definitions, while retaining the original seven scenarios and ESAPI manuscript sandbox. Phantom dose is not calculated from apertures and does not establish physical or clinical validation.
- Added optional, disabled-by-default ARIA report-document upload with patient/provider binding, durable audit receipts and verification; treatment-plan inspection remains read-only.
- Expanded portable regression coverage and release evidence collection to record actual executions, tested-input hashes and explicit stock-source skips. Final release, manuscript and clinical-commissioning gates remain pending; no test-count claim is inferred from registrations.

## [3.1.0.0] Simulator-backed technical-note release (GitHub v3.1.0)
- Added the standalone, vendor-free ClearPlan Simulator with seven deterministic synthetic scenarios, watermarked PDF reports, DVH export, reproducible captures, and no clinical source data.
- Added the versioned neutral `ReviewSnapshot` contract shared by the simulator and the read-only Eclipse/ESAPI host.
- Unified the clinical overview, focused PQM/PlanCheck/field/DVH pages, structure mappings, field-ID/name conformance, source status, and report action on the same validated review model.
- Added an integrated `mixed-review` publication scenario with analytically generated DVHs and explicit injected PlanCheck, field-name, mapping, and optional-source deviations.
- Bounded optional network source loading, retained the last valid catalog/workspace, and made PQM mapping and constraint-table changes transactional.
- Added an illustrative, unvalidated, read-only RayStation snapshot adapter with 20 Python safety and contract tests; it is not a commissioned clinical implementation.
- Expanded the C# executable harness to 118 tests and added simulator, path-timeout, transaction, shared-workspace, privacy, and release validators.
- Added the reproducible ZMP Short Communication manuscript, three patient-free figures, machine-readable evidence, and public v3.1.0 citation metadata.

## [3.0.0.4] Report and field-status clarity
- Added the real PDF report action directly to the integrated overall review.
- Split field conformance into visible `ID okay`/`ID ändern` and independent name status columns.
- Made the field-name token order explicit as angle, optional table angle, then UZ/GUZ direction.
- Added regression coverage for duplicate arc names with a non-zero table angle.
- Expanded the source-independent harness to 55 tests.

## [3.0.0.3] Integrated review surface
- Replaced the card-only quick overview with a vertically scrollable overall review containing plans, mapped PQMs, PlanCheck findings, field conformance, and a wide DVH.
- Made the resolved PQM structure visible as durable text in both overall and detail views.
- Added plan-aware expected field IDs while retaining the PlanFieldNamer-compatible name rules and reporting ID/name conformance separately.
- Moved DVH default selection out of realized WPF checkbox containers and synchronized separate overall/detail plot models.
- Placed the DVH legend inside the plot and removed the saturated blue navigation-selection banner.
- Expanded the source-independent harness to 54 tests.

## [3.0.0.2] PQM review stability
- Replaced visual-tree checkbox indexing with observable PQM view-model state during initialization, reporting, and CSV export.
- Prevented unrealized or filtered DataGrid rows from causing an `ArgumentOutOfRangeException` while opening a plan.
- Restricted the runner's path-failure classification to actual I/O, access, path-format, and security failures.
- Added a clinical build override and provenance manifest so the deployed DLL is demonstrably compiled from the preserved clinical PlanCheck source.
- Added a runtime-file lock preflight so a running shared Runner blocks deployment before any copy starts.
- Added regression coverage for wrapped I/O failures, collection-index failures, and unsafe PQM checkbox access.
- Expanded the executable harness to 48 tests and added a PQM review safety validator.

## [3.0.0.1] Central path settings and runner resilience
- Moved every file-system path into one editable `settings.ini`; `settings.json` now contains non-path options only.
- Exposed all RefDB, Excel, template, output, log, state, support-file, prescription, and PlanCheck resource paths on the ClearPlan settings page.
- Removed the obsolete `variancom` default from the clinical configuration and added deployment validation against its reintroduction.
- Added local writable fallbacks for optional logs, reports, exports, and state files when a configured network path is unavailable.
- Prevented optional plan-selection logging failures from closing ClearPlan.
- Added runner-level controlled error reporting with a local `Logs\RunnerErrors.log`.
- Expanded the executable harness to 46 tests and added runner/path resilience validation.

## [3.0.0.0] Constraint sources and Clinical Blueprint
- Added a source-independent constraint catalog with read-only RefDB JSON and Excel XLSX adapters.
- Added automatic RefDB-first loading with a visible Excel fallback plus strict explicit source modes.
- Added deterministic structure alias and laterality resolution with ambiguity reporting.
- Added plan-context constraint-table selection with a documented reason and confirmation for uncertain results.
- Replaced active CSV defaults with `ClearPlan_DefaultConstraints.xlsx`; legacy CSV files remain migration inputs only.
- Added a read-only PlanFieldNamer-compatible field-name page and executable examples for static, arc, couch-angle, UZ/GUZ, ordering, tolerance, and duplicate cases.
- Added the Clinical Blueprint navigation with a combined quick overview and complete PQM, PlanCheck, field-name, DVH, and settings pages.
- Added editable settings for source and operational paths with validate-before-save behavior.
- Styled the existing EsapiEssentials desktop runner with fail-open Clinical Blueprint resources without replacing its ESAPI lifecycle.
- Added deployment safeguards that preserve an independently governed clinical PlanCheck.
- Expanded build, migration, Office-content, UI-distinctiveness, and read-only validation.

## [2.9.3.1] Open-source starter refresh
- Added a human-readable `settings.json` with local default paths for logs, reports, exports, state files, changelog, and feedback guidance.
- Simplified the default `ErrorCalculator` profile to a small set of general starter checks instead of site-specific nomenclature and network-dependent rules.
- Added three lean starter PQM tables for conventional plans, hypofractionated plans, and plan sums.
- Reworked the Help menu so Change Log and Feedback open dedicated content instead of reusing the anonymize handler.
- Added privacy-safe defaults for logs, generated filenames, and local version tracking.
- Replaced site-specific user-domain handling with configurable identifier handling.
- Removed hard dependencies on clinic-specific network shares for the common onboarding workflows.

## [Compatibility notes]
- Existing path keys and legacy aliases in `[Paths]` are imported into the authoritative `settings.ini` model.
- Non-path options continue to be read from `settings.json`.
- Existing site-specific PQM tables can stay in `ConstraintTemplates`; the starter templates are just preferred defaults.
