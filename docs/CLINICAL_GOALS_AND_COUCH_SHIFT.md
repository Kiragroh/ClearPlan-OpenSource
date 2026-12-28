# Clinical goals from three sources and couch shift

Screenshots: [Interface gallery](gui-gallery.md).

## Goal sources

ClearPlan lists goals from three sources and never mixes them up:

| Source | Origin | Evaluated by |
|---|---|---|
| Eclipse Clinical Goals | Goals assigned to the plan | Eclipse; taken over unchanged |
| Prescription | Limits of the prescription linked to the plan | ClearPlan, on the plan dose |
| Configuration | RefDB JSON or Excel constraint table | ClearPlan |

By default the first two are on. Configured goals are used when the plan has no Eclipse goals.
A prescription limit that a listed goal already checks with the same limit is counted as a
duplicate and not printed twice.

### Choosing goals

The **PQM** page switches each source and takes or ignores single goals. Several rows can be
changed at once (Ctrl or Shift), narrowed by search or status, and ignored with an optional reason.
**Ignore unmatched** leaves targets in the list, because a target without a structure is a finding.

- The choice applies to overview, counters, PDF and HTML report. It changes no result.
- Goals ignored by hand are named in the report and never counted as passed.
- Decisions about single goals belong to the open plan and are not stored. **Save as my default**
  stores the source switches only, per user.
- Chapters of a plan sum follow the source switches, not single decisions made for the sum.

### Completing a prescription

**Complete prescription …** on the PQM page lists limits that were quoted and lets you enter the goal by hand, or
add a limit that is missing. Such goals are marked as added by hand. They apply until ClearPlan is closed and are
not written to Eclipse or ARIA.

### Target goals

Target coverage needs the dose of that target. ClearPlan takes it only from the prescription linked to the plan.
With several dose levels each target keeps its own dose. The report writes the dose into the goal, for example
`V57Gy` instead of "95%". A target without a dose in the prescription is named and not evaluated.

### Goal tables in Excel

One sheet is one goal table. **Settings > Goal tables > Template …** saves an empty example with a guide sheet. The top
of each sheet says for which plans it holds; below are structure, goal, limit, tolerated limit, priority, and comment.

The clinic chooses under **Settings > General** what decides about the table: prescription name, number of
fractions, or CT protocol (the description of the CT series in Eclipse). If no table or more than one fits, ClearPlan
asks. A table applies without asking only if **Released** is set to "yes". The supplied examples are not released.
On import ClearPlan names unclear cells with sheet and cell and keeps the former file.

### What Eclipse returns for a prescription

ESAPI provides `PlanSetup.RTPrescription` with `Targets`, `TargetConstraintsWithoutTargetLevel`
and `OrgansAtRisk`. Each constraint has a type and four text fields: `Value1`, `Unit1`, `Value2`,
`Unit2`. The types are minimum dose, maximum dose, minimum and maximum DVH dose, maximum mean dose,
and free text. Free text uses the same fields, so its meaning depends on local wording.

Rules for reading:

- Dose and volume are told apart by their units, not by their position.
- A percent dose refers to the dose prescribed to that target. Without it the limit is not evaluated.
- Two limits for the same metric marked as optimal and maximum become goal and variation. The word may
  stand with the metric, the limit, or the organ name (`Bladder (2) optimal`).
- Rows of a prescription template that were left empty are skipped.
- Anything ambiguous is quoted and not evaluated. Nothing is guessed.
- Limits are not evaluated when plan and prescription have different fraction numbers, when no single
  structure matches, or when the plan has no valid dose.

### Local wording

`PrescriptionSyntax.json` (key `PrescriptionSyntaxJsonPath` in `settings.ini`) holds the local
wording. It can be edited under **Settings > Prescription · wording**, which has a test field.

| Key | Meaning |
|---|---|
| `goalWords`, `variationWords` | Words that mark the optimal and the maximum limit |
| `ignoredWords` | Words without meaning for the limit |
| `metricNames` | Local names, for example `"MLD": "Dmean"` |
| `structureNames` | Local organ names, for example `"Lens": "Lens_L, Lens_R"`; the limit then holds for each structure |
| `unitForBareV`, `unitForBareD` | Unit assumed for `V20` or `D2`; empty means the limit is not evaluated |
| `organLimitNeedsOperator` | `true`: an organ limit without a sign is not evaluated. `false`: it means "at most" |
| `rewrites` | Search patterns for other wording |

An unreadable file is reported as a data source message and the supplied wording is used.

## Couch shift

The first report page and the overview show the couch movement from the user origin to each isocenter,
seen from the foot end of the couch towards the gantry. It is calculated from the user origin, the
isocenter, and the treatment orientation. Eight orientations are supported: head or feet first, each
supine, prone, or on either side. Other orientations give no shift.

`CouchShiftReference` in `settings.ini` (**Settings > General**) sets the starting point:

| Value | Behavior |
|---|---|
| `UserOrigin` (default) | Without a user origin there is no shift, and PlanCheck reports it |
| `UserOriginOrDicomOrigin` | Without a user origin the shift starts from the DICOM origin of the CT. Choose this only where the lasers are set to it |
| `UserOriginOrMarker` | Without a user origin the shift starts from the center of a marker structure in the CT, named in `CouchShiftMarker` |
| `Off` | Overview and report leave the shift out |

A user origin that is set always takes precedence. The report names the reference it used.

`CouchShiftMarker` holds the structure name of the marker. Several names are separated by semicolons and
tried in order; `*` stands for any text, for example `Marker_Iso; REF*`. A name must fit exactly one
structure. If the marker is missing or ambiguous, there is no shift, and PlanCheck gives the reason.
ClearPlan does not fall back to the DICOM origin in this case. The marker option has been tested with
calculated examples only.

**ClearPlan cannot see whether the user origin lies on the CT markers.** PlanCheck states
this when a user origin is set. It adds two findings: user origin not set or at the DICOM origin, and treatment
orientation different from the image orientation.

In read-only Eclipse runs, the shift agreed with Eclipse's own conversion to user coordinates for
16 isocenters: head first supine, feet first supine, and feet first prone. The largest difference was
0.0005 cm. The reference was the DICOM origin. A plan with a user origin and the other orientations
have been tested with calculated examples only.

The couch angle is not part of the shift. Before clinical use, compare the shift with the printed
report of your own system for every orientation you treat.

## Setup fields for isocenter verification

Setup fields are listed first in the field table, with field size and source-to-skin distance (SSD). If a
setup field has a stored digitally reconstructed radiograph (DRR), the report prints it with jaws, a
centimeter scale, the isocenter, and the reference point of the couch shift. Two images share a page. The
**BEV / MLC** page shows the same images. Fields without a stored DRR, such as CBCT, are named in the
report. **Setup fields** next to the report button switches these pages off.

ClearPlan reads the DRR stored in Eclipse and does not calculate a new one. ESAPI returned no image
position for these DRRs, so ClearPlan centers the image on the isocenter, in the isocenter plane and not
turned with the collimator. Read-only Eclipse runs
compared 45 stored DRRs of eight plans (head first and feet first, supine) with a projection of the
planning CT. All 45 matched best in this position; mirrored, turned, or rescaled positions fitted worse.
Every setup field in these runs had a collimator angle of 0°. Prone and lateral positions have not been
compared. Check the images against your own Eclipse prints before use.

## Report layout

The page **Fields** lists for each treatment field the smallest modeled distance, the beam aperture modulation (BAM), the
mean opening, and the dose rate as mean and range. A plan with static fields prints two fields per page. Long
structure names wrap. Fields are listed by name.

Pictures use these standards, which can be changed under **Settings > Display** and **Settings > Colors**:

| Setting | Standard |
|---|---|
| CT planes | 30% isodose plus 1 cm |
| Field pictures | Largest MLC opening plus 3 cm |
| DRR brightness | 75%, so that lines stay visible on bone |
| Colors | One for each marking; structure contours keep the color of Eclipse |

### DVH curves

A curve is shown at the start if the structure

- has a clinical goal that is switched on,
- has a reference point with the same name (or a name that only this structure starts with), or
- is a target of the linked prescription. Without a prescription, this is the target volume of the plan or the only PTV.

Every curve can be ticked or unticked in the interface, and the report shows what is ticked. Switching a goal on also ticks
its structure. Groups that are always shown can be set under **Settings > Display**: all organs, all PTVs, all CTVs and ITVs,
all GTVs, and the structures selected in the Eclipse DVH. All are off at first. The chart uses the full page width. A long
table runs on to the next page. Color and line style of each curve are shown next to the structure in the table, so the
chart needs no legend.

The table also states two properties of each structure:

- **Resolution:** *high* for a high-resolution structure in Eclipse, otherwise *normal*.
- **Density [HU]:** *CT* if the values of the CT are used, or the HU value assigned to the structure (density override).

PlanCheck lists all structures in high resolution (`structure-high-resolution`) and all density overrides
(`structure-density`) as notes, including structures without a DVH curve. The couch model is named separately. These
notes are not deviations and have no priority.

### Plan header

The first page gives the pixel spacing and slice thickness of the planning CT and of the dose, the dose algorithm, and
who created and approved the plan.

- **Calculation** shows the algorithm stored in Eclipse. A plan with a dose but without an algorithm is marked
  *Imported dose*, for example from another planning system. ESAPI does not name that system.
- **Plan created** uses the creator field of the plan. If it is empty, the person of the first unapproved entry in the
  approval history is named. For an imported plan, this can be the person who imported it.
- Names appear in the local report only. They are not stored in snapshots or the review log, and a pseudonymized report
  leaves them out.

### Priority of a goal

Goals have one priority column. It shows the priority from the source, for example P1, and is left out if no goal has
one. The status and its color show whether a goal is met, within the tolerated limit, or missed.

### Eclipse warnings

The report and the interface list warnings and errors that Eclipse stored while calculating the plan, in their own section
before PlanCheck. The first page gives the number. ClearPlan reads the calculation logs of the treatment fields, also for
approved plans, and quotes the text. A message of several fields is listed once with these fields. Lines marked as
information are left out. The origin column names the step, for example dose calculation or optimization.

- Eclipse keeps no log for some fields or plans. The report says so instead of "no warnings".
- For plans that are not approved yet, messages of the Eclipse approval check are added.
- The check ID, for example `ECLIPSE-DOSE`, goes into the [review log](REVIEW_LOG.md).
- This is not every message Eclipse can show. Messages shown elsewhere are not included.

Text pages are portrait and image pages landscape. **Report landscape** prints every page wide.
PDF and HTML are available in German and English.
