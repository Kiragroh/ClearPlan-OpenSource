# Interface gallery

[Documentation](index.md) · [Clinical goals and couch shift](CLINICAL_GOALS_AND_COUCH_SHIFT.md) · [Settings gallery](settings-gallery.md)

These are unretouched captures of the English interface with the public synthetic scenario
`goal-sources`. CT, structures, dose, and prescription are calculated from simple geometric shapes.
**No patient data are included.** The images illustrate the software and are no evidence of clinical
validation. See [provenance](images/gui/provenance.json).

## Overview

One page shows the open plan, data sources, couch shift, goals, and checks. The counters on the left
show how many goals and checks are met. The header creates the report and selects its language,
images, and page orientation.

![Overview with data sources, plan, couch shift drawings, and goals](images/gui/gui-overview.png)

The **couch shift** card gives the direction in words and as a drawing for each isocenter.
[How it is calculated and what is not checked](CLINICAL_GOALS_AND_COUCH_SHIFT.md#couch-shift).

## Goals from three sources

Each goal names its source: Eclipse Clinical Goals, prescription, or local configuration.

- Switch a source on or off, or show limits that are already covered.
- Select one or more rows, then **Ignore selected**, **Take selected**, or **Selected only**.
- Narrow the list by search or status. Enter a reason when you ignore a goal.
- **Reset** returns to the standard selection.

The selection changes overview, counters, and report. It never changes a result. The report names
goals ignored by hand. [Rules in detail](CLINICAL_GOALS_AND_COUCH_SHIFT.md#choosing-goals).

![Goal page with source switches, one ignored goal, and rows from a source that is off](images/gui/gui-goal-selection.png)

## Prescription wording

**Settings > Prescription** defines how free text in the prescription is read. The field at the top
shows the result for a sample text at once. Ambiguous text is quoted and not evaluated.
[All keys](CLINICAL_GOALS_AND_COUCH_SHIFT.md#local-wording).

![Settings page with test field, local words, metric names, and organ names](images/gui/gui-prescription-wording.png)

## PlanCheck

Findings are listed with status, severity, code, and category. The two setup findings cover the user
origin and the treatment orientation.

![PlanCheck page with four findings](images/gui/gui-plancheck.png)

## Dose-volume histogram

The table follows the structures selected on the right.

![Dose-volume histogram with structure list and statistics](images/gui/gui-dvh.png)

## Setup fields

The BEV / MLC page also shows the setup fields: the stored DRR with jaws, isocenter, and the reference
point of the couch shift. [What the report prints](CLINICAL_GOALS_AND_COUCH_SHIFT.md#setup-fields-for-isocenter-verification).

![Setup field with jaws, isocenter, and user origin](images/gui/gui-setup-field.png)

## CT views

Three planes with contours and isodoses. The section shows the full CT, the isocenter, or a chosen
isodose with a margin of 1 cm. Isodose levels and colors can be edited.

![Axial, coronal, and sagittal view of the synthetic phantom](images/gui/gui-ct-views.png)
