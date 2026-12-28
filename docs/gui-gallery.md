# Interface gallery

[Documentation](index.md) · [Clinical goals and couch shift](CLINICAL_GOALS_AND_COUCH_SHIFT.md) · [Settings gallery](settings-gallery.md)

These are unretouched captures of the English interface with the public synthetic scenario
`goal-sources`: a generated chest with a lung target and two dose levels. CT, structures, dose, and
projections come from the same mathematical model.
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

**Complete prescription …** adds limits that are missing in the prescription or that ClearPlan could not
read. They are marked as added by hand and kept until ClearPlan is closed. Eclipse and ARIA stay unchanged.

## PlanCheck

Each finding has a priority (minor or major, only if it is not met), a message, a status, and a check ID. The
ID stays the same over time, so the [review log](REVIEW_LOG.md) can count it. The two setup findings cover the user
origin and the treatment orientation.

![PlanCheck page with five findings](images/gui/gui-plancheck.png)

## Eclipse warnings

Warnings and errors that Eclipse stored while calculating the plan, quoted with the fields they belong to. The number is
shown on the left. [What is read](CLINICAL_GOALS_AND_COUCH_SHIFT.md#eclipse-warnings).

![Page with two generated example warnings, their fields, and their origin](images/gui/gui-warnings.png)

## Dose-volume histogram

Structures with a goal, a reference point, or a prescribed dose are ticked at the start. The table follows the structures
selected on the right. It also shows which structures are in high resolution and which have an assigned HU value.

![Dose-volume histogram with structure list and statistics](images/gui/gui-dvh.png)

## Treatment fields

The BEV / MLC page shows the opening of each field over the DRR with the target outlines. The frame follows the
largest MLC opening of the field plus a margin (standard: 3 cm). Colors and margin can be changed in the settings.

![Treatment field with jaws, MLC opening, and two targets](images/gui/gui-beam.png)

## Setup fields

The BEV / MLC page also shows the setup fields: the stored DRR with jaws, isocenter, and the reference
point of the couch shift. [What the report prints](CLINICAL_GOALS_AND_COUCH_SHIFT.md#setup-fields-for-isocenter-verification).

![Setup field with jaws, isocenter, and user origin](images/gui/gui-setup-field.png)

## CT views

Three planes with contours and isodoses. The section shows the full CT, the isocenter, or a chosen
isodose with a margin (standard: 30% isodose and 1 cm). Isodose levels and colors can be edited.

![Axial, coronal, and sagittal view of the synthetic phantom](images/gui/gui-ct-views.png)
