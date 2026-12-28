# Settings gallery

[Documentation](index.md) · [Configuration guide](configuration-guide.md) · [Interface gallery](gui-gallery.md)

These are the actual English windows with the supplied example files and a demo user. No patient data
are included. The images are no evidence of clinical validation. See [provenance](images/settings/provenance.json).

## Overview

Each area has its own window. **Import** and **Export** carry a setting to another computer.
**History** shows earlier states and restores them. Files are kept in the background; nobody needs to edit
them by hand.

![Overview with edit, import, export, and history for each area](images/settings/settings-overview.png)

## Edit and save

A window shows fields instead of file text. **Show as JSON** opens the file text for experts. ClearPlan
checks the entries on saving and creates a new version. An optional note says why.

![Window for local plan rules](images/settings/settings-local-plan-rules.png)

![Window for isodose levels and colors](images/settings/settings-isodoses.png)

## Go back to an earlier state

Every version keeps time, user, and note. Restoring saves the chosen state as a new version, so nothing is
lost. [How versions are stored](CONFIGURATION_HISTORY_STORE.md).

![History of the isodose settings with two versions](images/settings/settings-history.png)

## Prescription wording

These words define how free text in the prescription is read. The field at the top shows the result for a
sample text at once. Ambiguous text is quoted and not evaluated.
[All keys](CLINICAL_GOALS_AND_COUCH_SHIFT.md#local-wording).

![Window with test field, local words, and metric names](images/settings/settings-prescription-wording.png)

## Structure names

Local names are assigned to a standard name. No structure is renamed in the planning system. German names
in this example belong to the supplied file. [Aliases](STRUCTURE_ALIASES.md).

![Window with standard names and local names](images/settings/settings-structure-aliases.png)

## Display and colors

**Display** sets the picture frame for CT planes and field pictures and the DVH curves that are always shown. **Colors** sets the color of every marking
in the pictures and the brightness of the DRR; the example picture follows at once. Both can be saved for
one user or as default for everyone.

![Display page with picture frame and DVH curves](images/settings/settings-display.png)

![Colors page with example picture](images/settings/settings-colors.png)
