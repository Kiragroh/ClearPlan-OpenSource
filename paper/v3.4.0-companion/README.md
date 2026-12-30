# ClearPlan v3.4.0: paper companion

Only the parts that changed since the [v3.3.0 companion](../v3.3.0-companion/README.md).

## S4_recalculation

**Target outlines.** All values are the area in which two outlines differ, divided by their
union, at the first control point. The comparison partner is the outline from Eclipse.

The reference program of 3 November 2026 stacked the contours as flat slabs. At 2 mm slice
spacing, this alone gives a mean error of 2.9% for a sphere of similar size, whose exact outline is known.
The reference therefore exceeded the 3% limit for the double-layer plan (3.12% and 3.15%).
We changed the reference after seeing this result: neighboring contours are now joined by
straight lines, as in a surface model. The limit and the half-slice extension at both ends are unchanged.

`target_outlines.csv` lists the old and new reference and the v3.4.0 calculation itself.
All corrected values are between 1.1% and 2.2%. Leaving out the end extension keeps the reference
below 2% as well.

- `python/k1_reference.py`: corrected reference; the earlier version remains as `stepped_silhouette`.
- `python/test_k1_reference.py`: includes the sphere test.
- `clearplan_core_check.cs`: runs the ClearPlan calculation library on the exported phantom geometry.
  The surface is joined from the contours, not taken from Eclipse. This was an offline check before the runs below.

**Native runs with v3.4.0.** On 27 December 2026, ClearPlan v3.4.0 read both phantom plans in
Eclipse (read-only). All 41 comparisons with the independent recalculation were within the limits in
`tolerances.json`: 21 for the single-layer plan and 20 for the double-layer plan.
`native_comparison.csv` lists every value. It also has six rows for the small-aperture fraction,
which only the review log stores. They were within the limit but are not counted. The runs used the entry point and goal table (revision 1)
from the v3.3.0 companion. The reference used the dose, contours and leaf positions exported on
3 November 2026.

A first run that day left CV20 of the double-layer plan empty. Eclipse reported a sampling coverage
of 1.0005, and a new check accepted no value above 1. We corrected the check, added a test and
repeated both runs. The results are from the repeated runs.

**Repeat with v3.4.1.** Version 3.4.1 changes only how reports name the grade of a deviation. On the
same day, it read both phantom plans in Eclipse again. All plan values were identical to those of
v3.4.0, and all 41 comparisons were again within the limits.

**Repeat with v3.5.0.** Version 3.5.0 adds a schedule export and changes no calculation. On the same day,
it read both phantom plans in Eclipse, again with identical plan values and all 41 comparisons within the
limits.

**Repeat with v3.6.0.** Version 3.6.0 adds a report for plan sums and an appointment preview. On the same
day, it read both phantom plans in Eclipse, again with identical plan values and all 41 comparisons within
the limits. The comparisons cover single plans, not plan sums.

**Repeat with v3.7.0.** Version 3.7.0 adds goals from the prescription, the couch shift and a new report
layout. On December 28, 2026, it read both phantom plans in Eclipse, again with identical values and all 41
comparisons within the limits.

**Repeat with v3.7.1.** Version 3.7.1 changes how the clearance view is drawn and no calculation. On
December 30, 2026, it read both phantom plans in Eclipse, again with identical values and all 41
comparisons within the limits. 
**Repeat with v3.8.0.** Version 3.8.0 adds a FHIR connector for appointments and changes no calculation. On
December 30, 2026, it read both phantom plans in Eclipse, again with identical values and all 41
comparisons within the limits. `native_comparison.csv` applies to all seven versions.

**CV threshold.** Since v3.4.0, CV20 includes tissue at exactly 20 Gy. The two CV20 comparisons in
`native_comparison.csv` use this definition in ClearPlan and in the reference. In these phantoms no
measurable volume lies at exactly 20 Gy, so the values equal those of the earlier definition. The
boundary itself is tested with synthetic dose distributions in `ClearPlan.Core.Tests`. The export
contains V20 only; the direct ESAPI column is therefore empty for CV20.
