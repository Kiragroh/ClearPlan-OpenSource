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
  The surface is joined from the contours, not taken from Eclipse.
  Monitor units, open area, small-aperture fraction, and PAM were repeated with v3.4.0 in this way
  (26 of the 47 comparisons) and stayed within their limits.
- The other 21 comparisons need the dose-volume data of Eclipse. They were done with an earlier build.
