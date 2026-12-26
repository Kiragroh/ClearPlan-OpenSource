# Field-start overlays and minimum distances

Available since v3.4.0. The display does not change plan objects, prescriptions, goal thresholds, the modulation calculation, collision models or clearance decisions.

The outlines at field start come from Eclipse. In two phantom plans, the ClearPlan projection used for the modulation metric differed from them by 1.1% to 2.2% of the area ([details](../paper/v3.4.0-companion/README.md)).

## What appears in the viewer and report

In **BEV & MLC**, choose the background and planning target volume (PTV) outlines separately. The same choices apply to HTML and PDF. The report switch **Field start in report** omits the image without dropping the dose-rate and area plots. The multileaf collimator (MLC) is visible in each image mode if geometry is available. The script's **Settings → Display** stores the defaults. The stand-alone simulator is session-only.

| Background | PTV outlines | Display |
|---|---|---|
| On | On | Projection, mapped targets and MLC |
| On | Off | Projection and MLC |
| Off | On | Mapped targets and MLC |
| Off | Off | MLC only |

The first sample of a field is control point 0, even when the opening is closed. For an explicitly mapped target the adapter requests its native isocenter-plane outline at field start. Repeated goals for a target do not create repeated labels. Multiple disjoint paths that belong to one structure remain part of that outline. When explicit target mapping is absent the available target geometry is used. Do not copy the outline to other angles or another field. The plan aperture modulation metric continues to use its original inputs. A missing projection in a stored case is not replaced with a generated background. The independent layer thumbnails remain available for other control points with valid geometry.

### Reading a field

* **One layer:** the leaf tips define openings in physical strips. Moving jaws clip those strips. The jaw coordinates and the open area refer to the isocenter plane.
* **Two layers:** the three panes show the two separate openings and the area they share. A fixed field boundary is not a moving jaw. Intersect the actual strip intervals: the two leaf grids can be offset, so pairing equal leaf numbers is invalid. The common pane uses the original effective aperture. All three panes use one scale and the same rotation within a frame. The scale may change between control points.
* The projection background and physical leaves use a shared orientation and isocenter. A calibrated transform is used where present. The envelope and markings are not a fluence map, delivered dose or treatment clearance.
* **Dose rate:** the nominal MU/min setting is not a trajectory. With an estimated profile, the interval time is the larger of the gantry travel time at the configured speed limit and the time needed to deliver the interval's monitor units (MU) at the nominal rate. Divide the interval MU by that time in minutes. This is a segment average, not a trajectory log. The estimate omits acceleration, dose-rate ramps, pauses and leaf/jaw speed constraints. Check local limits before using the profile. A valid zero remains zero; CP 0 has no preceding segment. The x-axis is control point index, not elapsed time. The nominal value alone never supplies a curve.

### Collision preview

A C-arm result refers to the minimum available conservative model bound among sampled poses. Read the gantry and couch **from that same row**. An interpolated sample is not a measured pose. The view selects the lowest distance, not necessarily the worst status. A field's status summarizes the entire field. Missing geometry is not proof of adequate clearance.

For a radial review, “All” means the same finite minimum across the displayed samples, with a fixed couch angle and more than one distinct gantry angle. The claim is local to the row's field, or to all frames for the viewer's plan summary. A gap is the limiting radius minus the largest radial extent around the modeled longitudinal axis. It does not include axial entry, the rim, unsampled motion, anatomy beyond the CT or accessories that have not been modeled. A nominal model must be commissioned with the actual machine, couch, immobilization and applicable coordinate conventions before any clinical use.
