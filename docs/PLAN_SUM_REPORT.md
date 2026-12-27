# Plan sum report

ClearPlan reports a plan sum in one document: the sum first, then one chapter per plan. PDF, HTML quicklook, and the PDF for ARIA use the same structure.

## Opening a plan sum

- At start, ClearPlan shows a selection when Eclipse has no plan with a valid dose in context. Plan sums are listed there with the names of their plans.
- In the open window, **Switch plan** lists all readable plans and plan sums of the patient, sums first. A double click opens the entry. The review is loaded again; nothing changes in Eclipse.
- A plan that cannot be read is left out and counted in the dialog. It does not block the others.

## Contents

| Part | Content |
|---|---|
| Front | Plans of the sum with dose per fraction, total dose, and fractions; dose goals; checks that concern the sum; CT planes with isodoses; dose-volume histogram |
| One chapter per plan | Prescription, target quality, delivery and modulation, plan checks, field views, collision |

A plan that cannot be read keeps its chapter with a note that it was not reviewed.

## When dose goals apply to the sum

Total-dose goals are read on the summed dose only for a sequential boost. All of these must hold:

- at least two plans, each with a valid dose and a readable prescription;
- every plan is added with weight 1 and uses the structure set of the sum;
- at the point of the highest summed dose, every plan delivers at least 90 % of its own prescription.

The last rule separates a boost from plans that treat different sites. It is a geometric criterion, not a clinical decision. A boost whose summed maximum lies outside the boost volume can fail it.

Otherwise the front states the reason and shows no goals, isodoses, or histogram. Goals, CT planes, and histogram then appear in the chapter of each plan.

## Limits

- The summed dose is physical dose. There is no EQD2 conversion. The report says so and points out different doses per fraction.
- 100 % of the isodoses is the sum of the prescriptions.
- If the plans use different isocenters, the CT planes pass through the highest summed dose; the caption says so.
- The interface shows fields, plan parameters, and collision only for single plans. For a sum they are in the chapters of the report.
- The report needs longer than for a single plan, because every plan is read one after the other.
