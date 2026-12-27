-- ClearPlan schedule export: upcoming patient appointments on treatment machines.
-- Read-only. Returns patient ID, start and machine only. The report ClearPlanSchedule.rdl uses the same text.
-- Checked against one ARIA database (VARIAN). Check tables and status codes locally before use.
SELECT DISTINCT
    pa.PatientId AS PatientId,
    CONVERT(varchar(16), sa.ScheduledStartTime, 120) AS [Start],
    ma.MachineId AS Machine
FROM dbo.ScheduledActivity AS sa
INNER JOIN dbo.Patient AS pa ON pa.PatientSer = sa.PatientSer
INNER JOIN dbo.ActivityInstance AS ai ON ai.ActivityInstanceSer = sa.ActivityInstanceSer
INNER JOIN dbo.Attendee AS att ON att.ActivityInstanceSer = ai.ActivityInstanceSer
INNER JOIN dbo.Machine AS ma ON ma.ResourceSer = att.ResourceSer
-- Treatment machines only. A planning CT is also a machine and would look like a mismatch.
INNER JOIN dbo.RadiationDevice AS rd ON rd.ResourceSer = ma.ResourceSer
WHERE sa.ObjectStatus = 'Active'
    AND ai.ObjectStatus = 'Active'
    AND att.ObjectStatus = 'Active'
    AND sa.ScheduledActivityCode NOT LIKE 'Cancel%'
    AND sa.ScheduledStartTime >= CAST(GETDATE() AS date)
    AND sa.ScheduledStartTime < DATEADD(day, @DaysAhead + 1, CAST(GETDATE() AS date))
    -- Local filter, for example activities on a treatment machine that are not a treatment:
    -- AND ai.ActivitySer NOT IN (0)
ORDER BY [Start], PatientId, Machine
