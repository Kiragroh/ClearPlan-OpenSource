// Runs the released ClearPlan.Core calculation on exported phantom geometry, without Eclipse.
// Input: JSON prepared from the reference export (control points, contours joined to a surface, native outlines).
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using ClearPlan.Core.PlanAnalysis;
using Newtonsoft.Json.Linq;

public static class ClearPlanCoreCheck
{
    private static BeamPoint3D P(JToken t) { return new BeamPoint3D((double)t[0], (double)t[1], (double)t[2]); }

    public static int Main(string[] args)
    {
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
        Console.WriteLine("ClearPlan.Core " + System.Diagnostics.FileVersionInfo.GetVersionInfo(typeof(MeshTargetProjector).Assembly.Location).FileVersion);
        foreach (string path in args)
        {
            var root = JObject.Parse(File.ReadAllText(path));
            var plan = new ReviewPlanAnalysis { DosePerFractionGy = (double)root["dpf"], TargetStructureId = "PTV", PamWeightingMode = "BeamWeightFactor", SmallApertureThresholdCm2 = 4 };
            var differences = new List<double>();
            foreach (var b in root["beams"])
            {
                var mesh = new TargetMeshGeometry { Vertices = b["verts"].Select(P).ToList(), TriangleIndices = b["tris"].Select(v => (int)v).ToArray() };
                var iso = P(b["iso"]); var beam = new ReviewBeamAnalysis { BeamId = "beam", MetersetMu = (double)b["mu"], PamBeamWeightFactor = (double)b["wf"] };
                var zero = new BeamPoint3D(iso.X, iso.Y - 1000, iso.Z); var ninety = new BeamPoint3D(iso.X + 1000, iso.Y, iso.Z);
                var outline = b["native"].Select(poly => { var f = poly.Select(v => (double)v).ToArray(); return Enumerable.Range(0, f.Length / 2).Select(i => new BeamPoint(f[2 * i], f[2 * i + 1])).ToList(); }).ToList();
                var native = MeshTargetProjector.RasterizeOutlines(outline, MeshTargetProjector.DefaultResolutionMm);
                int index = 0;
                foreach (var c in b["cps"])
                {
                    var source = P(c["src"]);
                    if (index == 0)   // Eclipse returns the outline without collimator rotation.
                        differences.Add(MeshTargetProjector.SymmetricDifferenceFraction(MeshTargetProjector.Project(mesh, MeshTargetProjector.CreateFrame(iso, source, zero, ninety, 0), MeshTargetProjector.DefaultResolutionMm), native));
                    var aperture = new ApertureGeometry();
                    if (c["jaws"].Type != JTokenType.Null) aperture.Jaws = new ApertureRectangle((double)c["jaws"][0], (double)c["jaws"][1], (double)c["jaws"][2], (double)c["jaws"][3]);
                    foreach (var l in c["layers"]) aperture.Layers.Add(new ApertureLayer { LeafBoundariesMm = l["b"].Select(v => (double)v).ToArray(), Bank1PositionsMm = l["a1"].Select(v => (double)v).ToArray(), Bank2PositionsMm = l["a2"].Select(v => (double)v).ToArray() });
                    beam.ControlPoints.Add(new ReviewControlPointSample { Index = index, CumulativeMetersetWeight = (double)c["w"], CollimatorAngleDegrees = (double)c["col"], Aperture = aperture,
                        TargetProjectionStrips = MeshTargetProjector.Project(mesh, MeshTargetProjector.CreateFrame(iso, source, zero, ninety, -(double)c["col"] * Math.PI / 180), MeshTargetProjector.DefaultResolutionMm) });
                    index++;
                }
                plan.Beams.Add(beam);
            }
            PlanAnalysisCalculator.Calculate(plan);
            Console.WriteLine("{0}: MU {1:F3}  MU/Gy {2:F3}  PAM {3:F4}  area {4:F4} cm2  small {5:F5}", root["name"], plan.TotalMetersetMu, plan.MuPerGy, plan.Pam, plan.MeanApertureAreaCm2, plan.SmallApertureFraction);
            for (int i = 0; i < plan.Beams.Count; i++) Console.WriteLine("  beam {0}: MU {1:F3}  PAM {2:F4}  area {3:F4}  small {4:F5}  outline vs. Eclipse {5:F2} %", i + 1, plan.Beams[i].MetersetMu, plan.Beams[i].Pam, plan.Beams[i].MeanApertureAreaCm2, plan.Beams[i].SmallApertureFraction, 100 * differences[i]);
        }
        return 0;
    }
}
