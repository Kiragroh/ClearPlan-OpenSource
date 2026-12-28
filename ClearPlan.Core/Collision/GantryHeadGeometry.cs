using System;
using System.Collections.Generic;
using System.Linq;
using ClearPlan.Core.PlanAnalysis;

namespace ClearPlan.Core.Collision
{
    /// <summary>Shortest line between a captured surface and the gantry head, for display.</summary>
    public sealed class ClosestApproach
    {
        public string Role { get; set; }
        public BeamPoint3D Surface { get; set; }
        public BeamPoint3D Head { get; set; }
        public double DistanceMm { get; set; }
    }

    /// <summary>Gantry head of a C-arm machine as described by the configured model. Display only; never an input of the clearance calculation.</summary>
    public static class GantryHeadGeometry
    {
        /// <summary>
        /// Outer contour of all head parts together as {distance from the isocenter along the beam axis, distance from the axis} in mm,
        /// from the front center to the rear center. The rear follows the reach of the model; no housing is added.
        /// </summary>
        public static IList<double[]> Outline(SourceCollisionModel model)
        {
            var result = new List<double[]>();
            if (model == null || model.Kind != "TrueBeamHeadSource" || model.HeadObstacles == null) return result;
            double reach = model.ReachRadiusMm, radius = 0;
            foreach (var part in model.HeadObstacles.Where(h => h != null && h.FrontFaceFromIsoMm > 0 && h.FrontFaceFromIsoMm < reach && h.RadiusMm > 0)
                .GroupBy(h => h.FrontFaceFromIsoMm).OrderBy(g => g.Key).Select(g => new { Front = g.Key, Radius = g.Max(h => h.RadiusMm) }))
            {
                double free = Math.Sqrt(reach * reach - part.Front * part.Front);
                if (part.Radius <= radius || radius >= free) continue;
                result.Add(new[] { part.Front, radius });
                radius = Math.Min(part.Radius, free);
                result.Add(new[] { part.Front, radius });
            }
            if (result.Count == 0) return result;
            double angle = Math.Asin(Math.Min(1, radius / reach)); const int steps = 12;
            for (int i = 0; i <= steps; i++)
            { double a = angle * (steps - i) / steps; result.Add(new[] { reach * Math.Cos(a), reach * Math.Sin(a) }); }
            return result;
        }

        /// <summary>Closest captured surface point and its counterpart on the head, or null without a head model or surface.</summary>
        public static ClosestApproach Closest(CollisionScene scene, CollisionPose pose, bool profileGeometry)
        {
            if (scene == null || pose == null || pose.Source == null || pose.Isocenter == null || scene.Surfaces == null) return null;
            double ux = pose.Source.X - pose.Isocenter.X, uy = pose.Source.Y - pose.Isocenter.Y, uz = pose.Source.Z - pose.Isocenter.Z;
            double length = Math.Sqrt(ux * ux + uy * uy + uz * uz); if (!(length > 1e-6)) return null;
            ux /= length; uy /= length; uz /= length;
            Func<double, double, double[]> nearest;
            if (profileGeometry)
            {
                if (scene.Profile == null || scene.Profile.Kind != "CArmSphere") return null;
                double center = scene.Profile.HeadCenterFromIsoMm, size = scene.Profile.HeadRadiusMm;
                nearest = (axial, radial) => { double x = axial - center, n = Math.Sqrt(x * x + radial * radial);
                    return n < 1e-9 ? new[] { center - size, 0 } : new[] { center + x / n * size, radial / n * size }; };
            }
            else
            {
                var outline = Outline(scene.SourceModel); if (outline.Count == 0) return null;
                nearest = (axial, radial) => NearestOnOutline(outline, scene.SourceModel.ReachRadiusMm, axial, radial);
            }
            ClosestApproach best = null; double[] bestHead = null;
            Action<string, double, double, double> check = (role, px, py, pz) =>
            {
                double x = px - pose.Isocenter.X, y = py - pose.Isocenter.Y, z = pz - pose.Isocenter.Z;
                double axial = x * ux + y * uy + z * uz, rx = x - axial * ux, ry = y - axial * uy, rz = z - axial * uz;
                double radial = Math.Sqrt(rx * rx + ry * ry + rz * rz); var head = nearest(axial, radial);
                double distance = Math.Sqrt((axial - head[0]) * (axial - head[0]) + (radial - head[1]) * (radial - head[1]));
                if (best != null && distance >= best.DistanceMm) return;
                best = new ClosestApproach { Role = role, Surface = new BeamPoint3D(px, py, pz), DistanceMm = distance }; bestHead = head;
            };
            foreach (var surface in scene.Surfaces)
            {
                if (surface == null || surface.Mesh == null || surface.Mesh.Vertices == null || surface.Mesh.TriangleIndices == null) continue;
                var v = surface.Mesh.Vertices; var t = surface.Mesh.TriangleIndices;
                // Same sample points as the clearance calculation: corners and center of every triangle.
                foreach (int i in t.Distinct()) if (i >= 0 && i < v.Count) check(surface.Role, v[i].X, v[i].Y, v[i].Z);
                for (int i = 0; i + 2 < t.Length; i += 3)
                {
                    if (t[i] < 0 || t[i + 1] < 0 || t[i + 2] < 0 || t[i] >= v.Count || t[i + 1] >= v.Count || t[i + 2] >= v.Count) continue;
                    var a = v[t[i]]; var b = v[t[i + 1]]; var c = v[t[i + 2]];
                    check(surface.Role, (a.X + b.X + c.X) / 3, (a.Y + b.Y + c.Y) / 3, (a.Z + b.Z + c.Z) / 3);
                }
            }
            if (best == null || double.IsNaN(best.DistanceMm) || double.IsInfinity(best.DistanceMm)) return null;
            {
                double x = best.Surface.X - pose.Isocenter.X, y = best.Surface.Y - pose.Isocenter.Y, z = best.Surface.Z - pose.Isocenter.Z;
                double axial = x * ux + y * uy + z * uz, rx = x - axial * ux, ry = y - axial * uy, rz = z - axial * uz;
                double radial = Math.Sqrt(rx * rx + ry * ry + rz * rz), scale = radial < 1e-9 ? 0 : bestHead[1] / radial;
                best.Head = new BeamPoint3D(pose.Isocenter.X + bestHead[0] * ux + scale * rx, pose.Isocenter.Y + bestHead[0] * uy + scale * ry,
                    pose.Isocenter.Z + bestHead[0] * uz + scale * rz);
            }
            return best;
        }

        private static double[] NearestOnOutline(IList<double[]> outline, double reach, double axial, double radial)
        {
            double[] best = null; double minimum = double.PositiveInfinity;
            for (int i = 1; i < outline.Count; i++)
            {
                double x = outline[i][0] - outline[i - 1][0], y = outline[i][1] - outline[i - 1][1], norm = x * x + y * y;
                if (norm < 1e-18) continue;
                double t = Math.Max(0, Math.Min(1, ((axial - outline[i - 1][0]) * x + (radial - outline[i - 1][1]) * y) / norm));
                double px = outline[i - 1][0] + t * x, py = outline[i - 1][1] + t * y, d = (axial - px) * (axial - px) + (radial - py) * (radial - py);
                if (d < minimum) { minimum = d; best = new[] { px, py }; }
            }
            return best ?? new[] { reach, 0 };
        }
    }
}
