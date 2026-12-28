using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using ClearPlan.Core.PlanAnalysis;
using ClearPlan.Core.Settings;
using ClearPlan.Core.Simulation;
using ClearPlan.Presentation.ViewModels;
using ClearPlan.Rendering;

namespace ClearPlan.Core.Tests
{
    /// <summary>Every line in the pictures has a configurable color and stays visible on white bone and on black air.</summary>
    internal static class ImageColorTests
    {
        public static void OnlyDeviationsFromTheStandardAreStored()
        {
            With(preferences => { preferences.ImageColors["jaws"] = "#ff00aa"; preferences.ImageColors["axes"] = "no color"; preferences.ImageColors["unknown"] = "#112233"; preferences.ImageColors["origin"] = ImageColors.Standard("origin"); }, () =>
            {
                TestAssert.Equal("#FF00AA", ImageColors.Hex("jaws")); TestAssert.Equal(ImageColors.Standard("axes"), ImageColors.Hex("axes"));
                TestAssert.Equal("jaws", string.Join(",", DisplayPreferences.Current.ImageColors.Keys));
                TestAssert.Equal("#FF00AA", DisplayPreferences.Current.Copy().ImageColors["jaws"]);
            });
            TestAssert.Equal(75.0, new DisplayPreferences().DrrBrightnessPercent);
            TestAssert.Equal(30.0, new DisplayPreferences { DrrBrightnessPercent = 2 }.Normalized().DrrBrightnessPercent);
            string folder = Path.Combine(Path.GetTempPath(), "clearplan-colors-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(folder);
            try
            {
                var store = new DisplayPreferencesStore(Path.Combine(folder, "g.json"), Path.Combine(folder, "u.json")); var saved = new DisplayPreferences(); saved.ImageColors["mlc-1"] = "#010203"; store.SaveUser(saved);
                TestAssert.Equal("#010203", store.Load().ImageColors["mlc-1"]);
                File.WriteAllText(Path.Combine(folder, "u.json"), "{\"SchemaVersion\":1,\"BevMode\":\"drr\"}"); TestAssert.Equal(0, store.Load().ImageColors.Count, "Files of older versions keep working.");
            }
            finally { Directory.Delete(folder, true); }
        }

        public static void ChosenColorsReachThePictures()
        {
            With(preferences => { preferences.ImageColors["jaws"] = "#FF00FF"; preferences.ImageColors["opening"] = "#00FF00"; }, () =>
            {
                using (var picture = Field(128)) { TestAssert.True(Count(picture, c => c.R > 240 && c.G < 20 && c.B > 240) > 300, "Jaws."); TestAssert.True(Count(picture, c => c.R < 20 && c.G > 240 && c.B < 20) > 300, "Opening."); }
            });
            var plane = SyntheticGoalSourceScenario.Create().PlanImages[0];
            With(preferences => preferences.ImageColors["section-marks"] = "#FE01FE", () =>
            {
                using (var stream = new MemoryStream(PlanImageRenderer.Render(plane, true, true, true))) using (var picture = new Bitmap(stream)) TestAssert.True(Count(picture, c => c.R > 240 && c.G < 15 && c.B > 240) > 60, "Isocenter cross of the CT planes.");
            });
        }

        public static void LinesStayVisibleOnAWhiteProjection()
        {
            With(null, () =>
            {
                using (var picture = Field(255))
                {
                    var jaw = Parse(ImageColors.Hex("jaws")); var brightest = 0; int edges = 0;
                    for (int y = 90; y < 900; y++) for (int x = 60; x < 940; x++)
                    {
                        var c = picture.GetPixel(x, y); if (c.R == c.G && c.G == c.B) brightest = Math.Max(brightest, c.R < 230 ? c.R : 0);
                        if (Near(c, jaw, 12) && Enumerable.Range(1, 5).Any(d => Dark(picture.GetPixel(x + d, y)) || Dark(picture.GetPixel(x - d, y)) || Dark(picture.GetPixel(x, y + d)) || Dark(picture.GetPixel(x, y - d)))) edges++;
                    }
                    TestAssert.True(brightest >= 180 && brightest <= 195, "White bone is drawn at 75 %: " + brightest); TestAssert.True(edges > 300, "The jaw line needs a dark edge: " + edges);
                }
            });
            With(preferences => preferences.DrrBrightnessPercent = 100, () => { using (var picture = Field(255)) TestAssert.True(Count(picture, c => c.R == 255 && c.G == 255 && c.B == 255) > 50000); });
        }

        public static void LegendsNameTheElementInsteadOfItsColor()
        {
            string code = Source("ClearPlan.Rendering", "BeamEyeViewRenderer.cs") + Source("ClearPlan.Reporting.MigraDoc", "ReportPdf.Setup.cs") + Source("ClearPlan.Presentation", "Views", "CollisionView.xaml");
            foreach (string word in new[] { "Solid yellow", "Sky blue", "Lilac", "Gelb:", "Yellow:", "Türkis", "Turquoise", "Himmelblau" }) TestAssert.False(code.Contains(word), "The color can be changed: " + word);
        }

        public static void PageListsEveryElementAndShowsTheResult()
        {
            With(null, () =>
            {
                var model = new ImageColorsViewModel();
                TestAssert.True(model.Rows.Select(row => row.Key).SequenceEqual(ImageColors.Elements.Select(item => item.Key)));
                foreach (string key in new[] { "jaws", "mlc-1", "mlc-2", "opening", "axes", "origin", "target-1", "section-marks", "body", "couch", "shift-arrow" }) TestAssert.True(model.Rows.Any(row => row.Key == key), key);
                model.ShowPreviewAsync().Wait(20000); TestAssert.NotNull(model.Preview); var before = model.Preview;
                var jaws = model.Rows.Single(row => row.Key == "jaws"); jaws.Hex = "#12AB34"; TestAssert.Equal("#12AB34", ImageColors.Hex("jaws")); TestAssert.True(jaws.IsChanged);
                model.ShowPreviewAsync().Wait(20000); TestAssert.False(ReferenceEquals(before, model.Preview), "The preview follows the choice.");
                jaws.Hex = "green?"; TestAssert.True(jaws.HasError); TestAssert.Equal("#12AB34", ImageColors.Hex("jaws"), "An unreadable value changes nothing.");
                jaws.ResetCommand.Execute(null); TestAssert.False(jaws.IsChanged); TestAssert.False(jaws.HasError); TestAssert.Equal(ImageColors.Standard("jaws"), jaws.Hex);
                jaws.Hex = "#000000"; model.DrrBrightnessPercent = 60; model.ResetAllCommand.Execute(null); TestAssert.Equal(0, DisplayPreferences.Current.ImageColors.Count); TestAssert.Equal(75.0, model.DrrBrightnessPercent);
            });
        }

        public static void StandardTargetColorsDifferFromJawsAndLeaves()
        {
            var fixedOnes = new[] { "jaws", "mlc-1", "opening", "origin" }.Select(key => Parse(ImageColors.Standard(key))).ToList();
            foreach (var target in ImageColors.Elements.Where(item => item.Key.StartsWith("target-", StringComparison.Ordinal)))
                TestAssert.True(fixedOnes.All(color => Distance(color, Parse(target.Standard)) > 90), target.Key);
        }

        private static Bitmap Field(byte gray)
        {
            var field = SyntheticImagePreview.Field(); var cp = field.ControlPoints[0]; var image = Newtonsoft.Json.JsonConvert.DeserializeObject<BeamEyeViewImage>(Newtonsoft.Json.JsonConvert.SerializeObject(cp.BevImage));
            image.GrayscalePixels = Enumerable.Repeat(gray, image.WidthPixels * image.HeightPixels).ToArray();
            using (var stream = new MemoryStream(BeamEyeViewRenderer.RenderGui(field, cp, image, true, true, "drr+ptv"))) return new Bitmap(new Bitmap(stream));
        }

        private static void With(Action<DisplayPreferences> change, Action check)
        {
            var before = DisplayPreferences.Current;
            try { DisplayPreferences.Current = new DisplayPreferences(); if (change != null) DisplayPreferences.Update(change); check(); } finally { DisplayPreferences.Current = before; }
        }

        private static Color Parse(string hex) { return ColorTranslator.FromHtml(hex); }
        private static bool Near(Color a, Color b, int tolerance) { return Math.Abs(a.R - b.R) <= tolerance && Math.Abs(a.G - b.G) <= tolerance && Math.Abs(a.B - b.B) <= tolerance; }
        private static bool Dark(Color c) { return c.R < 110 && c.G < 110 && c.B < 110; }
        private static double Distance(Color a, Color b) { return Math.Sqrt((a.R - b.R) * (a.R - b.R) + (a.G - b.G) * (a.G - b.G) + (a.B - b.B) * (a.B - b.B)); }
        private static int Count(Bitmap picture, Func<Color, bool> match) { int n = 0; for (int y = 0; y < picture.Height; y++) for (int x = 0; x < Math.Min(1000, picture.Width); x++) if (match(picture.GetPixel(x, y))) n++; return n; }
        private static string Source(params string[] parts)
        {
            var root = new DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory); while (root != null && !File.Exists(Path.Combine(root.FullName, "ClearPlan.sln"))) root = root.Parent;
            return File.ReadAllText(Path.Combine(new[] { root.FullName }.Concat(parts).ToArray()));
        }
    }
}
