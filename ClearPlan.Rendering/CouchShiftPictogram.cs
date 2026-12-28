using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;

namespace ClearPlan.Rendering
{
    public enum CouchShiftAxis { Lateral, Vertical, Longitudinal }

    /// <summary>
    /// Small drawing of one couch movement, seen from the foot end (lateral) or from the side with the gantry
    /// on the right (vertical, longitudinal). Only the arrow is coloured; no arrow means no shift.
    /// </summary>
    public static class CouchShiftPictogram
    {
        public const int Width = 320, Height = 200;
        private static readonly Color Outline = Color.FromArgb(110, 110, 110), Couch = Color.FromArgb(64, 64, 64);
        private static Color Arrow { get { return ColorTranslator.FromHtml(ClearPlan.Core.Settings.ImageColors.Hex("shift-arrow")); } }

        public static byte[] Render(CouchShiftAxis axis, int sign)
        {
            using (var bitmap = new Bitmap(Width, Height, PixelFormat.Format24bppRgb))
            using (var graphics = Graphics.FromImage(bitmap))
            {
                graphics.SmoothingMode = SmoothingMode.AntiAlias;
                graphics.Clear(Color.White);
                using (var outline = new Pen(Outline, 4f)) using (var couch = new SolidBrush(Couch)) using (var head = new SolidBrush(Color.FromArgb(225, 225, 225)))
                {
                    if (axis == CouchShiftAxis.Lateral)
                    {
                        graphics.DrawEllipse(outline, 75, 14, 170, 170);
                        graphics.FillRectangle(head, 132, 8, 56, 34); graphics.DrawRectangle(outline, 132, 8, 56, 34);
                        graphics.FillRectangle(couch, 112, 106, 96, 14);
                    }
                    else
                    {
                        var gantry = new[] { new Point(168, 12), new Point(304, 12), new Point(304, 186), new Point(262, 186), new Point(262, 50), new Point(216, 50), new Point(216, 62), new Point(168, 62) };
                        graphics.FillPolygon(head, gantry); graphics.DrawPolygon(outline, gantry);
                        graphics.FillRectangle(couch, 56, 106, 180, 14);
                    }
                }
                if (sign != 0) DrawArrow(graphics, axis, sign > 0);
                using (var stream = new MemoryStream()) { bitmap.Save(stream, ImageFormat.Png); return stream.ToArray(); }
            }
        }

        private static void DrawArrow(Graphics graphics, CouchShiftAxis axis, bool positive)
        {
            Point tail, tip;
            if (axis == CouchShiftAxis.Lateral) { tail = new Point(positive ? 216 : 104, 113); tip = new Point(positive ? 304 : 16, 113); }
            else if (axis == CouchShiftAxis.Vertical) { tail = new Point(116, positive ? 98 : 128); tip = new Point(116, positive ? 24 : 194); }
            else { tail = new Point(positive ? 76 : 136, 84); tip = new Point(positive ? 156 : 56, 84); }
            using (var pen = new Pen(Arrow, 10f)) using (var cap = new AdjustableArrowCap(3.2f, 3f)) { pen.CustomEndCap = cap; graphics.DrawLine(pen, tail, tip); }
        }
    }
}
