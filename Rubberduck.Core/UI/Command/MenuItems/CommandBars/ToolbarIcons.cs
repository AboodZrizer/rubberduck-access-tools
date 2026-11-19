using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;

namespace Rubberduck.UI.Command.MenuItems.CommandBars
{
    /// <summary>
    /// Original 16x16 toolbar icons, drawn at runtime (no bitmap assets). Each icon is a picture plus an Office-style mask
    /// (black = opaque, white = transparent).
    /// </summary>
    public static class ToolbarIcons
    {
        private static readonly object SyncRoot = new object();
        private static readonly Dictionary<string, (Image Picture, Image Mask)> Cache = new Dictionary<string, (Image, Image)>();

        private static readonly Color Text = Color.FromArgb(60, 60, 60);
        private static readonly Color Accent = Color.FromArgb(0, 102, 204);
        private static readonly Color Warning = Color.FromArgb(200, 30, 30);
        private static readonly Color Duck = Color.FromArgb(230, 170, 0);

        /// <summary>Code lines in a staircase with a blue arrow: re-indent the current procedure.</summary>
        public static (Image Picture, Image Mask) SmartIndentProcedure => Get(nameof(SmartIndentProcedure), g =>
        {
            DrawStaircase(g, 0);
            DrawArrow(g, Accent);
        });

        /// <summary>Staircase inside a module frame: re-indent the whole module.</summary>
        public static (Image Picture, Image Mask) SmartIndentModule => Get(nameof(SmartIndentModule), g =>
        {
            using (var frame = new Pen(Duck))
            {
                g.DrawRectangle(frame, 0, 0, 15, 15);
            }
            DrawStaircase(g, 1);
            DrawArrow(g, Accent);
        });

        /// <summary>Staircase struck through: add the @NoIndent annotation.</summary>
        public static (Image Picture, Image Mask) NoIndent => Get(nameof(NoIndent), g =>
        {
            DrawStaircase(g, 0);
            using (var pen = new Pen(Warning, 2))
            {
                g.DrawLine(pen, 2, 14, 14, 2);
            }
        });

        private static void DrawStaircase(Graphics g, int inset)
        {
            using (var pen = new Pen(Text))
            {
                g.DrawLine(pen, 2 + inset, 3, 9, 3);
                g.DrawLine(pen, 5 + inset, 6, 12, 6);
                g.DrawLine(pen, 5 + inset, 9, 11, 9);
                g.DrawLine(pen, 2 + inset, 12, 8, 12);
            }
        }

        private static void DrawArrow(Graphics g, Color color)
        {
            using (var brush = new SolidBrush(color))
            {
                g.FillPolygon(brush, new[] { new Point(11, 9), new Point(15, 12), new Point(11, 15) });
            }
        }

        private static (Image Picture, Image Mask) Get(string key, Action<Graphics> draw)
        {
            lock (SyncRoot)
            {
                if (Cache.TryGetValue(key, out var icon))
                {
                    return icon;
                }
                icon = Render(draw);
                Cache[key] = icon;
                return icon;
            }
        }

        /// <summary>Renders an icon and derives its mask from the pixels that were drawn.</summary>
        public static (Image Picture, Image Mask) Render(Action<Graphics> draw)
        {
            var picture = new Bitmap(16, 16);
            using (var g = Graphics.FromImage(picture))
            {
                g.SmoothingMode = SmoothingMode.None;
                g.Clear(Color.Transparent);
                draw(g);
            }

            var mask = new Bitmap(16, 16);
            for (var x = 0; x < 16; x++)
            {
                for (var y = 0; y < 16; y++)
                {
                    mask.SetPixel(x, y, picture.GetPixel(x, y).A > 0 ? Color.Black : Color.White);
                }
            }
            return (picture, mask);
        }
    }
}
