using System.Collections.Generic;
using System.Drawing;
using System.Linq;

namespace Rubberduck.UI.AutoHide
{
    public enum EdgeSide
    {
        Left,
        Right,
        Bottom
    }

    /// <summary>Space taken from the VBE code area (MDI client) and the rectangle of each edge bar, in the same coordinates.</summary>
    public sealed class EdgeReservation
    {
        public EdgeReservation(Rectangle codeArea, IReadOnlyDictionary<EdgeSide, Rectangle> bars, Rectangle top = default)
        {
            CodeArea = codeArea;
            Bars = bars;
            Top = top;
        }

        public Rectangle CodeArea { get; }
        public IReadOnlyDictionary<EdgeSide, Rectangle> Bars { get; }

        /// <summary>Strip above the code area for the module tabs; empty when there is none.</summary>
        public Rectangle Top { get; }
    }

    /// <summary>Pure geometry and decision rules of the auto-hide edge bars (no COM, no Win32).</summary>
    public static class AutoHideLayout
    {
        /// <summary>
        /// Shrinks the VBE's own code area by one bar thickness on every side that has auto-hidden windows and places the
        /// bars in the freed strips, so a bar never covers code (VbeTabDock overlays the code area instead).
        /// </summary>
        public static EdgeReservation Reserve(Rectangle natural, IEnumerable<EdgeSide> occupied, int thickness, int topHeight = 0)
        {
            // The module tab strip sits directly above the code area, full width; the edge bars go below it.
            var top = Rectangle.Empty;
            if (topHeight > 0 && natural.Height - topHeight >= thickness * 6)
            {
                top = new Rectangle(natural.Left, natural.Top, natural.Width, topHeight);
                natural = new Rectangle(natural.Left, natural.Top + topHeight, natural.Width, natural.Height - topHeight);
            }

            var sides = new HashSet<EdgeSide>(occupied ?? Enumerable.Empty<EdgeSide>());
            var left = sides.Contains(EdgeSide.Left) ? thickness : 0;
            var right = sides.Contains(EdgeSide.Right) ? thickness : 0;
            var bottom = sides.Contains(EdgeSide.Bottom) ? thickness : 0;

            // Never reserve more than leaves a usable code area.
            if (natural.Width - left - right < thickness * 4 || natural.Height - bottom < thickness * 4)
            {
                return new EdgeReservation(natural, new Dictionary<EdgeSide, Rectangle>(), top);
            }

            var code = new Rectangle(natural.Left + left, natural.Top, natural.Width - left - right, natural.Height - bottom);
            var bars = new Dictionary<EdgeSide, Rectangle>();
            if (left > 0) bars[EdgeSide.Left] = new Rectangle(natural.Left, natural.Top, left, natural.Height - bottom);
            if (right > 0) bars[EdgeSide.Right] = new Rectangle(natural.Right - right, natural.Top, right, natural.Height - bottom);
            if (bottom > 0) bars[EdgeSide.Bottom] = new Rectangle(natural.Left, natural.Bottom - bottom, natural.Width, bottom);
            return new EdgeReservation(code, bars, top);
        }

        /// <summary>
        /// Whether a shown (flown-out) auto-hidden window should collapse again: like Visual Studio, as soon as the keyboard
        /// focus moves to another part of the VBE. Focus outside the VBE (another application, a modal dialog) or unknown
        /// focus keeps it open, and so does focus that has not moved since the window was shown.
        /// </summary>
        public static bool ShouldCollapse(bool focusKnown, bool focusInVbe, bool focusInWindow, bool focusMovedSinceShown, bool modalOrMenu)
        {
            if (!focusKnown || !focusInVbe || modalOrMenu)
            {
                return false;
            }
            return focusMovedSinceShown && !focusInWindow;
        }

        /// <summary>
        /// Where a flown-out window goes (screen coordinates): against its edge bar, over the code area, full height for the
        /// left and right edges and full width for the bottom, like Visual Studio. <paramref name="preferred"/> is the width
        /// (left/right) or height (bottom) the user last gave it, or 0; the result is clamped to a usable size.
        /// </summary>
        public static Rectangle FlyoutRect(EdgeSide side, Rectangle codeArea, Rectangle bar, int preferred, int minimum)
        {
            if (side == EdgeSide.Bottom)
            {
                var height = Clamp(preferred > 0 ? preferred : codeArea.Height / 3, minimum, codeArea.Height * 4 / 5);
                return new Rectangle(codeArea.Left, bar.Top - height, codeArea.Width, height);
            }
            var width = Clamp(preferred > 0 ? preferred : codeArea.Width / 3, minimum, codeArea.Width * 4 / 5);
            return side == EdgeSide.Left
                ? new Rectangle(bar.Right, codeArea.Top, width, codeArea.Height)
                : new Rectangle(bar.Left - width, codeArea.Top, width, codeArea.Height);
        }

        private static int Clamp(int value, int minimum, int maximum) => maximum < minimum ? minimum : value < minimum ? minimum : value > maximum ? maximum : value;

        /// <summary>Lays out tab rectangles along a bar of the given length (pure; text lengths are measured by the caller).</summary>
        public static IReadOnlyList<Rectangle> TabRects(IReadOnlyList<int> textLengths, bool vertical, int thickness, int padding, int gap)
        {
            var result = new List<Rectangle>();
            var position = gap;
            foreach (var length in textLengths)
            {
                var tabLength = length + padding * 2;
                result.Add(vertical
                    ? new Rectangle(0, position, thickness, tabLength)
                    : new Rectangle(position, 0, tabLength, thickness));
                position += tabLength + gap;
            }
            return result;
        }
    }
}
