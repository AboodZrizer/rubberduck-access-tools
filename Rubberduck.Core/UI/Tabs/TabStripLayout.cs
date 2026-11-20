using System;
using System.Collections.Generic;

namespace Rubberduck.UI.Tabs
{
    /// <summary>Position of one tab inside the tab area (X is relative to the area, after scrolling).</summary>
    public struct TabSlot
    {
        public TabSlot(int index, int x, int width)
        {
            Index = index;
            X = x;
            Width = width;
        }

        public int Index { get; }
        public int X { get; }
        public int Width { get; }
        public int Right => X + Width;
    }

    /// <summary>
    /// Pure geometry of the module tab strip (no WinForms, unit-tested). Same behaviour as VbeTabDock's tab layout:
    /// tabs get their natural width (text + chrome, clamped); when they do not fit they shrink proportionally down to a
    /// minimum width, and when they still do not fit the strip scrolls.
    /// </summary>
    public static class TabStripLayout
    {
        public static int NaturalWidth(int textWidth, int chrome, int min, int max)
        {
            var width = textWidth + chrome;
            return width < min ? min : width > max ? max : width;
        }

        public static IReadOnlyList<TabSlot> Place(IReadOnlyList<int> natural, int available, int minWidth, int offset,
            out int totalWidth, out int effectiveOffset)
        {
            var slots = new List<TabSlot>();
            totalWidth = 0;
            effectiveOffset = 0;
            if (natural == null || natural.Count == 0)
            {
                return slots;
            }

            available = Math.Max(1, available);
            long sum = 0;
            foreach (var width in natural)
            {
                sum += width;
            }

            var widths = new int[natural.Count];
            for (var i = 0; i < natural.Count; i++)
            {
                widths[i] = sum <= available
                    ? natural[i]
                    : Math.Max(minWidth, (int)(natural[i] * (double)available / sum));
                totalWidth += widths[i];
            }

            effectiveOffset = Math.Min(Math.Max(0, offset), Math.Max(0, totalWidth - available));
            var x = 0;
            for (var i = 0; i < widths.Length; i++)
            {
                slots.Add(new TabSlot(i, x - effectiveOffset, widths[i]));
                x += widths[i];
            }
            return slots;
        }

        public static int HitTest(IReadOnlyList<TabSlot> slots, int x)
        {
            foreach (var slot in slots)
            {
                if (x >= slot.X && x < slot.Right)
                {
                    return slot.Index;
                }
            }
            return -1;
        }

        /// <summary>Scroll offset that makes tab <paramref name="index"/> fully visible.</summary>
        public static int OffsetToReveal(IReadOnlyList<TabSlot> slots, int index, int available, int currentOffset)
        {
            if (index < 0 || index >= slots.Count)
            {
                return currentOffset;
            }

            var slot = slots[index];
            if (slot.X < 0)
            {
                return currentOffset + slot.X;
            }
            if (slot.Right > available)
            {
                return currentOffset + slot.Right - available;
            }
            return currentOffset;
        }
    }
}
