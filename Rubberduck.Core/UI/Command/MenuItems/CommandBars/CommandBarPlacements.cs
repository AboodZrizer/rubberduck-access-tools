using System;
using System.Collections.Generic;
using System.IO.Abstractions;
using System.Linq;
using System.Xml.Serialization;
using Rubberduck.Resources;
using Rubberduck.VBEditor.SafeComWrappers;

namespace Rubberduck.UI.Command.MenuItems.CommandBars
{
    /// <summary>Where the user left a toolbar: docked edge and row, or floating position; and whether it was shown.</summary>
    public sealed class CommandBarPlacement
    {
        [XmlAttribute] public string Name { get; set; }
        [XmlAttribute] public CommandBarPosition Position { get; set; }
        [XmlAttribute] public int Left { get; set; }
        [XmlAttribute] public int Top { get; set; }
        [XmlAttribute] public int Row { get; set; }
        [XmlAttribute] public bool Visible { get; set; } = true;
    }

    /// <summary>
    /// Remembers toolbar placements between sessions (after VbeTabDock's <c>VbeToolbar.ReadPosition/RestorePosition</c>).
    /// Rubberduck's bars are created <c>Temporary</c> so that nothing is written into the user's VBE toolbar
    /// customizations; the VBE therefore forgets where they were, and this per-user XML file brings them back.
    /// </summary>
    [XmlRoot("CommandBars")]
    public sealed class CommandBarPlacements
    {
        [XmlElement("Bar")]
        public List<CommandBarPlacement> Bars { get; set; } = new List<CommandBarPlacement>();

        private static readonly XmlSerializer Serializer = new XmlSerializer(typeof(CommandBarPlacements));

        public static string DefaultPath(IFileSystem fileSystem) =>
            fileSystem.Path.Combine(ApplicationConstants.RUBBERDUCK_FOLDER_PATH, "CommandBars.xml");

        public CommandBarPlacement Get(string name) => Bars.FirstOrDefault(bar => string.Equals(bar.Name, name, StringComparison.Ordinal));

        public void Set(CommandBarPlacement placement)
        {
            Bars.RemoveAll(bar => string.Equals(bar.Name, placement.Name, StringComparison.Ordinal));
            Bars.Add(placement);
        }

        public static CommandBarPlacements Load(IFileSystem fileSystem, string path)
        {
            try
            {
                if (fileSystem.File.Exists(path))
                {
                    using (var stream = fileSystem.File.OpenRead(path))
                    {
                        if (Serializer.Deserialize(stream) is CommandBarPlacements loaded)
                        {
                            return loaded;
                        }
                    }
                }
            }
            catch (Exception exception) when (exception is System.IO.IOException || exception is InvalidOperationException || exception is UnauthorizedAccessException)
            {
                // unreadable: start over
            }
            return new CommandBarPlacements();
        }

        public void Save(IFileSystem fileSystem, string path)
        {
            fileSystem.Directory.CreateDirectory(fileSystem.Path.GetDirectoryName(path));
            var temporary = path + ".tmp";
            using (var stream = fileSystem.File.Create(temporary))
            {
                Serializer.Serialize(stream, this);
            }
            if (fileSystem.File.Exists(path))
            {
                fileSystem.File.Replace(temporary, path, null);
            }
            else
            {
                fileSystem.File.Move(temporary, path);
            }
        }

        /// <summary>Reads the placement of a live bar; null if the bar cannot be read.</summary>
        public static CommandBarPlacement Read(string name, ICommandBar bar)
        {
            if (bar == null || bar.IsWrappingNullReference)
            {
                return null;
            }
            var position = bar.Position;
            return new CommandBarPlacement
            {
                Name = name,
                Position = position,
                Left = bar.Left,
                Top = bar.Top,
                Row = position == CommandBarPosition.Floating ? 0 : SafeRow(bar),
                Visible = bar.IsVisible
            };
        }

        private static int SafeRow(ICommandBar bar)
        {
            try
            {
                return bar.RowIndex;
            }
            catch (System.Runtime.InteropServices.COMException)
            {
                return 0;
            }
        }

        /// <summary>Puts a bar back where it was. Docked bars get their edge, row and offset; floating bars their position.</summary>
        public static void Apply(CommandBarPlacement placement, ICommandBar bar)
        {
            if (placement == null || bar == null || bar.IsWrappingNullReference)
            {
                return;
            }
            if (placement.Position < CommandBarPosition.Left || placement.Position > CommandBarPosition.Floating)
            {
                return;
            }
            bar.Position = placement.Position;
            if (placement.Position == CommandBarPosition.Floating)
            {
                bar.Left = placement.Left;
                bar.Top = placement.Top;
            }
            else
            {
                if (placement.Row > 0)
                {
                    try
                    {
                        bar.RowIndex = placement.Row;
                    }
                    catch (System.Runtime.InteropServices.COMException)
                    {
                        // a row that no longer exists: the VBE keeps its own choice
                    }
                }
                if (placement.Position == CommandBarPosition.Left || placement.Position == CommandBarPosition.Right)
                {
                    bar.Top = placement.Top;
                }
                else
                {
                    bar.Left = placement.Left;
                }
            }
            bar.IsVisible = placement.Visible;
        }
    }
}
