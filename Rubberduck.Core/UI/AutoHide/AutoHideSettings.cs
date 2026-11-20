using System;
using System.Collections.Generic;
using System.IO.Abstractions;
using System.Linq;
using System.Xml.Serialization;

namespace Rubberduck.UI.AutoHide
{
    /// <summary>One window that can be auto-hidden to an edge bar.</summary>
    public sealed class AutoHideEntry
    {
        /// <summary>Stable id: <c>vbe:Immediate</c>, <c>vbe:ProjectWindow</c>, ... or <c>rd:{ClassId}</c> for Rubberduck panels.</summary>
        [XmlAttribute] public string Id { get; set; }
        [XmlAttribute] public bool Enabled { get; set; }
        [XmlAttribute] public EdgeSide Side { get; set; }

        /// <summary>Width (left/right edge) or height (bottom edge) of the flown-out window, in pixels; 0 = default.</summary>
        [XmlAttribute] public int FlyoutSize { get; set; }
    }

    /// <summary>Per-user auto-hide choices, stored as XML in the Rubberduck settings folder (no registry, no admin rights).</summary>
    [XmlRoot("AutoHide")]
    public sealed class AutoHideSettings
    {
        /// <summary>Whether the module tab strip above the code area is shown.</summary>
        [XmlAttribute] public bool TabsVisible { get; set; } = true;

        [XmlElement("Window")]
        public List<AutoHideEntry> Windows { get; set; } = new List<AutoHideEntry>();

        public AutoHideEntry Get(string id) => Windows.FirstOrDefault(entry => string.Equals(entry.Id, id, StringComparison.Ordinal));

        public AutoHideEntry GetOrAdd(string id, EdgeSide defaultSide)
        {
            var entry = Get(id);
            if (entry == null)
            {
                entry = new AutoHideEntry { Id = id, Enabled = false, Side = defaultSide };
                Windows.Add(entry);
            }
            return entry;
        }

        private static readonly XmlSerializer Serializer = new XmlSerializer(typeof(AutoHideSettings));

        /// <summary>Loads the settings; a missing or unreadable file gives <paramref name="defaults"/>.</summary>
        public static AutoHideSettings Load(IFileSystem fileSystem, string path, Func<AutoHideSettings> defaults)
        {
            try
            {
                if (fileSystem.File.Exists(path))
                {
                    using (var stream = fileSystem.File.OpenRead(path))
                    {
                        if (Serializer.Deserialize(stream) is AutoHideSettings loaded)
                        {
                            loaded.Windows = loaded.Windows.Where(entry => !string.IsNullOrEmpty(entry.Id)).ToList();
                            return loaded;
                        }
                    }
                }
            }
            catch (Exception exception) when (exception is System.IO.IOException || exception is InvalidOperationException || exception is UnauthorizedAccessException)
            {
                // fall back to defaults; the file is rewritten on the next change
            }
            return defaults();
        }

        /// <summary>Saves atomically (write to a temporary file, then replace).</summary>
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
    }
}
