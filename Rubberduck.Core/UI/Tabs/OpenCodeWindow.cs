using System;
using System.Collections.Generic;
using System.Linq;

namespace Rubberduck.UI.Tabs
{
    /// <summary>An open VBE code window, as seen by one poll of the VBE.</summary>
    public sealed class OpenCodeWindow : IEquatable<OpenCodeWindow>
    {
        public OpenCodeWindow(string key, string projectName, string moduleName, bool isActive)
        {
            Key = key ?? throw new ArgumentNullException(nameof(key));
            ProjectName = projectName ?? string.Empty;
            ModuleName = moduleName ?? string.Empty;
            IsActive = isActive;
        }

        /// <summary>Stable identity of the code window (its window handle, or its caption when no handle is available).</summary>
        public string Key { get; }
        public string ProjectName { get; }
        public string ModuleName { get; }
        public bool IsActive { get; }

        public bool Equals(OpenCodeWindow other) =>
            other != null && Key == other.Key && ProjectName == other.ProjectName && ModuleName == other.ModuleName && IsActive == other.IsActive;

        public override bool Equals(object obj) => Equals(obj as OpenCodeWindow);
        public override int GetHashCode() => Key.GetHashCode();
        public override string ToString() => $"{ProjectName}.{ModuleName}{(IsActive ? " (active)" : string.Empty)}";
    }

    /// <summary>The ordered set of open code windows and the logic that maps polls of the VBE onto stable tabs.</summary>
    public sealed class ModuleTabsModel
    {
        private readonly List<OpenCodeWindow> _tabs = new List<OpenCodeWindow>();

        public IReadOnlyList<OpenCodeWindow> Tabs => _tabs;

        public OpenCodeWindow Active => _tabs.FirstOrDefault(tab => tab.IsActive);

        /// <summary>
        /// Applies a poll of the VBE. Windows keep the position they were first seen at (new windows are appended, closed
        /// ones removed), so tabs do not jump around when the VBE reorders its window list on activation.
        /// Returns true if anything visible changed (membership, order, titles or the active window).
        /// </summary>
        public bool Update(IEnumerable<OpenCodeWindow> current)
        {
            var ordered = (current ?? Enumerable.Empty<OpenCodeWindow>())
                .Where(window => window != null)
                .GroupBy(window => window.Key)
                .Select(group => group.First())
                .ToList();
            var polled = ordered.ToDictionary(window => window.Key);

            // A rename changes the key (module name). When, within one project, exactly one known window disappeared and
            // exactly one new window appeared in the same poll, the new window takes the old one's place.
            var vanished = _tabs.Where(tab => !polled.ContainsKey(tab.Key)).ToList();
            var appeared = ordered.Where(window => _tabs.All(tab => tab.Key != window.Key)).ToList();
            var renamedFrom = new Dictionary<string, OpenCodeWindow>();
            foreach (var project in vanished.Select(tab => tab.ProjectName).Distinct())
            {
                var gone = vanished.Where(tab => tab.ProjectName == project).ToList();
                var added = appeared.Where(window => window.ProjectName == project).ToList();
                if (gone.Count == 1 && added.Count == 1)
                {
                    renamedFrom[gone[0].Key] = added[0];
                }
            }

            var updated = new List<OpenCodeWindow>(ordered.Count);
            foreach (var existing in _tabs)
            {
                if (polled.TryGetValue(existing.Key, out var refreshed))
                {
                    updated.Add(refreshed);
                    polled.Remove(existing.Key);
                }
                else if (renamedFrom.TryGetValue(existing.Key, out var renamed))
                {
                    updated.Add(renamed);
                    polled.Remove(renamed.Key);
                }
            }
            updated.AddRange(ordered.Where(window => polled.ContainsKey(window.Key)));

            if (updated.SequenceEqual(_tabs))
            {
                return false;
            }

            _tabs.Clear();
            _tabs.AddRange(updated);
            return true;
        }

        /// <summary>
        /// Tab title: the module name, qualified with the project name when the same module name is open in more than
        /// one project (e.g. two Access databases referencing each other).
        /// </summary>
        public string TitleFor(OpenCodeWindow window)
        {
            var ambiguous = _tabs.Count(tab => string.Equals(tab.ModuleName, window.ModuleName, StringComparison.OrdinalIgnoreCase)) > 1;
            return ambiguous && !string.IsNullOrEmpty(window.ProjectName)
                ? $"{window.ProjectName}.{window.ModuleName}"
                : window.ModuleName;
        }
    }
}
