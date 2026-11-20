using System;
using System.Collections.Generic;
using System.Linq;
using Rubberduck.VBEditor;
using Rubberduck.VBEditor.SafeComWrappers;

namespace Rubberduck.UI.Tabs
{
    /// <summary>An open VBE code window, as seen by one poll of the VBE.</summary>
    public sealed class OpenCodeWindow : IEquatable<OpenCodeWindow>
    {
        public OpenCodeWindow(string key, string projectName, string moduleName, bool isActive)
            : this(key, projectName, moduleName, isActive, ComponentType.Undefined, default)
        {
        }

        public OpenCodeWindow(string key, string projectName, string moduleName, bool isActive, ComponentType kind, QualifiedModuleName module)
        {
            Key = key ?? throw new ArgumentNullException(nameof(key));
            ProjectName = projectName ?? string.Empty;
            ModuleName = moduleName ?? string.Empty;
            IsActive = isActive;
            Kind = kind;
            Module = module;
        }

        /// <summary>Stable identity of the code window (project id + module name).</summary>
        public string Key { get; }
        public string ProjectName { get; }
        public string ModuleName { get; }
        public bool IsActive { get; }

        /// <summary>Kind of component (standard module, class, form, document), used for the tab's colour marker.</summary>
        public ComponentType Kind { get; }

        /// <summary>The module shown in the window (used to reopen it after it was closed).</summary>
        public QualifiedModuleName Module { get; }

        public bool Equals(OpenCodeWindow other) =>
            other != null && Key == other.Key && ProjectName == other.ProjectName && ModuleName == other.ModuleName && IsActive == other.IsActive && Kind == other.Kind;

        public override bool Equals(object obj) => Equals(obj as OpenCodeWindow);
        public override int GetHashCode() => Key.GetHashCode();
        public override string ToString() => $"{ProjectName}.{ModuleName}{(IsActive ? " (active)" : string.Empty)}";
    }

    /// <summary>The ordered set of open code windows and the logic that maps polls of the VBE onto stable tabs.</summary>
    public sealed class ModuleTabsModel
    {
        public const int MaxRecentlyClosed = 10;

        private readonly List<OpenCodeWindow> _tabs = new List<OpenCodeWindow>();
        private readonly List<OpenCodeWindow> _recentlyClosed = new List<OpenCodeWindow>();
        private readonly HashSet<string> _pinned = new HashSet<string>();

        /// <summary>Tabs in display order: pinned tabs first (in their own order), then the others.</summary>
        public IReadOnlyList<OpenCodeWindow> DisplayTabs =>
            _tabs.Where(tab => _pinned.Contains(tab.Key)).Concat(_tabs.Where(tab => !_pinned.Contains(tab.Key))).ToList();

        /// <summary>Code windows closed during this session, most recent first (at most <see cref="MaxRecentlyClosed"/>).</summary>
        public IReadOnlyList<OpenCodeWindow> RecentlyClosed => _recentlyClosed;

        public bool IsPinned(string key) => key != null && _pinned.Contains(key);

        /// <summary>Pins or unpins an open tab. Pinned tabs are shown first and ignore close requests from the strip.</summary>
        public bool TogglePin(string key)
        {
            if (key == null || _tabs.All(tab => tab.Key != key))
            {
                return false;
            }
            if (!_pinned.Remove(key))
            {
                _pinned.Add(key);
            }
            return true;
        }

        /// <summary>Removes and returns the most recently closed window that is not open again (null if none).</summary>
        public OpenCodeWindow TakeRecentlyClosed()
        {
            var next = _recentlyClosed.FirstOrDefault();
            if (next != null)
            {
                _recentlyClosed.RemoveAt(0);
            }
            return next;
        }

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

            // Windows that disappeared (and were not renamed) become "recently closed", most recent first.
            var renamedKeys = new HashSet<string>(renamedFrom.Keys);
            foreach (var closed in _tabs.Where(tab => !updated.Any(u => u.Key == tab.Key) && !renamedKeys.Contains(tab.Key)))
            {
                _recentlyClosed.RemoveAll(entry => entry.Key == closed.Key);
                _recentlyClosed.Insert(0, closed);
            }
            if (_recentlyClosed.Count > MaxRecentlyClosed)
            {
                _recentlyClosed.RemoveRange(MaxRecentlyClosed, _recentlyClosed.Count - MaxRecentlyClosed);
            }
            _recentlyClosed.RemoveAll(entry => updated.Any(u => u.Key == entry.Key));
            _pinned.RemoveWhere(key => updated.All(u => u.Key != key));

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
