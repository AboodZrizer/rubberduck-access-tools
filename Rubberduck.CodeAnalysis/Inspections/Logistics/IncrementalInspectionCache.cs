using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Threading;
using Antlr4.Runtime.Tree;
using Rubberduck.CodeAnalysis.Inspections.Abstract;
using Rubberduck.CodeAnalysis.Settings;
using Rubberduck.Parsing.VBA;
using Rubberduck.Parsing.VBA.DeclarationCaching;
using Rubberduck.Parsing.VBA.ReferenceManagement;
using Rubberduck.VBEditor;

namespace Rubberduck.CodeAnalysis.Inspections.Logistics
{
    /// <summary>
    /// Keeps the results of the previous inspection run, so that after an edit most inspections only look at the changed
    /// modules and the modules that reference them or are referenced by them (before or after the edit). Inspections that
    /// need information about the whole project are always run in full.
    /// </summary>
    internal sealed class IncrementalInspectionCache
    {
        /// <summary>Below this size a full run is cheap, and nothing is kept between runs.</summary>
        internal const int MinimumModules = 10;

        private readonly IModuleToModuleReferenceManager _references;
        private Dictionary<QualifiedModuleName, IParseTree> _trees;
        private Dictionary<QualifiedModuleName, HashSet<QualifiedModuleName>> _related;
        private ConcurrentDictionary<IInspection, Dictionary<QualifiedModuleName, List<IInspectionResult>>> _results = NewResults();
        private InspectionOptions _options;
        private int _hostVersion;

        public IncrementalInspectionCache(IModuleToModuleReferenceManager references)
        {
            _references = references;
        }

        private static ConcurrentDictionary<IInspection, Dictionary<QualifiedModuleName, List<IInspectionResult>>> NewResults() =>
            new ConcurrentDictionary<IInspection, Dictionary<QualifiedModuleName, List<IInspectionResult>>>();

        public void Clear()
        {
            _trees = null;
            _related = null;
            _results = NewResults();
        }

        /// <summary>Whether the inspection has results of the previous run to build on.</summary>
        public bool HasResults(IInspection inspection) => _results.ContainsKey(inspection);

        public void Forget(IInspection inspection) => _results.TryRemove(inspection, out _);

        private static readonly ConcurrentDictionary<Type, bool> Incremental = new ConcurrentDictionary<Type, bool>();

        /// <summary>Whether the results of an inspection for a module only depend on that module and the modules related to it.</summary>
        public static bool IsIncremental(IInspection inspection) => Incremental.GetOrAdd(inspection.GetType(), type =>
        {
            var local = false;
            for (var current = type; current != null && current != typeof(object); current = current.BaseType)
            {
                var name = current.Name;
                if (name.Contains("GlobalInformation") || name.Contains("MemberAccessMayReturnNothing"))
                {
                    return false;
                }
                local |= name.StartsWith("ParseTreeInspectionBase") || name.StartsWith("DeclarationInspectionBaseBase") || name.StartsWith("IdentifierReferenceInspectionBase");
            }
            // An inspection with its own way of collecting results is not taken apart.
            var collect = type.GetMethod("DoGetInspectionResults", BindingFlags.Instance | BindingFlags.NonPublic, null, new[] { typeof(DeclarationFinder) }, null);
            return local && collect != null && collect.DeclaringType?.Namespace == typeof(InspectionBase).Namespace;
        });

        /// <summary>The modules to inspect again, or null for a full run.</summary>
        public IReadOnlyCollection<QualifiedModuleName> AffectedModules(RubberduckParserState state)
        {
            var trees = state.ParseTrees.ToDictionary(tree => tree.Key, tree => tree.Value);
            if (_references == null || _trees == null || !InspectionOptions.Current.IncrementalInspections
                || !ReferenceEquals(_options, InspectionOptions.Current) || _hostVersion != HostReferencedProcedures.Version
                || trees.Count != _trees.Count || !trees.Keys.All(_trees.ContainsKey))
            {
                _results = NewResults();
                return null;
            }

            var changed = trees.Where(tree => !ReferenceEquals(tree.Value, _trees[tree.Key])).Select(tree => tree.Key).ToList();
            var affected = new HashSet<QualifiedModuleName>(changed);
            foreach (var module in changed)
            {
                affected.UnionWith(_related.TryGetValue(module, out var before) ? before : Enumerable.Empty<QualifiedModuleName>());
                affected.UnionWith(Related(module));
            }
            if (affected.Count * 2 > trees.Count)
            {
                _results = NewResults();
                return null;
            }
            return affected;
        }

        private IEnumerable<QualifiedModuleName> Related(QualifiedModuleName module) =>
            _references.ModulesReferencedBy(module).Concat(_references.ModulesReferencing(module));

        public IEnumerable<IInspectionResult> Results(IInspection inspection, IReadOnlyCollection<QualifiedModuleName> affected, CancellationToken token)
        {
            if (!IsIncremental(inspection))
            {
                return inspection.GetInspectionResults(token);
            }

            Dictionary<QualifiedModuleName, List<IInspectionResult>> byModule;
            if (affected == null || !_results.TryGetValue(inspection, out var known))
            {
                byModule = inspection.GetInspectionResults(token)
                    .GroupBy(result => result.QualifiedSelection.QualifiedName)
                    .ToDictionary(group => group.Key, group => group.ToList());
            }
            else
            {
                byModule = known.Where(entry => !affected.Contains(entry.Key)).ToDictionary(entry => entry.Key, entry => entry.Value);
                foreach (var module in affected)
                {
                    token.ThrowIfCancellationRequested();
                    var results = inspection.GetInspectionResults(module, token).ToList();
                    if (results.Count > 0)
                    {
                        byModule[module] = results;
                    }
                }
            }
            _results[inspection] = byModule;
            return byModule.Values.SelectMany(results => results);
        }

        /// <summary>Called when a run finished; a cancelled or failed run leaves nothing to build on.</summary>
        public void Complete(RubberduckParserState state)
        {
            var trees = state.ParseTrees.ToDictionary(tree => tree.Key, tree => tree.Value);
            if (_references == null || trees.Count < MinimumModules)
            {
                Clear();
                return;
            }
            _trees = trees;
            _related = trees.Keys.ToDictionary(module => module, module => new HashSet<QualifiedModuleName>(Related(module)));
            _options = InspectionOptions.Current;
            _hostVersion = HostReferencedProcedures.Version;
        }
    }
}
