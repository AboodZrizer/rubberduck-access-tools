using System;
using Rubberduck.VBEditor;

namespace Rubberduck.Parsing.VBA
{
    /// <summary>
    /// Requestor of a parse caused by a structural VBE change (project or component added, removed or renamed). A run in
    /// progress works on objects that may be gone, so it is cancelled instead of being allowed to finish.
    /// </summary>
    public sealed class StructuralChangeParseRequest
    {
        public StructuralChangeParseRequest(object source)
        {
            Source = source;
        }

        public object Source { get; }
    }

    /// <summary>
    /// Requestor of a parse limited to some modules. Known, up-to-date modules outside the scope are not checked for changes
    /// (which would read their whole text); modules that were never parsed, and modules referencing re-parsed ones, are
    /// still processed, so the resolved state stays consistent.
    /// </summary>
    public sealed class ScopedParseRequest
    {
        private readonly Func<QualifiedModuleName, bool> _includes;

        public ScopedParseRequest(string description, Func<QualifiedModuleName, bool> includes)
        {
            Description = description;
            _includes = includes;
        }

        public string Description { get; }

        public bool Includes(QualifiedModuleName module) => _includes(module);
    }

    /// <summary>Combines the requestors of two requests that are served by one parse run.</summary>
    public static class ParseRequestBatch
    {
        private static readonly object Unscoped = new object();

        /// <summary>
        /// A scope only survives if both requests are the same one; two different scopes become a full parse.
        /// A structural change is kept, so that the run still counts as structural.
        /// </summary>
        public static object Merge(object first, object second)
        {
            if (ReferenceEquals(first, second))
            {
                return first;
            }
            if (first is StructuralChangeParseRequest || second is StructuralChangeParseRequest)
            {
                return first is StructuralChangeParseRequest ? first : second;
            }
            if (first is ScopedParseRequest && second is ScopedParseRequest)
            {
                return Unscoped;
            }
            return first is ScopedParseRequest ? second : first;
        }
    }
}
