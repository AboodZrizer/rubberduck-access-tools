using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO.Abstractions;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Serialization;
using Rubberduck.Resources;

namespace Rubberduck.CodeAnalysis.Settings
{
    /// <summary>A naming rule: declarations of a kind (and optionally of a type) must match a prefix and/or a pattern.</summary>
    public sealed class NamingRule
    {
        [XmlAttribute, Description("Variable, Constant, Parameter, Procedure, Function, Property, Module, Class, UserForm, Enum, Type or Any.")]
        public string Kind { get; set; } = "Variable";

        [XmlAttribute, Description("Type the rule applies to (e.g. String, DAO.Recordset). Empty: any type.")]
        public string TypeName { get; set; } = string.Empty;

        [XmlAttribute, Description("Required prefix (case-sensitive). Empty: none.")]
        public string Prefix { get; set; } = string.Empty;

        [XmlAttribute, Description("Regular expression the whole name must match. Empty: none.")]
        public string Pattern { get; set; } = string.Empty;

        [XmlAttribute, Description("Maximum length; 0: no limit.")]
        public int MaxLength { get; set; }

        public override string ToString() => $"{Kind} {TypeName} {Prefix}{Pattern}".Trim();

        public bool AppliesTo(string kind, string typeName) =>
            (Kind == "Any" || string.Equals(Kind, kind, StringComparison.OrdinalIgnoreCase))
            && (string.IsNullOrEmpty(TypeName) || string.Equals(TypeName, typeName, StringComparison.OrdinalIgnoreCase)
                || typeName != null && typeName.EndsWith("." + TypeName, StringComparison.OrdinalIgnoreCase));

        /// <summary>What the name should satisfy, or null if it does.</summary>
        public string Violation(string name)
        {
            if (!string.IsNullOrEmpty(Prefix)
                && !(name.StartsWith(Prefix, StringComparison.Ordinal) && name.Length > Prefix.Length && !char.IsLower(name[Prefix.Length])))
            {
                return $"prefix '{Prefix}'";
            }
            if (MaxLength > 0 && name.Length > MaxLength)
            {
                return $"at most {MaxLength} characters";
            }
            try
            {
                return string.IsNullOrEmpty(Pattern) || Regex.IsMatch(name, "^(?:" + Pattern + ")$") ? null : $"pattern '{Pattern}'";
            }
            catch (ArgumentException)
            {
                return null; // an invalid pattern is ignored rather than flagging everything
            }
        }
    }

    /// <summary>Limits and rules of the configurable inspections; per user, in %APPDATA%\Rubberduck\InspectionOptions.xml.</summary>
    public sealed class InspectionOptions
    {
        [Category("Complexity"), DisplayName("Max complexity"), Description("Cyclomatic complexity above which a procedure is reported.")]
        public int MaxComplexity { get; set; } = 15;

        [Category("Complexity"), DisplayName("Max procedure lines"), Description("Number of lines above which a procedure is reported.")]
        public int MaxProcedureLines { get; set; } = 120;

        [Category("Complexity"), DisplayName("Max nesting"), Description("Nesting level above which a procedure is reported.")]
        public int MaxNesting { get; set; } = 5;

        [Category("Performance"), DisplayName("Incremental inspections"), Description("After small edits, re-run most inspections only on changed modules and the modules related to them.")]
        public bool IncrementalInspections { get; set; } = true;

        [Category("Naming"), DisplayName("Naming rules"), Description("Names must satisfy every rule that applies to them.")]
        public List<NamingRule> NamingRules { get; set; } = new List<NamingRule>();

        private static readonly XmlSerializer Serializer = new XmlSerializer(typeof(InspectionOptions));
        private static readonly IFileSystem DefaultFileSystem = new FileSystem();
        private static volatile InspectionOptions _current;

        public static string DefaultPath => DefaultFileSystem.Path.Combine(ApplicationConstants.RUBBERDUCK_FOLDER_PATH, "InspectionOptions.xml");

        public static InspectionOptions Current
        {
            get => _current ?? (_current = Load(DefaultFileSystem, DefaultPath));
            set => _current = value;
        }

        public static InspectionOptions Load(IFileSystem fileSystem, string path)
        {
            try
            {
                if (fileSystem.File.Exists(path))
                {
                    using (var stream = fileSystem.File.OpenRead(path))
                    {
                        return (InspectionOptions)Serializer.Deserialize(stream);
                    }
                }
            }
            catch (Exception exception) when (exception is System.IO.IOException || exception is InvalidOperationException || exception is UnauthorizedAccessException)
            {
                // unreadable: defaults
            }
            return new InspectionOptions();
        }

        public void Save() => Save(DefaultFileSystem, DefaultPath);

        public void Save(IFileSystem fileSystem, string path)
        {
            fileSystem.Directory.CreateDirectory(fileSystem.Path.GetDirectoryName(path));
            using (var stream = fileSystem.File.Create(path))
            {
                Serializer.Serialize(stream, this);
            }
        }
    }

    /// <summary>
    /// VBA procedures used by host objects (form and report properties, macros, queries), which the VBA parser cannot see.
    /// Filled by the Access usage scan; the unused-procedure inspection does not report these names.
    /// </summary>
    public static class HostReferencedProcedures
    {
        private static readonly ConcurrentDictionary<string, HashSet<string>> ByProject = new ConcurrentDictionary<string, HashSet<string>>();

        public static void Set(string projectId, IEnumerable<string> names)
        {
            ByProject[projectId ?? string.Empty] = new HashSet<string>(names, StringComparer.OrdinalIgnoreCase);
            System.Threading.Interlocked.Increment(ref _version);
        }

        private static int _version;

        /// <summary>Changes whenever the known names change.</summary>
        public static int Version => _version;

        public static bool Contains(string projectId, string name) =>
            ByProject.TryGetValue(projectId ?? string.Empty, out var names) && names.Contains(name);

        private static readonly Regex Call = new Regex(@"(?:^|[=(,\s!&+*/<>-])([A-Za-z_]\w*)\s*\(", RegexOptions.Compiled);

        /// <summary>
        /// Names called in the text form of Access objects (SaveAsText): expressions such as <c>OnClick ="=DoIt()"</c>,
        /// macro arguments of RunCode, and functions used in query SQL and control sources.
        /// </summary>
        public static IEnumerable<string> NamesIn(string objectText) =>
            Call.Matches(objectText ?? string.Empty).Cast<Match>().Select(match => match.Groups[1].Value).Distinct(StringComparer.OrdinalIgnoreCase);
    }
}
