using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Threading;
using Moq;
using NUnit.Framework;
using Rubberduck.CodeAnalysis.Inspections;
using Rubberduck.CodeAnalysis.Inspections.Abstract;
using Rubberduck.CodeAnalysis.Inspections.Logistics;
using Rubberduck.CodeAnalysis.Settings;
using Rubberduck.Parsing.VBA;
using Rubberduck.Parsing.VBA.ReferenceManagement;
using Rubberduck.SettingsProvider;
using Rubberduck.VBEditor.SafeComWrappers;
using RubberduckTests.Mocks;

namespace RubberduckTests.Inspections
{
    [TestFixture]
    [NonParallelizable]
    [Category("Inspections")]
    [Category("AccessInspections")]
    public class IncrementalInspectionTests
    {
        private static IReadOnlyList<IInspection> AllInspections(RubberduckParserState state) =>
            typeof(Inspector).Assembly.GetTypes()
                .Where(type => typeof(IInspection).IsAssignableFrom(type) && !type.IsAbstract && type.IsSubclassOf(typeof(InspectionBase)))
                .Where(type => type.GetConstructors().Any(c => c.GetParameters().Length == 1 && c.GetParameters()[0].ParameterType == typeof(IDeclarationFinderProvider)))
                .Select(type => (IInspection)Activator.CreateInstance(type, state))
                .ToList();

        private static Inspector NewInspector(RubberduckParserState state, IModuleToModuleReferenceManager references)
        {
            var provider = new Mock<IInspectionProvider>();
            provider.Setup(p => p.Inspections).Returns(AllInspections(state));
            var settings = new Mock<IConfigurationService<CodeInspectionSettings>>();
            settings.Setup(s => s.Read()).Returns(new CodeInspectionSettings());
            return new Inspector(settings.Object, provider.Object, references);
        }

        private static List<string> Describe(IEnumerable<IInspectionResult> results) =>
            results.Select(r => $"{r.Inspection.Name}|{r.QualifiedSelection.QualifiedName.ComponentName}|{r.QualifiedSelection.Selection}|{r.Description}").OrderBy(s => s, StringComparer.Ordinal).ToList();

        // Each module calls the next one, so edits affect their neighbours.
        private static string Code(int i, string call, string extra) =>
            $"Public field{i}\r\nPublic Sub Run{i}(ByRef a, b)\r\n    Dim unused{i}, x As Integer\r\n    x = a\r\n    Call {call}\r\n    If x = 1 Then\r\n    End If\r\n    Dim s: s = \"\"\r\n{extra}End Sub\r\nPrivate Function Never{i}()\r\nEnd Function\r\nPublic Function Used{i}() As String\r\nEnd Function\r\n";

        private static object Field(object target, Type fieldType) =>
            Enumerable.Repeat(target.GetType(), 1).SelectMany(t => new[] { t, t.BaseType })
                .SelectMany(t => t.GetFields(BindingFlags.Instance | BindingFlags.NonPublic))
                .First(f => f.FieldType == fieldType).GetValue(target);

        [TestCase("Used4()", "")]                                              // stops using module 3, starts using module 4
        [TestCase("Used3()", "    Debug.Print field7\r\n    Run5 1, 2\r\n")]   // new references
        [TestCase("Used3()", "    Dim another\r\n")]                          // local change
        public void IncrementalRunFindsExactlyWhatAFullRunFinds(string call, string extra)
        {
            InspectionOptions.Current = new InspectionOptions();
            var modules = Enumerable.Range(0, 14).Select(i => ("Module" + i, Code(i, $"Used{(i + 1) % 14}()", string.Empty), ComponentType.StandardModule)).ToArray();
            var vbe = MockVbeBuilder.BuildFromModules(modules).Object;
            var parser = MockParser.Create(vbe);
            using (var state = parser.State)
            {
                parser.Parse(new CancellationTokenSource());
                var cache = (IParsingCacheService)Field(parser, typeof(IParsingCacheService));
                var references = (IModuleToModuleReferenceManager)Field(cache, typeof(IModuleToModuleReferenceManager));
                var incremental = NewInspector(state, references);
                var first = Describe(incremental.FindIssuesAsync(state, CancellationToken.None).Result);
                Assert.IsNull(incremental.LastIncrementalModules, "the first run is a full run");
                Assert.That(first.Count, Is.GreaterThan(50));

                var module = vbe.VBProjects[0].VBComponents["Module2"].CodeModule;
                module.DeleteLines(1, module.CountOfLines);
                module.InsertLines(1, Code(2, call, extra));
                parser.Parse(new CancellationTokenSource());

                var second = Describe(incremental.FindIssuesAsync(state, CancellationToken.None).Result);
                var full = Describe(NewInspector(state, null).FindIssuesAsync(state, CancellationToken.None).Result);

                Assert.IsNotNull(incremental.LastIncrementalModules, "the second run is incremental");
                Assert.That(incremental.LastIncrementalModules.Count, Is.LessThan(8));
                CollectionAssert.AreNotEqual(first, second);
                CollectionAssert.AreEqual(full, second);
            }
        }
    }

    [TestFixture]
    [Category("AccessInspections")]
    public class ParseRequestBatchTests
    {
        [Test]
        public void ScopesOnlySurviveWhenTheRequestIsTheSame()
        {
            var a = new ScopedParseRequest("a", _ => true);
            var b = new ScopedParseRequest("b", _ => true);
            var structural = new StructuralChangeParseRequest(this);

            Assert.AreSame(a, ParseRequestBatch.Merge(a, a));
            Assert.IsNotInstanceOf<ScopedParseRequest>(ParseRequestBatch.Merge(a, b));
            Assert.AreSame(this, ParseRequestBatch.Merge(a, this));
            Assert.AreSame(this, ParseRequestBatch.Merge(this, a));
            Assert.AreSame(structural, ParseRequestBatch.Merge(a, structural));
        }
    }
}
