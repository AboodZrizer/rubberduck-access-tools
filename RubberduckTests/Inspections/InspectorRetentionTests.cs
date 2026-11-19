using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Threading;
using Moq;
using NUnit.Framework;
using Rubberduck.CodeAnalysis.Inspections;
using Rubberduck.CodeAnalysis.Inspections.Logistics;
using Rubberduck.CodeAnalysis.CodeMetrics;
using Rubberduck.Parsing.VBA;
using Rubberduck.CodeAnalysis.Settings;
using RubberduckTests.Mocks;

namespace RubberduckTests.Inspections
{
    /// <summary>
    /// Regression test for PERFORMANCE_REPORT.md finding P3: inspection results (and through them declarations and whole
    /// parse trees) were kept alive after each inspection run by the thread-local lists of a ConcurrentBag on
    /// thread-pool threads until a later gen-2 collection plus finalizer pass.
    /// </summary>
    [TestFixture]
    [NonParallelizable]
    [Category("Performance")]
    public class InspectorRetentionTests
    {
        [Test]
        public void ResultsOfAFinishedRunAreCollectableByASingleFullCollection()
        {
            var vbe = MockVbeBuilder.BuildFromSingleStandardModule("Public Sub Foo()\r\nEnd Sub", out _).Object;
            using (var state = MockParser.CreateAndParse(vbe))
            {
                var weakResults = RunInspectorAndForgetResults(state);

                GC.Collect(2, GCCollectionMode.Forced, blocking: true);
                // Deliberately no GC.WaitForPendingFinalizers(): retention through finalizable ThreadLocal slots is the defect.

                Assert.IsTrue(weakResults.All(w => !w.IsAlive), "Inspection results are still referenced after the run.");
            }
        }

        [Test]
        public void ParseTreeListenersAreClearedAfterTheRun()
        {
            // P7: listener contexts used to stay until the next run, keeping the previous parse trees alive.
            var vbe = MockVbeBuilder.BuildFromSingleStandardModule("Public Sub Foo()\r\nEnd Sub", out _).Object;
            using (var state = MockParser.CreateAndParse(vbe))
            {
                var inspection = new Rubberduck.CodeAnalysis.Inspections.Concrete.OptionExplicitInspection(state);
                var inspector = InspectionsHelper.GetInspector(inspection);

                var results = inspector.FindIssuesAsync(state, CancellationToken.None).Result.ToList();

                Assert.AreEqual(1, results.Count, "the module without Option Explicit is still reported");
                var listener = (IInspectionListener<Rubberduck.Parsing.Grammar.VBAParser.ModuleContext>)((IParseTreeInspection)inspection).Listener;
                Assert.AreEqual(0, listener.Contexts().Count, "listener contexts were not released");
            }
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        private static List<WeakReference> RunInspectorAndForgetResults(RubberduckParserState state)
        {
            var weak = new List<WeakReference>();
            var inspection = new Mock<IInspection>();
            inspection.SetupGet(i => i.Severity).Returns(CodeInspectionSeverity.Warning);
            inspection.SetupGet(i => i.Name).Returns("SentinelInspection");
            inspection.Setup(i => i.GetInspectionResults(It.IsAny<CancellationToken>())).Returns(() =>
            {
                var results = Enumerable.Range(0, 50).Select(_ => new Mock<IInspectionResult>().Object).ToList();
                weak.AddRange(results.Select(r => new WeakReference(r)));
                return results;
            });

            var inspector = InspectionsHelper.GetInspector(inspection.Object);
            var found = inspector.FindIssuesAsync(state, CancellationToken.None).Result.ToList();
            Assert.AreEqual(50, found.Count);
            inspection.Reset();
            return weak;
        }
    }
}
