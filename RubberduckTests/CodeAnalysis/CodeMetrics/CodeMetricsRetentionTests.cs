using System.Linq;
using System.Reflection;
using NUnit.Framework;
using Rubberduck.CodeAnalysis.CodeMetrics;
using RubberduckTests.Mocks;

namespace RubberduckTests.CodeAnalysis.CodeMetrics
{
    /// <summary>
    /// Regression test for PERFORMANCE_REPORT.md finding P7: the metric listeners kept the last DeclarationFinder (and with
    /// it every declaration and parse tree of that parse, even of a closed database) alive after computing metrics.
    /// </summary>
    [TestFixture]
    [Category("Performance")]
    public class CodeMetricsRetentionTests
    {
        [Test]
        public void ListenersDoNotKeepTheDeclarationFinderAfterComputingMetrics()
        {
            var metrics = new CodeMetric[] { new LineCountModuleMetric(), new CyclomaticComplexityMemberMetric(), new NestingLevelMetric() };
            var analyst = new CodeMetricsAnalyst(metrics);
            const string code = "Public Sub Foo()\r\n    If True Then\r\n        Debug.Print 1\r\n    End If\r\nEnd Sub";

            using (var state = MockParser.ParseString(code, out _))
            {
                var results = analyst.GetMetrics(state).ToList();
                Assert.IsNotEmpty(results);
            }

            foreach (var metric in metrics)
            {
                var listener = metric.TreeListener;
                var finder = FindField(listener.GetType(), "_finder")?.GetValue(listener);
                Assert.IsNull(finder, $"{metric.GetType().Name}'s listener still references a DeclarationFinder.");
            }
        }

        [Test]
        public void ResultsAreUnchangedByMaterialization()
        {
            var analyst = new CodeMetricsAnalyst(new CodeMetric[] { new LineCountModuleMetric() });
            const string code = "Public Sub Foo()\r\nEnd Sub\r\n";

            using (var state = MockParser.ParseString(code, out _))
            {
                var results = analyst.GetMetrics(state).ToList();
                var lineCount = results.OfType<LineCountModuleMetricResult>().Single();
                Assert.IsNotNull(lineCount.Declaration);
            }
        }

        private static FieldInfo FindField(System.Type type, string name)
        {
            for (var current = type; current != null; current = current.BaseType)
            {
                var field = current.GetField(name, BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public);
                if (field != null)
                {
                    return field;
                }
            }
            return null;
        }
    }
}
