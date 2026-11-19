using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using NLog;
using NLog.Config;
using NUnit.Framework;
using Rubberduck.Diagnostics;

namespace RubberduckTests.Diagnostics
{
    [TestFixture]
    [NonParallelizable]
    [Category("Diagnostics")]
    public class DiagnosticReportTests
    {
        private LoggingConfiguration _originalConfiguration;
        private string _directory;

        [OneTimeSetUp]
        public void SaveGlobalConfiguration()
        {
            _originalConfiguration = LogManager.Configuration;
        }

        [OneTimeTearDown]
        public void RestoreGlobalConfiguration()
        {
            RubberduckLog.Shutdown();
            LogManager.Configuration = _originalConfiguration;
            LogManager.GlobalThreshold = LogLevel.Trace;
        }

        [SetUp]
        public void SetUp()
        {
            _directory = Path.Combine(Path.GetTempPath(), "rd-report-tests", Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_directory);
            RubberduckLog.Initialize(new LoggingOptions
            {
                LogDirectory = Path.Combine(_directory, "logs"),
                MinimumLevel = LogSeverity.Trace,
                Async = false,
                RetentionDays = 0
            }, "2.5.9.1");
        }

        [TearDown]
        public void TearDown()
        {
            RubberduckLog.Shutdown();
            try
            {
                Directory.Delete(_directory, true);
            }
            catch
            {
                // best effort
            }
        }

        [Test]
        public void ReportContainsStandardSections()
        {
            var text = DiagnosticReport.BuildText();

            StringAssert.Contains("== Environment ==", text);
            StringAssert.Contains("Rubberduck version: 2.5.9.1", text);
            StringAssert.Contains("== Logging ==", text);
            StringAssert.Contains("Minimum level: Trace", text);
            StringAssert.Contains("== VBE add-in registrations ==", text);
            StringAssert.Contains("== Loaded assemblies ==", text);
            StringAssert.Contains("Rubberduck.Diagnostics", text);
            StringAssert.Contains("== Log tail", text);
        }

        [Test]
        public void ReportIncludesRedactedLogTail()
        {
            RubberduckLog.For("Report.Test").Info("visible entry");
            // Bypasses write-time redaction to prove the report redacts again.
            File.AppendAllText(RubberduckLog.LogFilePath, "raw line with password=LeakMe" + Environment.NewLine);

            var text = DiagnosticReport.BuildText();

            StringAssert.Contains("visible entry", text);
            Assert.That(text, Does.Not.Contain("LeakMe"));
        }

        [Test]
        public void ContributorSectionsAreIncludedAndRedacted()
        {
            var contributor = new TestContributor("Plugin State", "plugin token=SuperSecret ok");
            DiagnosticReport.RegisterContributor(contributor);
            try
            {
                var text = DiagnosticReport.BuildText();

                StringAssert.Contains("== Plugin State ==", text);
                StringAssert.Contains("plugin token=", text);
                Assert.That(text, Does.Not.Contain("SuperSecret"));
            }
            finally
            {
                DiagnosticReport.UnregisterContributor(contributor);
            }
        }

        [Test]
        public void FailingContributorDoesNotBreakTheReport()
        {
            var contributor = new TestContributor("Broken", null);
            DiagnosticReport.RegisterContributor(contributor);
            try
            {
                var text = DiagnosticReport.BuildText();

                StringAssert.Contains("== Broken ==", text);
                StringAssert.Contains("[section failed: InvalidOperationException", text);
                StringAssert.Contains("== Log tail", text);
            }
            finally
            {
                DiagnosticReport.UnregisterContributor(contributor);
            }
        }

        [Test]
        public void ExportWritesZipWithReportAndLogs()
        {
            RubberduckLog.For("Export.Test").Info("exported entry");
            var output = Path.Combine(_directory, "out");

            var path = DiagnosticReport.Export(output);

            Assert.IsNotNull(path);
            Assert.IsTrue(File.Exists(path));
            using (var zip = ZipFile.OpenRead(path))
            {
                var names = zip.Entries.Select(e => e.FullName).ToList();
                CollectionAssert.Contains(names, "report.txt");
                CollectionAssert.Contains(names, "logs/Rubberduck.log");
                using (var reader = new StreamReader(zip.GetEntry("logs/Rubberduck.log").Open()))
                {
                    StringAssert.Contains("exported entry", reader.ReadToEnd());
                }
            }
        }

        [Test]
        public void ExportToUnwritableLocationReturnsNull()
        {
            var invalid = Path.Combine(_directory, "file-not-folder");
            File.WriteAllText(invalid, "x");

            Assert.IsNull(DiagnosticReport.Export(invalid));
        }

        private sealed class TestContributor : IDiagnosticReportContributor
        {
            private readonly string _content;

            public TestContributor(string name, string content)
            {
                SectionName = name;
                _content = content;
            }

            public string SectionName { get; }

            public void Contribute(TextWriter writer)
            {
                if (_content == null)
                {
                    throw new InvalidOperationException("contributor failure");
                }
                writer.WriteLine(_content);
            }
        }
    }
}
