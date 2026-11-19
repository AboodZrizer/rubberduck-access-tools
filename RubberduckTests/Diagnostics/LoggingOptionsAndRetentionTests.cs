using System;
using System.IO;
using NUnit.Framework;
using Rubberduck.Diagnostics;

namespace RubberduckTests.Diagnostics
{
    [TestFixture]
    [Category("Diagnostics")]
    public class LoggingOptionsAndRetentionTests
    {
        private string _directory;

        [SetUp]
        public void SetUp()
        {
            _directory = Path.Combine(Path.GetTempPath(), "rd-logging-options-tests", Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_directory);
        }

        [TearDown]
        public void TearDown()
        {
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
        public void DefaultsArePerUserAndSafe()
        {
            var options = new LoggingOptions();
            var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);

            Assert.AreEqual(Path.Combine(localAppData, "Rubberduck", "Logs"), options.ResolvedLogDirectory);
            Assert.AreEqual(LogSeverity.Info, options.MinimumLevel);
            Assert.IsTrue(options.Async);
            Assert.AreEqual(5120, options.MaxFileSizeKB);
            Assert.AreEqual(10, options.MaxArchiveFiles);
            Assert.AreEqual(14, options.RetentionDays);
        }

        [Test]
        public void MissingFileYieldsDefaultsAndCreatesTheFile()
        {
            var path = Path.Combine(_directory, "Logging.xml");

            var options = LoggingOptions.Load(path);

            Assert.AreEqual(LogSeverity.Info, options.MinimumLevel);
            Assert.IsTrue(File.Exists(path));
        }

        [Test]
        public void SavedOptionsRoundTrip()
        {
            var path = Path.Combine(_directory, "Logging.xml");
            var options = new LoggingOptions
            {
                MinimumLevel = LogSeverity.Debug,
                LogDirectory = @"%TEMP%\rdlogs",
                MaxFileSizeKB = 1024,
                MaxArchiveFiles = 3,
                RetentionDays = 7,
                Async = false,
                Format = LogFormat.Json
            };

            Assert.IsTrue(LoggingOptions.TrySave(options, path));
            var loaded = LoggingOptions.Load(path);

            Assert.AreEqual(LogSeverity.Debug, loaded.MinimumLevel);
            Assert.AreEqual(Path.Combine(Path.GetFullPath(Environment.ExpandEnvironmentVariables("%TEMP%")), "rdlogs"), loaded.ResolvedLogDirectory);
            Assert.AreEqual(1024, loaded.MaxFileSizeKB);
            Assert.AreEqual(3, loaded.MaxArchiveFiles);
            Assert.AreEqual(7, loaded.RetentionDays);
            Assert.IsFalse(loaded.Async);
            Assert.AreEqual(LogFormat.Json, loaded.Format);
        }

        [Test]
        public void CorruptFileYieldsDefaults()
        {
            var path = Path.Combine(_directory, "Logging.xml");
            File.WriteAllText(path, "<RubberduckLogging><MinimumLevel>NotALevel");

            var options = LoggingOptions.Load(path);

            Assert.AreEqual(LogSeverity.Info, options.MinimumLevel);
        }

        [Test]
        public void OutOfRangeValuesAreClamped()
        {
            var options = new LoggingOptions { MaxFileSizeKB = 1, MaxArchiveFiles = 0, RetentionDays = -5, AsyncQueueLimit = 1 }.Normalize();

            Assert.AreEqual(64, options.MaxFileSizeKB);
            Assert.AreEqual(1, options.MaxArchiveFiles);
            Assert.AreEqual(0, options.RetentionDays);
            Assert.AreEqual(100, options.AsyncQueueLimit);
        }

        [TestCase("relative\\path")]
        [TestCase("")]
        [TestCase(null)]
        public void UnusableDirectoryFallsBackToDefault(string directory)
        {
            var options = new LoggingOptions { LogDirectory = directory };

            Assert.AreEqual(LoggingOptions.DefaultLogDirectory, options.ResolvedLogDirectory);
        }

        [Test]
        public void InvalidFileNameFallsBackToDefault()
        {
            Assert.AreEqual("Rubberduck.log", new LoggingOptions { FileName = "bad|name.log" }.ResolvedFileName);
        }

        [Test]
        public void RetentionDeletesOnlyOldLogFiles()
        {
            var archive = Directory.CreateDirectory(Path.Combine(_directory, "archive")).FullName;
            var now = new DateTime(2026, 11, 19, 12, 0, 0, DateTimeKind.Utc);
            var oldLog = Create(Path.Combine(_directory, "old.log"), now.AddDays(-30));
            var oldArchive = Create(Path.Combine(archive, "Rubberduck.20261001.0.log"), now.AddDays(-20));
            var recentLog = Create(Path.Combine(_directory, "Rubberduck.log"), now.AddDays(-1));
            var oldOtherFile = Create(Path.Combine(_directory, "notes.docx"), now.AddDays(-100));

            var deleted = LogRetention.Apply(_directory, 14, now);

            Assert.AreEqual(2, deleted);
            Assert.IsFalse(File.Exists(oldLog));
            Assert.IsFalse(File.Exists(oldArchive));
            Assert.IsTrue(File.Exists(recentLog));
            Assert.IsTrue(File.Exists(oldOtherFile));
        }

        [Test]
        public void RetentionDisabledOrMissingFolderDoesNothing()
        {
            Assert.AreEqual(0, LogRetention.Apply(_directory, 0));
            Assert.AreEqual(0, LogRetention.Apply(Path.Combine(_directory, "does-not-exist"), 14));
            Assert.AreEqual(0, LogRetention.Apply(null, 14));
        }

        private static string Create(string path, DateTime lastWriteUtc)
        {
            File.WriteAllText(path, "x");
            File.SetLastWriteTimeUtc(path, lastWriteUtc);
            return path;
        }
    }
}
