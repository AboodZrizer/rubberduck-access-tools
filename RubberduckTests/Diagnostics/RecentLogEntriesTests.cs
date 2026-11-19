using System;
using System.IO;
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
    public class RecentLogEntriesTests
    {
        private LoggingConfiguration _original;
        private string _directory;

        [SetUp]
        public void SetUp()
        {
            _original = LogManager.Configuration;
            _directory = Path.Combine(Path.GetTempPath(), "rd-recent-tests", Guid.NewGuid().ToString("N"));
            RecentLogEntries.Clear();
            RubberduckLog.Initialize(new LoggingOptions { LogDirectory = _directory, Async = false, RetentionDays = 0, MinimumLevel = LogSeverity.Debug }, "1.0");
        }

        [TearDown]
        public void TearDown()
        {
            RubberduckLog.Shutdown();
            LogManager.Configuration = _original;
            LogManager.GlobalThreshold = LogLevel.Trace;
            RecentLogEntries.Clear();
            try { Directory.Delete(_directory, true); } catch { }
        }

        [Test]
        public void EntriesAreCapturedRedactedAndInOrder()
        {
            var logger = RubberduckLog.For("Recent.Test");
            logger.Info("first");
            logger.Warning("second password=Secret1");

            var entries = RecentLogEntries.Since();

            Assert.AreEqual(2, entries.Count);
            Assert.AreEqual("first", entries[0].Message);
            Assert.AreEqual(LogSeverity.Warning, entries[1].Severity);
            Assert.AreEqual("Recent.Test", entries[1].Component);
            Assert.That(entries[1].Message, Does.Not.Contain("Secret1"));
            Assert.Less(entries[0].Sequence, entries[1].Sequence);
        }

        [Test]
        public void SinceReturnsOnlyNewerEntries()
        {
            var logger = RubberduckLog.For("Recent.Test");
            logger.Info("a");
            var last = RecentLogEntries.Since().Last().Sequence;
            logger.Info("b");

            var newer = RecentLogEntries.Since(last);

            Assert.AreEqual(1, newer.Count);
            Assert.AreEqual("b", newer[0].Message);
        }

        [Test]
        public void BufferIsBounded()
        {
            var logger = RubberduckLog.For("Recent.Test");
            for (var i = 0; i < RecentLogEntries.Capacity + 250; i++)
            {
                logger.Debug("entry " + i);
            }

            var entries = RecentLogEntries.Since();

            Assert.AreEqual(RecentLogEntries.Capacity, entries.Count);
            Assert.AreEqual("entry " + (RecentLogEntries.Capacity + 249), entries.Last().Message);
        }

        [Test]
        public void EntriesBelowTheLevelAreNotCaptured()
        {
            RubberduckLog.SetMinimumLevel(LogSeverity.Warning);
            RubberduckLog.For("Recent.Test").Info("dropped");

            Assert.AreEqual(0, RecentLogEntries.Since().Count);
        }

        [Test]
        public void ExceptionSummaryIsAppended()
        {
            RubberduckLog.For("Recent.Test").Error(new InvalidOperationException("boom"), "failed");

            StringAssert.Contains("InvalidOperationException", RecentLogEntries.Since().Single().Message);
            StringAssert.Contains("boom", RecentLogEntries.Since().Single().Message);
        }
    }
}
