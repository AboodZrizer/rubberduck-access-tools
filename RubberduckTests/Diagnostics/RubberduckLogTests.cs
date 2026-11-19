using System;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using NLog;
using NLog.Config;
using NLog.Targets;
using NUnit.Framework;
using Rubberduck.Diagnostics;
using Rubberduck.Diagnostics.Internal;

namespace RubberduckTests.Diagnostics
{
    [TestFixture]
    [NonParallelizable]
    [Category("Diagnostics")]
    public class RubberduckLogTests
    {
        private LoggingConfiguration _originalConfiguration;
        private string _directory;
        private MemoryTarget _memory;

        [OneTimeSetUp]
        public void SaveGlobalConfiguration()
        {
            _originalConfiguration = LogManager.Configuration;
        }

        [OneTimeTearDown]
        public void RestoreGlobalConfiguration()
        {
            RubberduckLog.Shutdown();
            GlobalExceptionMonitor.Uninstall();
            LogManager.Configuration = _originalConfiguration;
            LogManager.GlobalThreshold = LogLevel.Trace;
        }

        [SetUp]
        public void SetUp()
        {
            _directory = Path.Combine(Path.GetTempPath(), "rd-logging-tests", Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_directory);
            _memory = new MemoryTarget("memory") { Layout = LoggingConfigurator.TextLayout };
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

        private LoggingOptions Options(LogSeverity minimum = LogSeverity.Trace, bool async = false) => new LoggingOptions
        {
            LogDirectory = _directory,
            MinimumLevel = minimum,
            Async = async,
            RetentionDays = 0
        };

        private void Initialize(LoggingOptions options) => RubberduckLog.InitializeCore(options, "9.8.7.6", _memory);

        private string FileContent()
        {
            RubberduckLog.Flush();
            var path = Path.Combine(_directory, "Rubberduck.log");
            return File.Exists(path) ? File.ReadAllText(path) : string.Empty;
        }

        [Test]
        public void EntryContainsAllStructuredFields()
        {
            Initialize(Options());
            var logger = RubberduckLog.For("Test.Component");

            using (CorrelationContext.BeginScope("corr00000001"))
            {
                logger.Info("Hello world", LoggerExtensions.Props("count", 3));
            }

            var line = _memory.Logs.Single();
            Assert.That(line, Does.Match(@"^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}[+-]\d{2}:\d{2}\|"));
            Assert.That(line, Does.Contain("|INFO|"));
            Assert.That(line, Does.Contain("|v9.8.7.6|"));
            Assert.That(line, Does.Contain($"|pid {System.Diagnostics.Process.GetCurrentProcess().Id}|"));
            Assert.That(line, Does.Contain($"|tid {Thread.CurrentThread.ManagedThreadId}|"));
            Assert.That(line, Does.Contain($"|sid {RubberduckLog.SessionId}|"));
            Assert.That(line, Does.Contain("|cid corr00000001|"));
            Assert.That(line, Does.Contain("|Test.Component|Hello world {count=3}"));
        }

        [TestCase(LogSeverity.Trace, "TRACE")]
        [TestCase(LogSeverity.Debug, "DEBUG")]
        [TestCase(LogSeverity.Info, "INFO")]
        [TestCase(LogSeverity.Warning, "WARNING")]
        [TestCase(LogSeverity.Error, "ERROR")]
        [TestCase(LogSeverity.Critical, "CRITICAL")]
        public void AllSeveritiesAreWrittenWithTheirName(LogSeverity severity, string name)
        {
            Initialize(Options());

            RubberduckLog.For("x").Log(severity, "message");

            Assert.That(_memory.Logs.Single(), Does.Contain("|" + name + "|"));
        }

        [Test]
        public void EntriesBelowMinimumLevelAreDropped()
        {
            Initialize(Options(LogSeverity.Warning));
            var logger = RubberduckLog.For("x");

            logger.Info("info");
            logger.Warning("warn");

            Assert.AreEqual(1, _memory.Logs.Count);
            Assert.IsFalse(logger.IsEnabled(LogSeverity.Info));
            Assert.IsTrue(logger.IsEnabled(LogSeverity.Error));
        }

        [Test]
        public void MinimumLevelCanBeChangedAtRuntime()
        {
            Initialize(Options(LogSeverity.Error));
            var logger = RubberduckLog.For("x");
            logger.Info("dropped");

            RubberduckLog.SetMinimumLevel(LogSeverity.Debug);
            logger.Debug("kept");
            RubberduckLog.SetMinimumLevel(LogSeverity.Off);
            logger.Critical("dropped too");

            Assert.AreEqual(1, _memory.Logs.Count);
            StringAssert.Contains("kept", _memory.Logs[0]);
        }

        [Test]
        public void LegacyNLogLoggersShareTheConfiguration()
        {
            Initialize(Options());

            LogManager.GetLogger("Legacy.Component").Warn("from legacy password=abc123");

            var line = _memory.Logs.Single();
            Assert.That(line, Does.Contain("|WARNING|"));
            Assert.That(line, Does.Contain("|Legacy.Component|"));
            Assert.That(line, Does.Not.Contain("abc123"));
        }

        [Test]
        public void ExceptionsAreLoggedWithStackTraceAndInnerExceptions()
        {
            Initialize(Options());
            Exception exception;
            try
            {
                try
                {
                    throw new ArgumentException("inner problem");
                }
                catch (Exception inner)
                {
                    throw new InvalidOperationException("outer problem", inner);
                }
            }
            catch (Exception e)
            {
                exception = e;
            }

            RubberduckLog.For("x").Error(exception, "Something failed");

            var text = _memory.Logs.Single();
            StringAssert.Contains("System.InvalidOperationException: outer problem", text);
            StringAssert.Contains("System.ArgumentException: inner problem", text);
            StringAssert.Contains(nameof(ExceptionsAreLoggedWithStackTraceAndInnerExceptions), text);
        }

        [Test]
        public void MessagesExceptionsAndPropertiesAreRedacted()
        {
            Initialize(Options());

            RubberduckLog.For("x").Error(new Exception("login failed for pwd=TopSecret1"), "Connecting with password=Hunter2",
                LoggerExtensions.Props("apiToken", "tok-123", "server", "db01"));

            var text = _memory.Logs.Single();
            Assert.That(text, Does.Not.Contain("TopSecret1"));
            Assert.That(text, Does.Not.Contain("Hunter2"));
            Assert.That(text, Does.Not.Contain("tok-123"));
            StringAssert.Contains("server=db01", text);
        }

        [Test]
        public void EntriesAreWrittenToTheConfiguredFile()
        {
            Initialize(Options());

            RubberduckLog.For("File.Test").Info("written to disk");

            StringAssert.Contains("|File.Test|written to disk", FileContent());
        }

        [Test]
        public void AsyncEntriesAreWrittenAfterFlush()
        {
            Initialize(Options(async: true));
            var logger = RubberduckLog.For("Async.Test");

            for (var i = 0; i < 50; i++)
            {
                logger.Info($"async entry {i}");
            }

            var content = FileContent();
            StringAssert.Contains("async entry 0", content);
            StringAssert.Contains("async entry 49", content);
        }

        [Test]
        public void JsonFormatWritesOneJsonObjectPerLine()
        {
            var options = Options();
            options.Format = LogFormat.Json;
            RubberduckLog.InitializeCore(options, "1.2.3.4", null);

            RubberduckLog.For("Json.Test").Warning("quote \" and secret=abc");

            var line = FileContent().Trim();
            StringAssert.StartsWith("{", line);
            StringAssert.Contains("\"level\":\"WARNING\"", line);
            StringAssert.Contains("\"component\":\"Json.Test\"", line);
            StringAssert.Contains("\\\"", line);
            Assert.That(line, Does.Not.Contain("abc"));
        }

        [Test]
        public void FileIsRotatedAndArchiveCountIsLimited()
        {
            var options = Options();
            options.MaxFileSizeKB = 64;
            options.MaxArchiveFiles = 2;
            RubberduckLog.InitializeCore(options, "1.0", null);
            var logger = RubberduckLog.For("Rotation.Test");
            var payload = new string('x', 1000);

            for (var i = 0; i < 400; i++)
            {
                logger.Info($"{i:D4} {payload}");
            }
            RubberduckLog.Flush();

            var archive = Path.Combine(_directory, "archive");
            Assert.IsTrue(Directory.Exists(archive), "archive folder was not created");
            var archived = Directory.GetFiles(archive);
            Assert.That(archived.Length, Is.InRange(1, 2));
            Assert.That(new FileInfo(Path.Combine(_directory, "Rubberduck.log")).Length, Is.LessThanOrEqualTo(64 * 1024 + 2048));
        }

        [Test]
        public void LoggingNeverThrowsWhenAPropertyToStringThrows()
        {
            Initialize(Options());

            Assert.DoesNotThrow(() => RubberduckLog.For("x").Info("bad property", LoggerExtensions.Props("p", new ThrowingToString())));
            StringAssert.Contains("<ToString failed: InvalidOperationException>", _memory.Logs.Single());
        }

        [Test]
        public void LoggingNeverThrowsWhenATargetFails()
        {
            var options = Options();
            RubberduckLog.InitializeCore(options, "1.0", new ThrowingTarget());

            Assert.DoesNotThrow(() => RubberduckLog.For("x").Error(new Exception("e"), "target throws"));
            StringAssert.Contains("target throws", FileContent());
        }

        [Test]
        public void RecursiveLoggingIsDropped()
        {
            Initialize(Options());
            var logger = RubberduckLog.For("Recursion");

            Assert.DoesNotThrow(() => logger.Info("outer", LoggerExtensions.Props("p", new LoggingToString(logger))));

            Assert.AreEqual(1, _memory.Logs.Count);
            StringAssert.Contains("outer", _memory.Logs[0]);
        }

        [Test]
        public void LoggingWithoutInitializationDoesNotThrow()
        {
            RubberduckLog.Shutdown();

            Assert.DoesNotThrow(() => RubberduckLog.For("x").Critical(new Exception("x"), "no config"));
        }

        [Test]
        public void OperationScopeLogsCompletionWithDuration()
        {
            Initialize(Options());
            var logger = RubberduckLog.For("Ops");
            string correlation;

            using (var operation = logger.BeginOperation("Load"))
            {
                correlation = operation.CorrelationId;
                logger.Info("inside");
            }

            Assert.AreEqual(3, _memory.Logs.Count);
            StringAssert.Contains("Load started.", _memory.Logs[0]);
            Assert.That(_memory.Logs.All(l => l.Contains("|cid " + correlation + "|")));
            StringAssert.Contains("Load completed in", _memory.Logs[2]);
            StringAssert.Contains("durationMs=", _memory.Logs[2]);
            Assert.IsNull(CorrelationContext.Current);
        }

        [Test]
        public void OperationScopeLogsFailureAtRequestedSeverity()
        {
            Initialize(Options());
            var logger = RubberduckLog.For("Ops");

            using (var operation = logger.BeginOperation("Save"))
            {
                operation.Fail(new IOException("disk full"), LogSeverity.Critical);
            }

            var last = _memory.Logs.Last();
            StringAssert.Contains("|CRITICAL|", last);
            StringAssert.Contains("Save failed after", last);
            StringAssert.Contains("disk full", last);
        }

        [Test]
        public void OperationScopeRunMarksFailureAndRethrows()
        {
            Initialize(Options());

            Assert.Throws<InvalidOperationException>(() =>
            {
                using (var operation = RubberduckLog.For("Ops").BeginOperation("Step"))
                {
                    operation.Run(() => throw new InvalidOperationException("step broke"));
                }
            });

            StringAssert.Contains("Step failed after", _memory.Logs.Last());
        }

        [Test]
        public void CorrelationScopesNestAndRestore()
        {
            Assert.IsNull(CorrelationContext.Current);
            using (CorrelationContext.BeginScope("outer"))
            {
                using (CorrelationContext.BeginScope("inner"))
                {
                    Assert.AreEqual("inner", CorrelationContext.Current);
                }
                Assert.AreEqual("outer", CorrelationContext.Current);
            }
            Assert.IsNull(CorrelationContext.Current);
        }

        [Test]
        public async Task CorrelationFlowsAcrossAsyncCalls()
        {
            using (CorrelationContext.BeginScope("flowing"))
            {
                var seen = await Task.Run(async () =>
                {
                    await Task.Delay(1);
                    return CorrelationContext.Current;
                });
                Assert.AreEqual("flowing", seen);
            }
        }

        [Test]
        public void AsyncEntryKeepsCorrelationOfCallingThread()
        {
            Initialize(Options(async: true));

            using (CorrelationContext.BeginScope("callerscope1"))
            {
                RubberduckLog.For("x").Info("queued");
            }

            StringAssert.Contains("|cid callerscope1|", FileContent());
        }

        [Test]
        public void UnhandledExceptionsAreLoggedAsCritical()
        {
            Initialize(Options());

            GlobalExceptionMonitor.OnUnhandledException(this, new UnhandledExceptionEventArgs(new InvalidOperationException("unhandled boom"), false));

            var line = _memory.Logs.Single();
            StringAssert.Contains("|CRITICAL|", line);
            StringAssert.Contains("unhandled boom", line);
            StringAssert.Contains("isTerminating=False", line);
        }

        [Test]
        public void UnobservedTaskExceptionsAreLoggedAsErrors()
        {
            Initialize(Options());

            GlobalExceptionMonitor.OnUnobservedTaskException(this,
                new UnobservedTaskExceptionEventArgs(new AggregateException(new TimeoutException("task boom"))));

            var line = _memory.Logs.Single();
            StringAssert.Contains("|ERROR|", line);
            StringAssert.Contains("task boom", line);
        }

        [Test]
        public void MonitorInstallIsIdempotent()
        {
            GlobalExceptionMonitor.Install();
            GlobalExceptionMonitor.Install();
            Assert.IsTrue(GlobalExceptionMonitor.IsInstalled);
            GlobalExceptionMonitor.Uninstall();
            GlobalExceptionMonitor.Uninstall();
            Assert.IsFalse(GlobalExceptionMonitor.IsInstalled);
        }

        private sealed class ThrowingToString
        {
            public override string ToString() => throw new InvalidOperationException("no");
        }

        private sealed class LoggingToString
        {
            private readonly IRubberduckLogger _logger;
            public LoggingToString(IRubberduckLogger logger) => _logger = logger;

            public override string ToString()
            {
                _logger.Info("recursive entry");
                return "value";
            }
        }

        private sealed class ThrowingTarget : Target
        {
            protected override void Write(NLog.LogEventInfo logEvent) => throw new IOException("target down");
        }
    }
}
