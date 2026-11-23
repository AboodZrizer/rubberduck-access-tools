using System;
using System.Collections.Generic;
using System.IO.Abstractions;
using System.Linq;
using System.Windows.Forms;
using NLog;
using Rubberduck.Resources;
using Rubberduck.UI.Progress;
using Rubberduck.UnitTesting;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;

namespace Rubberduck.CodeTools
{
    /// <summary>Shows progress with Cancel during unit test runs, and keeps the results for reports and the execution log.</summary>
    internal sealed class TestRunMonitor : ICodeToolSet, IDisposable
    {
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();
        private readonly ITestEngine _engine;
        private readonly IVBE _vbe;
        private readonly IFileSystem _files;
        private TestReport _report = new TestReport();
        private ProgressForm _form;
        private int _total;

        public TestRunMonitor(ITestEngine engine, IVBE vbe, IFileSystem files)
        {
            _engine = engine;
            _vbe = vbe;
            _files = files;
            _engine.TestRunStarted += OnRunStarted;
            _engine.TestStarted += OnTestStarted;
            _engine.TestCompleted += OnTestCompleted;
            _engine.TestRunCompleted += OnRunCompleted;
        }

        private string LogPath => _files.Path.Combine(ApplicationConstants.RUBBERDUCK_LOCAL_FOLDER_PATH, "TestRuns", "test-runs.tsv");

        private void OnRunStarted(object sender, TestRunStartedEventArgs e)
        {
            CloseForm();
            _report = new TestReport();
            _total = e.Tests.Count;
            if (!_engine.CanRun || _total < 2)
            {
                return;
            }
            _form = new ProgressForm("Rubberduck - Running Tests");
            _form.CancelRequested += (s, args) => _engine.RequestCancellation();
            using (var main = _vbe.MainWindow)
            {
                _form.CenterOver(new IntPtr(main.HWnd));
                _form.Show(new HandleWindow(new IntPtr(main.HWnd)));
            }
            _form.SetProgress(0, _total, string.Empty);
        }

        private void OnTestStarted(object sender, TestStartedEventArgs e) => _form?.SetProgress(_report.Entries.Count, _total, e.Test.Declaration.IdentifierName);

        private void OnTestCompleted(object sender, TestCompletedEventArgs e)
        {
            _report.Entries.Add(new TestReport.Entry
            {
                Module = e.Test.Declaration.ComponentName, Test = e.Test.Declaration.IdentifierName, Outcome = e.Result.Outcome.ToString(),
                Message = e.Result.Output, Milliseconds = e.Result.Duration
            });
            _form?.SetProgress(_report.Entries.Count, _total, e.Test.Declaration.IdentifierName);
        }

        private void OnRunCompleted(object sender, TestRunCompletedEventArgs e)
        {
            CloseForm();
            try
            {
                _files.Directory.CreateDirectory(_files.Path.GetDirectoryName(LogPath));
                _files.File.AppendAllText(LogPath, string.Concat(_report.LogLines().Select(line => line + "\r\n")));
            }
            catch (Exception exception) when (exception is System.IO.IOException || exception is UnauthorizedAccessException)
            {
                Logger.Warn(exception, "The test execution log could not be written.");
            }
        }

        private void CloseForm()
        {
            _form?.Close();
            _form?.Dispose();
            _form = null;
        }

        public IEnumerable<CodeTool> Tools()
        {
            yield return new CodeTool("Unit Testing", "Run All Tests", () => _engine.Run(_engine.Tests));
            yield return new CodeTool("Unit Testing", "Save Report of Last Run (JUnit)...", () => Save("xml", _report.JUnit()));
            yield return new CodeTool("Unit Testing", "Save Report of Last Run (HTML)...", () => Save("html", _report.Html()));
            yield return new CodeTool("Unit Testing", "Show Execution Log", () => new TextForm("Test Execution Log", _files.File.Exists(LogPath) ? _files.File.ReadAllText(LogPath) : string.Empty, "tsv").Show());
        }

        private void Save(string extension, string text)
        {
            using (var dialog = new SaveFileDialog { Filter = $"*.{extension}|*.{extension}", FileName = "test-report" })
            {
                if (dialog.ShowDialog() == DialogResult.OK)
                {
                    _files.File.WriteAllText(dialog.FileName, text);
                }
            }
        }

        public void Dispose()
        {
            _engine.TestRunStarted -= OnRunStarted;
            _engine.TestStarted -= OnTestStarted;
            _engine.TestCompleted -= OnTestCompleted;
            _engine.TestRunCompleted -= OnRunCompleted;
            CloseForm();
        }

        private sealed class HandleWindow : IWin32Window
        {
            public HandleWindow(IntPtr handle) { Handle = handle; }
            public IntPtr Handle { get; }
        }
    }
}
