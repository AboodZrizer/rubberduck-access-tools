using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO.Abstractions;
using System.IO.Pipes;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using Rubberduck.Parsing.Symbols;
using Rubberduck.Parsing.VBA;

namespace Rubberduck.CodeTools
{
    /// <summary>
    /// Runs one request in a helper process of the same user, so that slow or crashing drivers and long computations never
    /// affect Office. The pipe has a random name, admits only the current user, and only the process started here is accepted.
    /// </summary>
    public sealed class WorkerClient : IDisposable
    {
        private readonly string _path;
        private Process _process;

        public WorkerClient(string path = null)
        {
            _path = path ?? new FileSystem().Path.Combine(new FileSystem().Path.GetDirectoryName(typeof(WorkerClient).Assembly.Location), "Rubberduck.Worker.exe");
        }

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool GetNamedPipeClientProcessId(IntPtr pipe, out uint processId);

        public Task<string> Run(string operation, params string[] arguments) => Task.Run(() => Execute(operation, arguments));

        private string Execute(string operation, string[] arguments)
        {
            var name = "rubberduck-" + Guid.NewGuid().ToString("N");
            var security = new PipeSecurity();
            security.AddAccessRule(new PipeAccessRule(WindowsIdentity.GetCurrent().User, PipeAccessRights.FullControl, AccessControlType.Allow));
            using (var pipe = new NamedPipeServerStream(name, PipeDirection.InOut, 1, PipeTransmissionMode.Byte, PipeOptions.Asynchronous, 0, 0, security))
            {
                _process = Process.Start(new ProcessStartInfo(_path, name) { UseShellExecute = false, CreateNoWindow = true });
                var connected = pipe.BeginWaitForConnection(null, null);
                if (!connected.AsyncWaitHandle.WaitOne(15000))
                {
                    throw new TimeoutException("The worker process did not start.");
                }
                pipe.EndWaitForConnection(connected);
                if (!GetNamedPipeClientProcessId(pipe.SafePipeHandle.DangerousGetHandle(), out var id) || id != _process.Id)
                {
                    throw new InvalidOperationException("An unexpected process connected.");
                }
                var writer = new System.IO.BinaryWriter(pipe, Encoding.UTF8);
                var reader = new System.IO.BinaryReader(pipe, Encoding.UTF8);
                writer.Write(operation);
                writer.Write(arguments.Length);
                foreach (var argument in arguments)
                {
                    writer.Write(argument);
                }
                writer.Flush();
                var success = reader.ReadBoolean();
                var reply = reader.ReadString();
                return success ? reply : throw new InvalidOperationException(reply);
            }
        }

        /// <summary>Ends the worker, which cancels a running request.</summary>
        public void Dispose()
        {
            try
            {
                if (_process != null && !_process.HasExited)
                {
                    _process.Kill();
                }
            }
            catch (InvalidOperationException) { }
            catch (System.ComponentModel.Win32Exception) { }
            _process?.Dispose();
        }
    }

    internal sealed class WorkerToolSet : ICodeToolSet
    {
        private readonly RubberduckParserState _state;

        public WorkerToolSet(RubberduckParserState state)
        {
            _state = state;
        }

        public IEnumerable<CodeTool> Tools()
        {
            yield return new CodeTool("Analysis", "Find Duplicate Code", FindDuplicates);
            yield return new CodeTool("Database", "External Database...", () => new ExternalDatabaseForm().Show());
        }

        private void FindDuplicates()
        {
            var input = new List<string>();
            foreach (var module in _state.AllUserDeclarations.OfType<ModuleDeclaration>().Select(d => d.QualifiedModuleName).Distinct())
            {
                var component = _state.ProjectsProvider.Component(module);
                using (var code = component?.CodeModule)
                {
                    if (code != null)
                    {
                        input.Add(module.ComponentName);
                        input.Add(string.Join("\r\n", ActiveModuleEditor.Read(code)));
                    }
                }
            }
            new WorkerForm("Duplicate Code").Start("duplicates", input.ToArray()).Show();
        }
    }

    /// <summary>Shows the reply of a worker request; closing the window cancels it.</summary>
    internal class WorkerForm : ToolForm
    {
        protected readonly TextBox Output = new TextBox { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Both, WordWrap = false, Dock = DockStyle.Fill, Font = new Font("Consolas", 9) };
        private WorkerClient _client;

        public WorkerForm(string title)
        {
            Text = "Rubberduck - " + title;
            Size = new Size(760, 520);
            StartPosition = FormStartPosition.CenterScreen;
            Controls.Add(Output);
        }

        public WorkerForm Start(string operation, params string[] arguments)
        {
            _client?.Dispose();
            var client = _client = new WorkerClient();
            Output.Text = "Running in the worker process. Close the window to cancel.";
            _ = Handle; // BeginInvoke needs it
            client.Run(operation, arguments).ContinueWith(task =>
            {
                client.Dispose();
                try
                {
                    BeginInvoke((Action)(() =>
                    {
                        if (client == _client)
                        {
                            Output.Text = task.IsFaulted ? task.Exception.GetBaseException().Message : task.Result;
                        }
                    }));
                }
                catch (InvalidOperationException)
                {
                    _ = task.Exception; // the window was closed
                }
            });
            return this;
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            _client?.Dispose();
            base.OnFormClosed(e);
        }
    }

    /// <summary>Reads schema and data of an external database; the connection string is neither stored nor logged.</summary>
    internal sealed class ExternalDatabaseForm : WorkerForm
    {
        public ExternalDatabaseForm() : base("External Database (read only)")
        {
            var connection = new TextBox { Dock = DockStyle.Top, UseSystemPasswordChar = true, AccessibleName = "ODBC or OLE DB connection string" };
            var sql = new TextBox { Dock = DockStyle.Top, Multiline = true, Height = 70, Text = "SELECT ", AccessibleName = "SQL" };
            var buttons = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true };
            var schema = new Button { Text = "Schema" };
            schema.Click += (s, e) => Start("schema", connection.Text);
            var run = new Button { Text = "Run" };
            run.Click += (s, e) =>
            {
                if (System.Text.RegularExpressions.Regex.IsMatch(sql.Text, @"^\s*(SELECT|WITH)\b", System.Text.RegularExpressions.RegexOptions.IgnoreCase)) Start("query", connection.Text, sql.Text, "1000");
                else Output.Text = "Only SELECT queries are run here.";
            };
            buttons.Controls.Add(schema);
            buttons.Controls.Add(run);
            Controls.Add(buttons);
            Controls.Add(sql);
            Controls.Add(new Label { Text = "SQL (always rolled back, first 1000 rows)", Dock = DockStyle.Top });
            Controls.Add(connection);
            ActiveControl = connection;
            Controls.Add(new Label { Text = "ODBC or OLE DB connection string (not stored)", Dock = DockStyle.Top });
        }
    }
}
