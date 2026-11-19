using Extensibility;
using Rubberduck.UI;
using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Windows.Threading;
using Castle.Windsor;
using NLog;
using Rubberduck.Common.WinAPI;
using Rubberduck.Root;
using Rubberduck.Resources;
using Rubberduck.Resources.Registration;
using Rubberduck.Runtime;
using Rubberduck.Settings;
using Rubberduck.SettingsProvider;
using Rubberduck.VBEditor.ComManagement;
using Rubberduck.VBEditor.ComManagement.TypeLibs;
using Rubberduck.VBEditor.Events;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;
using Rubberduck.VBEditor.VbeRuntime;
using System.IO.Abstractions;
using System.Security.Principal;
using Rubberduck.Diagnostics;
using Rubberduck.VersionCheck;

namespace Rubberduck
{
    /// <remarks>
    /// Special thanks to Carlos Quintero (MZ-Tools) for providing the general structure here.
    /// </remarks>
    [
        ComVisible(true),
        Guid(RubberduckGuid.ExtensionGuid),
        ProgId(RubberduckProgId.ExtensionProgId),
        ClassInterface(ClassInterfaceType.None),
        ComDefaultInterface(typeof(IDTExtensibility2)),
        EditorBrowsable(EditorBrowsableState.Never)
    ]
    // ReSharper disable once InconsistentNaming // note: underscore prefix hides class from COM API
    public class _Extension : IDTExtensibility2
    {
        private IVBE _vbe;
        private IAddIn _addin;
        private IVbeNativeApi _vbeNativeApi;
        private IBeepInterceptor _beepInterceptor;
        private IFileSystem _fileSystem;
        private bool _isInitialized;
        private bool _isBeginShutdownExecuted;

        private GeneralSettings _initialSettings;

        private IWindsorContainer _container;
        private App _app;
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();
        private static readonly IRubberduckLogger Lifecycle = RubberduckLog.For("Rubberduck.Lifecycle");

        public void OnAddInsUpdate(ref Array custom) { }

        [SuppressMessage("ReSharper", "InconsistentNaming")]
        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            EnsureLoggingInitialized();
            using (var connection = Lifecycle.BeginOperation("COM activation (OnConnection)"))
            {
                Lifecycle.Info("Add-in activated by host.", HostProperties(ConnectMode.ToString()));
                try
                {
                    _vbe = RootComWrapperFactory.GetVbeWrapper(Application);
                    _addin = RootComWrapperFactory.GetAddInWrapper(AddInInst);
                    _addin.Object = this;

                    _vbeNativeApi = new VbeNativeApiAccessor();
                    _beepInterceptor = new BeepInterceptor(_vbeNativeApi);
                    _fileSystem = new FileSystem();
                    VbeProvider.Initialize(_vbe, _vbeNativeApi, _beepInterceptor);
                    VbeNativeServices.HookEvents(_vbe);
                    Lifecycle.Debug("VBE integration: VBE wrapper created and native event hooks installed.");

                    SetAddInObject();

                    switch (ConnectMode)
                    {
                        case ext_ConnectMode.ext_cm_Startup:
                            // normal execution path - don't initialize just yet, wait for OnStartupComplete to be called by the host.
                            break;
                        case ext_ConnectMode.ext_cm_AfterStartup:
                            _isBeginShutdownExecuted = false;   //When we reconnect after having been unloaded, the variable might no longer have its initial value.
                            InitializeAddIn();
                            break;
                    }
                }
                catch (Exception e)
                {
                    connection.Fail(e, LogSeverity.Critical);
                }
            }
        }

        private static void EnsureLoggingInitialized()
        {
            if (RubberduckLog.IsInitialized)
            {
                return;
            }

            try
            {
                var version = Assembly.GetExecutingAssembly().GetName().Version.ToString();
                RubberduckLog.Initialize(LoggingOptions.Load(), version);
                GlobalExceptionMonitor.Install();
                Lifecycle.Info("Logging initialized.", LoggerExtensions.Props(
                    "logFile", RubberduckLog.LogFilePath,
                    "minimumLevel", RubberduckLog.MinimumLevel));
            }
            catch
            {
                // Rubberduck must load even if logging cannot be set up.
            }
        }

        private static System.Collections.Generic.IReadOnlyDictionary<string, object> HostProperties(string connectMode)
        {
            string host;
            try
            {
                using (var process = Process.GetCurrentProcess())
                {
                    host = process.ProcessName;
                }
            }
            catch
            {
                host = "unknown";
            }

            bool elevated;
            try
            {
                using (var identity = WindowsIdentity.GetCurrent())
                {
                    elevated = new WindowsPrincipal(identity).IsInRole(WindowsBuiltInRole.Administrator);
                }
            }
            catch
            {
                elevated = false;
            }

            return LoggerExtensions.Props(
                "connectMode", connectMode,
                "host", host,
                "processBitness", Environment.Is64BitProcess ? "x64" : "x86",
                "clr", Environment.Version,
                "elevated", elevated);
        }

        [Conditional("DEBUG")]
        private void SetAddInObject()
        {
            // FOR DEBUGGING/DEVELOPMENT PURPOSES, ALLOW ACCESS TO SOME VBETypeLibsAPI FEATURES FROM VBA
            _addin.Object = new VBETypeLibsAPI_Object(_vbe);
        }

        private Assembly LoadFromSameFolder(object sender, ResolveEventArgs args)
        {
            var folderPath = _fileSystem.Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location) ?? string.Empty;
            var assemblyPath = _fileSystem.Path.Combine(folderPath, new AssemblyName(args.Name).Name + ".dll");
            if (!_fileSystem.File.Exists(assemblyPath))
            {
                return null;
            }

            var assembly = Assembly.LoadFile(assemblyPath);
            return assembly;
        }

        public void OnStartupComplete(ref Array custom)
        {
            Lifecycle.Debug("Host startup complete (OnStartupComplete).");
            InitializeAddIn();
        }

        public void OnBeginShutdown(ref Array custom)
        {
            Lifecycle.Info("Host is shutting down (OnBeginShutdown).");
            _isBeginShutdownExecuted = true;
            ShutdownAddIn();
        }

        // ReSharper disable InconsistentNaming
        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            Lifecycle.Info("Add-in disconnected by host (OnDisconnection).", LoggerExtensions.Props("removeMode", RemoveMode));
            switch (RemoveMode)
            {
                case ext_DisconnectMode.ext_dm_UserClosed:
                    ShutdownAddIn();
                    break;

                case ext_DisconnectMode.ext_dm_HostShutdown:
                    if (_isBeginShutdownExecuted)
                    {
                        // this is the normal case: nothing to do here, we already ran ShutdownAddIn.
                    }
                    else
                    {
                        // some hosts do not call OnBeginShutdown: this mitigates it.
                        ShutdownAddIn();
                    }
                    break;
            }
            RubberduckLog.Flush();
        }

        private void InitializeAddIn()
        {
            if (_isInitialized)
            {
                // The add-in is already initialized. See:
                // The strange case of the add-in initialized twice
                // http://msmvps.com/blogs/carlosq/archive/2013/02/14/the-strange-case-of-the-add-in-initialized-twice.aspx
                Lifecycle.Debug("Initialization skipped: the add-in is already initialized.");
                return;
            }

            using (var initialization = Lifecycle.BeginOperation("Add-in initialization"))
            {
                InitializeAddIn(initialization);
            }
            RubberduckLog.Flush();
        }

        private void InitializeAddIn(OperationScope initialization)
        {
            Splash2021 splash = null;
            try
            {

                var pathProvider = PersistencePathProvider.Instance;
                var configLoader = new XmlPersistenceService<GeneralSettings>(pathProvider, _fileSystem);
                var configProvider = new GeneralConfigProvider(configLoader);

                _initialSettings = configProvider.Read();
                if (_initialSettings != null)
                {
                    Lifecycle.Debug("General settings loaded.");
                    try
                    {
                        var cultureInfo = CultureInfo.GetCultureInfo(_initialSettings.Language.Code);
                        Dispatcher.CurrentDispatcher.Thread.CurrentUICulture = cultureInfo;
                    }
                    catch (CultureNotFoundException exception)
                    {
                        Lifecycle.Warning(exception, "Configured UI culture not found; using the default culture.");
                    }

                    try
                    {
                        if (_initialSettings.SetDpiUnaware)
                        {
                            SHCore.SetProcessDpiAwareness(PROCESS_DPI_AWARENESS.Process_DPI_Unaware);
                        }
                    }
                    catch (Exception exception)
                    {
                        Lifecycle.Warning(exception, "Could not set DPI awareness.");
                        Debug.Assert(false, "Could not set DPI awareness.");
                    }
                }
                else
                {
                    Lifecycle.Warning("General settings could not be read; continuing with defaults.");
                    Debug.Assert(false, "Settings could not be initialized.");
                }

                if (_initialSettings?.CanShowSplash ?? false)
                {
                    splash = new Splash2021(string.Format(RubberduckUI.Rubberduck_AboutBuild, Assembly.GetExecutingAssembly().GetName().Version.ToString(3)));
                    splash.Show();
                    splash.Refresh();
                }

                Startup();
            }
            catch (Win32Exception exception)
            {
                initialization.Fail(exception);
                System.Windows.Forms.MessageBox.Show(Resources.RubberduckUI.RubberduckReloadFailure_Message,
                    RubberduckUI.RubberduckReloadFailure_Title,
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
            catch (Exception exception)
            {
                initialization.Fail(exception, LogSeverity.Critical);
                // TODO Use Rubberduck Interaction instead and provide exception stack trace as
                // an optional "more info" collapsible section to eliminate the conditional.
                MessageBox.Show(
#if DEBUG
                    exception.ToString(),
#else
                    exception.Message.ToString(),
#endif
                    RubberduckUI.RubberduckLoadFailure, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                splash?.Dispose();
            }
        }

        private void Startup()
        {
            try
            {
                var currentDomain = AppDomain.CurrentDomain;
                // Unhandled exceptions (AppDomain, tasks, UI dispatcher) are logged by the diagnostics system.
                GlobalExceptionMonitor.Install(Dispatcher.CurrentDispatcher);
                currentDomain.AssemblyResolve += LoadFromSameFolder;

                using (var step = Lifecycle.BeginOperation("IoC container setup", LogSeverity.Debug))
                {
                    step.Run(() => _container = new WindsorContainer().Install(new RubberduckIoCInstaller(_vbe, _addin, _initialSettings, _vbeNativeApi, _beepInterceptor)));
                }

                using (var step = Lifecycle.BeginOperation("Component startup (App.Startup)", LogSeverity.Debug))
                {
                    step.Run(() =>
                    {
                        _app = _container.Resolve<App>();
                        _app.Startup();
                    });
                }

                _isInitialized = true;
            }
            catch (Exception e)
            {
                // Logged (with the full exception chain) by the enclosing "Add-in initialization" operation.
                throw new Exception("Rubberduck's startup sequence threw an unexpected exception. Please check the Rubberduck logs for more information and report an issue if necessary", e);
            }
        }

        private void ShutdownAddIn()
        {
            using (var shutdown = Lifecycle.BeginOperation("Add-in shutdown"))
            {
                ShutdownAddIn(shutdown);
            }
            GlobalExceptionMonitor.Uninstall();
            RubberduckLog.Flush();
        }

        private void ShutdownAddIn(OperationScope shutdown)
        {
            var currentDomain = AppDomain.CurrentDomain;
            try
            {
                _logger.Info("Rubberduck is shutting down.");
                _logger.Trace("Unhooking VBENativeServices events...");
                VbeNativeServices.UnhookEvents();
                VbeProvider.Terminate();

                _logger.Trace("Releasing dockable hosts...");

                using (var windows = _vbe.Windows)
                {
                    windows.ReleaseDockableHosts();   
                }

                if (_app != null)
                {
                    _logger.Trace("Initiating App.Shutdown...");
                    _app.Shutdown();
                    _app = null;
                }

                if (_container != null)
                {
                    _logger.Trace("Disposing IoC container...");
                    _container.Dispose();
                    _container = null;
                }
            }
            catch (Exception e)
            {
                shutdown.Fail(e);
                _logger.Warn("Exception is swallowed.");
                //throw; // <<~ uncomment to crash the process
            }
            finally
            {
                try
                {
                    _logger.Trace("Disposing COM safe...");
                    ComSafeManager.DisposeAndResetComSafe();
                    _addin = null;
                    _vbe = null;

                    _isInitialized = false;
                    _logger.Info("No exceptions were thrown.");
                }
                catch (Exception e)
                {
                    shutdown.Fail(e);
                    _logger.Warn("Exception disposing the ComSafe has been swallowed.");
                    //throw; // <<~ uncomment to crash the process
                }
                finally
                {
                    _logger.Trace("Unregistering AppDomain handlers....");  
                    currentDomain.AssemblyResolve -= LoadFromSameFolder;
                    _logger.Trace( "Done. Main Shutdown completed. Toolwindows follow. Quack!");
                    _isInitialized = false;
                }
            }
        }
    }
}
