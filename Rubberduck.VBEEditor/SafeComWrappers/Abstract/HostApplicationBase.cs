using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace Rubberduck.VBEditor.SafeComWrappers.Abstract
{
    [ComVisible(false)]
    public abstract class HostApplicationBase<TApplication> : SafeComWrapper<TApplication>, IHostApplication
        where TApplication : class
    {
        protected readonly IVBE Vbe;

        protected HostApplicationBase(IVBE vbe, string applicationName, bool useComReflection = false)
            : base(useComReflection
                ? ApplicationFromComReflection(applicationName)
                : ApplicationFromVbe(vbe, applicationName))
        {
            Vbe = vbe;
            ApplicationName = applicationName;
        }

        private static TApplication ApplicationFromComReflection(string applicationName)
        {
            TApplication application;
            try
            {
                // GetActiveObject returns the instance registered first, which may be another Access than this one.
                application = OwnApplication.Find(applicationName) as TApplication ?? (TApplication) Marshal.GetActiveObject($"{applicationName}.Application");
            }
            catch (COMException exception)
            {
                _logger.Error(exception, $"Unexpected COM exception while acquiring the host application object for application {applicationName} via COM reflection.");
                application = null; 
            }
            catch (InvalidCastException exception)
            {
                //TODO: Find out why this ever happens.
                _logger.Error(exception, $"Unable to cast the host application object for application {applicationName} acquired via COM reflection to its PIA type.");
                application = null; 
            }
            catch (Exception exception)
            {
                //note: We catch all exceptions because we currently really do not need application object and there can be exceptions for unexpected system setups.
                _logger.Error(exception, $"Unexpected exception while acquiring the host application object for application {applicationName} from a document module.");
                application = null; 
            }

            return application;
        }

        private static TApplication ApplicationFromVbe(IVBE vbe, string applicationName)
        {
            TApplication application;
            try
            {
                using (var appProperty = ApplicationPropertyFromDocumentModule(vbe))
                {
                    if (appProperty != null)
                    {
                        application = (TApplication) appProperty.Object;
                    }
                    else
                    {
                        application = ApplicationFromComReflection(applicationName);
                    }
                }

            }
            catch (COMException exception)
            {
                _logger.Error(exception, $"Unexpected COM exception while acquiring the host application object for application {applicationName} from a document module.");
                application = null;
            }
            catch (InvalidCastException exception)
            {
                _logger.Error(exception, $"Unable to cast the host application object for application {applicationName} acquiered from a document module to its PIA type.");
                application = null;
            }
            catch (Exception exception)
            {
                //note: We catch all exceptions because we currently really do not need application object and there can be exceptions for unexpected system setups.
                _logger.Error(exception, $"Unexpected exception while acquiring the host application object for application {applicationName} from a document module.");
                application = null;
            }
            return application;
        }

        private static IProperty ApplicationPropertyFromDocumentModule(IVBE vbe)
        {
            using (var projects = vbe.VBProjects)
            {
                foreach (var project in projects)
                using (project)
                {
                    if (project.Protection == ProjectProtection.Locked)
                    {
                        continue;
                    }

                    using (var components = project.VBComponents)
                    {
                        foreach (var component in components)
                        using (component)
                        {
                            if (component.Type != ComponentType.Document)
                            {
                                continue;
                            }

                            using (var properties = component.Properties)
                            {
                                if (properties.Count <= 1)
                                {
                                    continue;
                                }

                                foreach (var property in properties)
                                using(property)
                                {
                                    if (property.Name == "Application")
                                    {
                                        return property;
                                    }
                                }
                            }
                        }
                    }
                }
                return null;
            }
        }

        protected TApplication Application => Target;

        public string ApplicationName { get; }

        private const string ComponentName = "VBIDE.VBComponent";

        public virtual IEnumerable<HostDocument> GetDocuments()
        {
            var result = new List<HostDocument>();

            foreach (var document in DocumentComponents())
            {
                var moduleName = new QualifiedModuleName(document);
                var name = GetName(document);
                
                result.Add(new HostDocument(moduleName, name, ComponentName, DocumentState.DesignView, null));
            }
            return result;
        }

        public virtual HostDocument GetDocument(QualifiedModuleName moduleName)
        {
            using (var projects = Vbe.VBProjects)
            {
                foreach (var project in projects)
                using(project)
                {
                    if (moduleName.ProjectName != project.Name || moduleName.ProjectId != project.HelpFile)
                    {
                        continue;
                    }

                    using (var components = project.VBComponents)
                    using (var component = components[moduleName.ComponentName])
                    {
                        var name = GetName(component);
                        return new HostDocument(moduleName, name, ComponentName, DocumentState.DesignView, null);
                    }
                }
            }

            return null;
        }

        public virtual bool CanOpenDocumentDesigner(QualifiedModuleName moduleName)
        {
            return false;
        }

        public virtual bool TryOpenDocumentDesigner(QualifiedModuleName moduleName)
        {
            return false;
        }

        public virtual IEnumerable<HostAutoMacro> AutoMacroIdentifiers => new HostAutoMacro [] { };

        private static string GetName(IVBComponent component)
        {
            var name = string.Empty;
            try
            {
                using (var properties = component.Properties)
                using (var nameProperty = properties["Name"])
                {
                    name = nameProperty?.Value.ToString() ?? string.Empty;
                }
            }
            catch (Exception ex)
            {
                _logger.Trace(ex, "Handled an expection with accessing VBComponent.Properties.");
            }

            if (string.IsNullOrWhiteSpace(name))
            {
                name = component.Name;
            }

            return name;
        }

        protected IEnumerable<IVBComponent> DocumentComponents()
        {
            using (var projects = Vbe.VBProjects)
            {
                foreach (var project in projects)
                using (project)
                using (var components = project.VBComponents)
                {
                    foreach (var component in components)
                    using (component)
                    {
                        if (component.Type == ComponentType.Document)
                        {
                            yield return component;
                        }
                    }
                }
            }
        }

        public override bool Equals(ISafeComWrapper<TApplication> other)
        {
            return IsEqualIfNull(other) || (other != null && ReferenceEquals(other.Target, Target));
        }

        public override int GetHashCode()
        {
            return IsWrappingNullReference ? 0 : HashCode.Compute(Target);
        }

        protected override void Dispose(bool disposing) => base.Dispose(disposing);

        ~HostApplicationBase()
        {
            Dispose(false);
        }
    }
    /// <summary>The application object of this process, found through its main window.</summary>
    internal static class OwnApplication
    {
        private static readonly Dictionary<string, string> MainWindowClasses = new Dictionary<string, string> { ["Access"] = "OMain" };
        private delegate bool EnumWindowsProc(IntPtr window, IntPtr parameter);
        [DllImport("user32.dll")] private static extern bool EnumWindows(EnumWindowsProc callback, IntPtr parameter);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out int process);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr window, System.Text.StringBuilder name, int length);
        [DllImport("oleacc.dll")] private static extern int AccessibleObjectFromWindow(IntPtr window, uint id, ref Guid iid, [MarshalAs(UnmanagedType.IDispatch)] out object result);

        /// <returns>null when the main window of the application is not known or not found.</returns>
        public static object Find(string applicationName)
        {
            if (!MainWindowClasses.TryGetValue(applicationName, out var windowClass)) return null;
            var own = System.Diagnostics.Process.GetCurrentProcess().Id;
            var main = IntPtr.Zero;
            EnumWindows((window, parameter) =>
            {
                GetWindowThreadProcessId(window, out var process);
                if (process != own) return true;
                var name = new System.Text.StringBuilder(32);
                GetClassName(window, name, name.Capacity);
                if (name.ToString() != windowClass) return true;
                main = window;
                return false;
            }, IntPtr.Zero);
            if (main == IntPtr.Zero) return null;
            var dispatch = new Guid("00020400-0000-0000-C000-000000000046");
            const uint nativeObjectModel = 0xFFFFFFF0;
            return AccessibleObjectFromWindow(main, nativeObjectModel, ref dispatch, out var result) == 0 ? result : null;
        }
    }
}
