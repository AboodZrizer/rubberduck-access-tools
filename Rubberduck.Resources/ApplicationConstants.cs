using System;
using Path = System.IO.Path;

namespace Rubberduck.Resources
{
    public static class ApplicationConstants
    {
        public static readonly string RUBBERDUCK_FOLDER_PATH = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Rubberduck");
        /// <summary>Per-user, non-roaming Rubberduck data (logs, diagnostics, logging configuration).</summary>
        public static readonly string RUBBERDUCK_LOCAL_FOLDER_PATH = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Rubberduck");
        /// <summary>Default log folder. The effective folder is configurable; see Rubberduck.Diagnostics.RubberduckLog.LogDirectory.</summary>
        public static readonly string LOG_FOLDER_PATH = Path.Combine(RUBBERDUCK_LOCAL_FOLDER_PATH, "Logs");
        public static readonly string RUBBERDUCK_TEMP_PATH = Path.Combine(Path.GetTempPath(), "Rubberduck");
    }
}
