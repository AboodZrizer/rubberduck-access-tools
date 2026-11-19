using System;
using System.IO.Abstractions;
using System.Linq;
using Rubberduck.Diagnostics.Internal;

namespace Rubberduck.Diagnostics
{
    /// <summary>Age-based cleanup of log files. Size/count limits are enforced by the file target itself.</summary>
    public static class LogRetention
    {
        private static readonly string[] LogExtensions = { ".log", ".txt", ".json", ".zip" };

        /// <summary>
        /// Deletes log files (*.log, *.txt, *.json, *.zip) older than <paramref name="retentionDays"/> in
        /// <paramref name="logDirectory"/> and its "archive" subfolder. Other files are never touched.
        /// Returns the number of deleted files. Never throws.
        /// </summary>
        public static int Apply(string logDirectory, int retentionDays, DateTime? nowUtc = null, IFileSystem fileSystem = null)
        {
            if (retentionDays <= 0 || string.IsNullOrWhiteSpace(logDirectory))
            {
                return 0;
            }

            var fs = fileSystem ?? DiagnosticsFileSystem.Current;
            var cutoff = (nowUtc ?? DateTime.UtcNow).AddDays(-retentionDays);
            var deleted = 0;
            foreach (var folder in new[] { logDirectory, fs.Path.Combine(logDirectory, "archive") })
            {
                try
                {
                    if (!fs.Directory.Exists(folder))
                    {
                        continue;
                    }

                    var candidates = fs.DirectoryInfo.FromDirectoryName(folder).EnumerateFiles()
                        .Where(f => LogExtensions.Contains(f.Extension, StringComparer.OrdinalIgnoreCase))
                        .Where(f => f.LastWriteTimeUtc < cutoff)
                        .ToList();
                    foreach (var file in candidates)
                    {
                        try
                        {
                            file.Delete();
                            deleted++;
                        }
                        catch
                        {
                            // file in use or no permission: try again next time
                        }
                    }
                }
                catch
                {
                    // folder not accessible
                }
            }
            return deleted;
        }
    }
}
