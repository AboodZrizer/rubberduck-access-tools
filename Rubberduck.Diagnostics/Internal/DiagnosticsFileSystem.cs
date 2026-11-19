using System.IO.Abstractions;

namespace Rubberduck.Diagnostics.Internal
{
    /// <summary>
    /// File system used by the diagnostics infrastructure. Static because logging is set up before the IoC container
    /// exists; replaceable for tests.
    /// </summary>
    internal static class DiagnosticsFileSystem
    {
        private static IFileSystem _current = new FileSystem();

        public static IFileSystem Current
        {
            get => _current;
            set => _current = value ?? new FileSystem();
        }
    }
}
