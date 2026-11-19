using System;
using System.Security.Cryptography;
using System.Text;

namespace Rubberduck.Diagnostics
{
    /// <summary>
    /// Helpers for describing sensitive values in log messages without logging the values themselves.
    /// </summary>
    public static class LogSafe
    {
        /// <summary>
        /// Describes VBA source code by size and a short hash, never by content.
        /// Example: "VBA code (12 lines, 340 chars, sha256:1f2e3d4c)".
        /// </summary>
        public static string DescribeCode(string code)
        {
            if (code == null)
            {
                return "VBA code (null)";
            }

            var lines = code.Length == 0 ? 0 : code.Split('\n').Length;
            return $"VBA code ({lines} lines, {code.Length} chars, sha256:{ShortHash(code)})";
        }

        /// <summary>Returns a fixed mask for a secret, revealing only whether it was set.</summary>
        public static string Secret(string value) => string.IsNullOrEmpty(value) ? "<empty>" : SensitiveDataRedactor.Mask;

        /// <summary>First 8 hex chars of the SHA-256 of <paramref name="value"/>. Useful to correlate values without logging them.</summary>
        public static string ShortHash(string value)
        {
            try
            {
                using (var sha = SHA256.Create())
                {
                    var hash = sha.ComputeHash(Encoding.UTF8.GetBytes(value ?? string.Empty));
                    return BitConverter.ToString(hash, 0, 4).Replace("-", string.Empty).ToLowerInvariant();
                }
            }
            catch
            {
                return "unknown";
            }
        }
    }
}
