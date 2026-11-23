using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace Rubberduck.Worker
{
    /// <summary>Finds equal runs of code lines; indentation, blank lines and comment lines are ignored.</summary>
    internal static class DuplicateCode
    {
        private const int MinimumLines = 8;

        private sealed class Line { public string Text; public int Number; }
        private sealed class Module { public string Name; public Line[] Lines; }
        private sealed class Place { public int Module, Line; }

        /// <param name="input">Module name and code, alternating.</param>
        public static string Find(string[] input)
        {
            var modules = new List<Module>();
            for (var i = 0; i + 1 < input.Length; i += 2)
            {
                var lines = input[i + 1].Replace("\r", string.Empty).Split('\n')
                    .Select((text, number) => new Line { Text = text.Trim(), Number = number + 1 })
                    .Where(line => line.Text.Length > 0 && line.Text[0] != '\'').ToArray();
                modules.Add(new Module { Name = input[i], Lines = lines });
            }

            var seen = new Dictionary<string, Place>(StringComparer.OrdinalIgnoreCase);
            var result = new StringBuilder();
            var count = 0;
            for (var m = 0; m < modules.Count; m++)
            {
                var lines = modules[m].Lines;
                for (var i = 0; i + MinimumLines <= lines.Length; i++)
                {
                    var key = string.Join("\n", lines.Skip(i).Take(MinimumLines).Select(line => line.Text));
                    if (!seen.TryGetValue(key, out var first))
                    {
                        seen.Add(key, new Place { Module = m, Line = i });
                        continue;
                    }
                    var other = modules[first.Module].Lines;
                    var length = MinimumLines;
                    while (i + length < lines.Length && first.Line + length < other.Length
                        && (first.Module != m || first.Line + length < i)
                        && string.Equals(lines[i + length].Text, other[first.Line + length].Text, StringComparison.OrdinalIgnoreCase))
                    {
                        length++;
                    }
                    if (first.Module == m && first.Line + MinimumLines > i)
                    {
                        continue; // overlaps itself
                    }
                    result.Append($"{modules[first.Module].Name}:{other[first.Line].Number}-{other[first.Line + length - 1].Number}\t{modules[m].Name}:{lines[i].Number}-{lines[i + length - 1].Number}\t{length} lines\r\n");
                    count++;
                    i += length - 1;
                }
            }
            return $"{count} duplicates of at least {MinimumLines} lines\r\n" + result;
        }
    }
}
