using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace Rubberduck.Diagnostics
{
    /// <summary>
    /// Removes sensitive data from text before it is written to logs or diagnostic reports:
    /// secrets in key/value form, authorization headers, credentials in URLs, well-known token formats,
    /// e-mail addresses, the user's profile path / user name, and blocks that look like VBA source code.
    /// </summary>
    /// <remarks>Never throws. If redaction fails, the whole text is replaced by a placeholder instead of leaking it.</remarks>
    public static class SensitiveDataRedactor
    {
        public const string Mask = "***REDACTED***";
        public const string FailurePlaceholder = "[content omitted: redaction failed]";

        private static readonly TimeSpan Timeout = TimeSpan.FromMilliseconds(250);
        private const RegexOptions Options = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled;

        private static readonly (Regex Pattern, string Replacement)[] Rules =
        {
            // key=value / key: value secrets, including connection-string style "Password=...;" and JSON/XML-ish quoting.
            (new Regex(@"(?<key>\b(?:password|passwd|pwd|pass|secret|client[_-]?secret|token|access[_-]?token|refresh[_-]?token|id[_-]?token|api[_-]?key|apikey|subscription[_-]?key|private[_-]?key|credentials?|sharedaccesskey|sig)\b[""']?\s*[:=]\s*)(?<value>""[^""]*""|'[^']*'|[^\s;,&<>""']+)",
                Options, Timeout), "${key}" + Mask),
            // Authorization headers.
            (new Regex(@"\b(?<scheme>bearer|basic|digest|negotiate|ntlm)\s+[A-Za-z0-9\-._~+/]{8,}=*", Options, Timeout), "${scheme} " + Mask),
            // user:password@host in URLs.
            (new Regex(@"\b(?<scheme>[a-z][a-z0-9+.\-]*://)[^/\s:@]+:[^/\s@]+@", Options, Timeout), "${scheme}" + Mask + "@"),
            // JSON web tokens.
            (new Regex(@"\beyJ[A-Za-z0-9_\-]{5,}\.[A-Za-z0-9_\-]{5,}\.[A-Za-z0-9_\-]{5,}", Options, Timeout), Mask),
            // Well-known token formats (GitHub, Slack, AWS access key ids, Google API keys).
            (new Regex(@"\b(?:gh[pousr]_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,}|xox[abprs]-[A-Za-z0-9\-]{10,}|AKIA[0-9A-Z]{16}|AIza[0-9A-Za-z\-_]{35})\b", RegexOptions.CultureInvariant | RegexOptions.Compiled, Timeout), Mask),
            // E-mail addresses.
            (new Regex(@"\b[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}\b", Options, Timeout), "<email>"),
        };

        // Lines that look like VBA statements. Two or more such lines in one text are treated as a source code block.
        private static readonly Regex VbaLine = new Regex(
            @"^\s*(?:Option\s+(?:Explicit|Compare|Base|Private)\b|Attribute\s+VB_\w+|#(?:If|Else|End\s+If|Const)\b|" +
            @"(?:(?:Public|Private|Friend|Global)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+\w+|" +
            @"(?:Public|Private|Global)\s+(?:Const\s+)?\w+\s+As\s+\w+|" +
            @"End\s+(?:Sub|Function|Property|If|With|Select|Type|Enum)\b|Exit\s+(?:Sub|Function|Property|Do|For)\b|" +
            @"(?:Dim|ReDim|Const|Static)\s+\w+|Set\s+\w+(?:\.\w+)*\s*=|For\s+(?:Each\s+)?\w+|Next\b|Loop\b|Do(?:\s+(?:While|Until))?\b|" +
            @"Wend\b|While\s|If\s.+\sThen\b|ElseIf\s|Else\b|Select\s+Case\b|Case\s|With\s+\S|On\s+Error\s|Resume\b|GoTo\s+\w+|" +
            @"Call\s+\w+|Debug\.(?:Print|Assert)\b|MsgBox\b|Declare\s+(?:PtrSafe\s+)?(?:Sub|Function)\b|'.*)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, Timeout);

        private static readonly object ProfileLock = new object();
        private static string[] _profileReplacements;

        /// <summary>Redacts sensitive data in <paramref name="text"/>. Returns the input unchanged when there is nothing to redact.</summary>
        public static string Redact(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return text;
            }

            try
            {
                var result = RedactVbaCode(text);
                foreach (var (pattern, replacement) in Rules)
                {
                    result = pattern.Replace(result, replacement);
                }
                return RedactUserIdentity(result);
            }
            catch
            {
                return FailurePlaceholder;
            }
        }

        /// <summary>Redacts every value of a property bag (keys that look like secrets get their whole value masked).</summary>
        public static string RedactProperty(string name, object value)
        {
            if (name != null && Regex.IsMatch(name, @"pass|pwd|secret|token|key|credential|auth|cookie|session", RegexOptions.IgnoreCase))
            {
                return Mask;
            }
            try
            {
                return Redact(Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture));
            }
            catch
            {
                return FailurePlaceholder;
            }
        }

        private static string RedactVbaCode(string text)
        {
            if (text.IndexOf('\n') < 0)
            {
                return text;
            }

            var lines = text.Replace("\r\n", "\n").Split('\n');
            var isVba = new bool[lines.Length];
            var first = -1;
            var last = -1;
            var count = 0;
            for (var i = 0; i < lines.Length; i++)
            {
                // .NET stack trace lines ("   at Foo.Bar()") are never code.
                if (lines[i].TrimStart().StartsWith("at ", StringComparison.Ordinal))
                {
                    continue;
                }
                if (VbaLine.IsMatch(lines[i]))
                {
                    isVba[i] = true;
                    count++;
                    if (first < 0)
                    {
                        first = i;
                    }
                    last = i;
                }
            }

            if (count < 2)
            {
                return text;
            }

            var builder = new StringBuilder();
            for (var i = 0; i < lines.Length; i++)
            {
                if (i == first)
                {
                    builder.Append($"[VBA source code redacted: {last - first + 1} lines]");
                    i = last;
                }
                else
                {
                    builder.Append(lines[i]);
                }

                if (i < lines.Length - 1)
                {
                    builder.Append(Environment.NewLine);
                }
            }
            return builder.ToString();
        }

        private static string RedactUserIdentity(string text)
        {
            foreach (var pair in ProfileReplacements())
            {
                var parts = pair.Split('|');
                if (parts[0].Length > 0 && text.IndexOf(parts[0], StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    text = Regex.Replace(text, Regex.Escape(parts[0]), parts[1].Replace("$", "$$"), RegexOptions.IgnoreCase, Timeout);
                }
            }
            return text;
        }

        private static IEnumerable<string> ProfileReplacements()
        {
            if (_profileReplacements != null)
            {
                return _profileReplacements;
            }

            lock (ProfileLock)
            {
                if (_profileReplacements != null)
                {
                    return _profileReplacements;
                }

                var list = new List<string>();
                try
                {
                    var profile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
                    if (!string.IsNullOrEmpty(profile))
                    {
                        list.Add(profile.TrimEnd('\\') + "|%USERPROFILE%");
                    }

                    var user = Environment.UserName;
                    if (!string.IsNullOrEmpty(user) && user.Length >= 3)
                    {
                        list.Add(@"\Users\" + user + @"\|\Users\%USERNAME%\");
                        list.Add(Environment.UserDomainName + @"\" + user + @"|%USERDOMAIN%\%USERNAME%");
                    }
                }
                catch
                {
                    // best effort
                }
                _profileReplacements = list.ToArray();
                return _profileReplacements;
            }
        }
    }
}
