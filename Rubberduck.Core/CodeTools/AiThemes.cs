using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Newtonsoft.Json.Linq;

namespace Rubberduck.CodeTools
{
    /// <summary>A theme proposed by an AI from a description; the AI chooses, Rubberduck checks and writes the file.</summary>
    public static class AiThemes
    {
        public const string System = "You design Office themes for Microsoft Access applications, following modern UI practice: one main colour, calm neutrals, " +
            "about 60% background, 30% neutrals, 10% colour, and colours with one meaning each. Text must reach a WCAG contrast of 4.5:1, parts of controls 3:1. " +
            "Answer with one JSON object and nothing else:\n" +
            "{\"name\": \"short name\", \"colors\": [12 hex colours without #, in this order: text 1, background 1, text 2, background 2, accent 1, accent 2, accent 3, accent 4, accent 5, accent 6, hyperlink, followed hyperlink], " +
            "\"headingFont\": \"...\", \"bodyFont\": \"...\", \"arabicHeadingFont\": \"...\", \"arabicBodyFont\": \"...\", \"reasons\": \"two to five short sentences in the language of the request\"}\n" +
            "Text 1 is used for text and background 1 for the background of forms; accent 1 for buttons and the header, with background 1 as text on it. " +
            "Use fonts that come with Windows (for example Segoe UI, Segoe UI Semibold, Calibri, Aptos, Tahoma, Arial, Sakkal Majalla, Traditional Arabic), because every user of the database needs them.";

        public static string Message(string description, OfficeTheme current) =>
            "Request: " + description.Trim() + "\n\nThe theme now (change it as asked, keep what fits):\n" + Json(current).ToString(Newtonsoft.Json.Formatting.None);

        public static JObject Json(OfficeTheme theme) => new JObject
        {
            ["name"] = theme.Name, ["colors"] = new JArray(theme.Colors.Select(c => c.ToString("X6"))), ["headingFont"] = theme.HeadingFont, ["bodyFont"] = theme.BodyFont,
            ["arabicHeadingFont"] = theme.HeadingScriptFont, ["arabicBodyFont"] = theme.BodyScriptFont
        };

        /// <summary>The theme of an answer; fonts that are not installed and colours that cannot be read are changed and reported in <paramref name="notes"/>.</summary>
        public static (OfficeTheme Theme, string Reasons) Parse(string answer, OfficeTheme current, Func<string, bool> installed, List<string> notes)
        {
            var start = answer.IndexOf('{');
            var end = answer.LastIndexOf('}');
            if (start < 0 || end < start) throw new InvalidOperationException("The answer has no theme. Try again, or describe it differently.");
            JObject json;
            try { json = JObject.Parse(answer.Substring(start, end - start + 1)); }
            catch (Newtonsoft.Json.JsonException) { throw new InvalidOperationException("The answer could not be read. Try again."); }
            var colours = (json["colors"] as JArray)?.Select(c => Regex.Replace((string)c ?? string.Empty, "[^0-9A-Fa-f]", "")).ToList();
            if (colours == null || colours.Count != 12 || colours.Any(c => c.Length != 6)) throw new InvalidOperationException("The answer does not have 12 colours. Try again.");
            var theme = current.Copy();
            theme.Name = Clean((string)json["name"]) ?? current.Name;
            theme.Colors = colours.Select(c => int.Parse(c, NumberStyles.HexNumber)).ToArray();
            string Font(string key, string old)
            {
                var font = Clean((string)json[key]);
                if (font == null) return old;
                if (installed(font)) return font;
                notes.Add($"'{font}' is not installed here; {old} is kept.");
                return old;
            }
            theme.HeadingFont = Font("headingFont", current.HeadingFont);
            theme.BodyFont = Font("bodyFont", current.BodyFont);
            theme.HeadingScriptFont = Font("arabicHeadingFont", current.HeadingScriptFont);
            theme.BodyScriptFont = Font("arabicBodyFont", current.BodyScriptFont);
            notes.AddRange(MakeReadable(theme));
            return (theme, Clean((string)json["reasons"]) ?? string.Empty);
        }

        private static string Clean(string text) => string.IsNullOrWhiteSpace(text) ? null : text.Trim().Substring(0, Math.Min(text.Trim().Length, 400));

        /// <summary>Makes colours darker or lighter until they reach the contrast they need; returns what was changed.</summary>
        public static IReadOnlyList<string> MakeReadable(OfficeTheme theme)
        {
            var changes = new List<string>();
            var lightBackground = DesignChecks.Contrast(theme.Colors[1], 0) > DesignChecks.Contrast(theme.Colors[1], 0xFFFFFF);
            void Fix(int slot, int against, double needed)
            {
                var old = theme.Colors[slot];
                var (h, s, l) = OfficeTheme.Hsl(old);
                while (DesignChecks.Contrast(theme.Colors[slot], theme.Colors[against]) < needed && l > 0.02 && l < 0.98)
                {
                    l += lightBackground ? -0.01 : 0.01;
                    theme.Colors[slot] = OfficeTheme.Rgb(h, s, l);
                }
                if (theme.Colors[slot] != old) changes.Add($"{OfficeTheme.Slots[slot].Title} made {(lightBackground ? "darker" : "lighter")} to be readable (#{old:X6} to #{theme.Colors[slot]:X6}).");
            }
            Fix(0, 1, 4.5);
            Fix(2, 3, 4.5);
            Fix(4, 1, 4.5);
            for (var i = 5; i < 10; i++) Fix(i, 1, 3);
            Fix(10, 1, 4.5);
            return changes;
        }
    }

    /// <summary>Asks the AI for a theme from a description.</summary>
    internal sealed class DescribeThemeForm : ToolForm
    {
        private readonly TextBox _description = new TextBox { Multiline = true, Dock = DockStyle.Fill, ScrollBars = ScrollBars.Vertical, AcceptsReturn = true, AccessibleName = "Description" };
        private readonly Label _status = new Label { Dock = DockStyle.Bottom, AutoSize = false, Height = 40, AutoEllipsis = true };
        private readonly Button _send = new Button { Text = "Ask AI" };
        private readonly AiSettings _settings;
        private readonly Action<AiSettings> _saveSettings;
        private readonly OfficeTheme _current;
        private readonly Func<string, bool> _installed;
        private WorkerClient _client;

        public OfficeTheme Theme { get; private set; }
        public string Reasons { get; private set; }
        public List<string> Notes { get; } = new List<string>();

        public DescribeThemeForm(AiSettings settings, Action<AiSettings> saveSettings, OfficeTheme current, Func<string, bool> installed, string last)
        {
            _settings = settings;
            _saveSettings = saveSettings;
            _current = current;
            _installed = installed;
            Text = "Rubberduck - Describe a Theme";
            Size = new Size(620, 400);
            ShowInTaskbar = false;
            MinimizeBox = false;
            _description.Text = last ?? string.Empty;
            var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
            var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft };
            buttons.Controls.AddRange(new Control[] { cancel, _send });
            Controls.Add(_description);
            Controls.Add(new Label { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(0, 0, 0, 6), MaximumSize = new Size(580, 0),
                Text = "Describe the look, in any language. For example: a calm theme for a medical clinic, logo colour #0E7C86, Arabic users, many older people.\r\nTo change the theme shown, write what to change: warmer, less blue, for a bank.\r\nOnly this text and the colours shown are sent, nothing of the database." });
            Controls.Add(_status);
            Controls.Add(buttons);
            CancelButton = cancel;
            ActiveControl = _description;
            _send.Click += (s, e) => Send();
            _description.KeyDown += (s, e) => { if (e.Control && e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; Send(); } };
            FormClosed += (s, e) => _client?.Dispose();
        }

        public string Description => _description.Text.Trim();

        private void Send()
        {
            if (!_send.Enabled) return;
            if (_settings.Problem != null) { _status.Text = _settings.Problem + " (AI > Settings)"; return; }
            if (Description.Length == 0) { _status.Text = "Describe the theme first."; return; }
            var message = AiThemes.Message(Description, _current);
            if (_settings.AgreedHost != _settings.Host)
            {
                if (MessageBox.Show(this, $"This text will be sent to {_settings.Host}:\r\n\r\n{message}\r\n\r\nSend, and do not ask again for this service?", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
                _settings.AgreedHost = _settings.Host;
                _saveSettings(_settings);
            }
            _send.Enabled = false;
            _description.ReadOnly = true;
            _status.Text = "Waiting for " + _settings.Host + "... Cancel stops.";
            var client = _client = new WorkerClient();
            client.Run("ai", _settings.Service == AiSettings.Claude ? "claude" : "openai", _settings.Endpoint, _settings.Model, _settings.Key, AiThemes.System, message).ContinueWith(reply =>
            {
                client.Dispose();
                try { BeginInvoke((Action)(() => Answer(reply.IsFaulted ? null : reply.Result, reply.Exception?.GetBaseException().Message))); }
                catch (InvalidOperationException) { _ = reply.Exception; } // the window was closed
            });
        }

        private void Answer(string answer, string error)
        {
            _send.Enabled = true;
            _description.ReadOnly = false;
            if (error != null) { _status.Text = error; return; }
            try
            {
                Notes.Clear();
                (Theme, Reasons) = AiThemes.Parse(answer, _current, _installed, Notes);
                DialogResult = DialogResult.OK;
            }
            catch (InvalidOperationException exception)
            {
                _status.Text = exception.Message;
            }
        }
    }
}
