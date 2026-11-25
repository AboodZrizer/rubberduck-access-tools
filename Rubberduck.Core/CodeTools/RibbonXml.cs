using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace Rubberduck.CodeTools
{
    /// <summary>The XML of a custom ribbon. Everything the designer does not know is kept as it is.</summary>
    public static class RibbonXml
    {
        public static readonly XNamespace Current = "http://schemas.microsoft.com/office/2009/07/customui";
        public static readonly XNamespace Old = "http://schemas.microsoft.com/office/2006/01/customui";

        private static readonly string[] Controls = { "button", "toggleButton", "checkBox", "editBox", "dropDown", "menu", "box", "buttonGroup", "labelControl", "separator", "control", "comboBox", "gallery", "splitButton", "dynamicMenu" };
        private static readonly Dictionary<string, string[]> Children = new Dictionary<string, string[]>
        {
            ["tabs"] = new[] { "tab" }, ["tab"] = new[] { "group" }, ["group"] = Controls.Concat(new[] { "dialogBoxLauncher" }).ToArray(),
            ["menu"] = new[] { "button", "toggleButton", "checkBox", "menu", "menuSeparator", "control", "splitButton", "gallery", "dynamicMenu" }, ["box"] = Controls.Except(new[] { "separator" }).ToArray(),
            ["buttonGroup"] = new[] { "button", "toggleButton", "menu", "control", "splitButton", "gallery", "dynamicMenu" }, ["dropDown"] = new[] { "item", "button" }, ["comboBox"] = new[] { "item" }, ["gallery"] = new[] { "item", "button" },
            ["splitButton"] = new[] { "button", "toggleButton", "menu" }, ["dialogBoxLauncher"] = new[] { "button" }
        };

        /// <summary>What the designer offers to add.</summary>
        public static readonly IReadOnlyList<(string Element, string Title)> Addable = new[]
        {
            ("tab", "Tab"), ("group", "Group"), ("button", "Button"), ("toggleButton", "Toggle button"), ("checkBox", "Check box"), ("editBox", "Edit box"), ("dropDown", "Drop-down"), ("item", "Item of the drop-down"),
            ("menu", "Menu"), ("labelControl", "Label"), ("separator", "Separator"), ("menuSeparator", "Menu separator"), ("box", "Box"), ("buttonGroup", "Button group"), ("control", "Command of Access")
        };

        public static string Title(string element) => Addable.FirstOrDefault(a => a.Element == element).Title ?? element;
        public static bool Allows(string parent, string child) => Children.TryGetValue(parent, out var list) && list.Contains(child);

        public static string New(string label) =>
            $"<customUI xmlns=\"{Current}\">\r\n  <ribbon startFromScratch=\"false\">\r\n    <tabs>\r\n      <tab id=\"tab1\" label=\"{new XText(label)}\">\r\n        <group id=\"group1\" label=\"Group\">\r\n          <button id=\"button1\" label=\"Button\" imageMso=\"HappyFace\" size=\"large\" />\r\n        </group>\r\n      </tab>\r\n    </tabs>\r\n  </ribbon>\r\n</customUI>";

        /// <summary>Throws InvalidOperationException with the place when the text is not a ribbon.</summary>
        public static XDocument Parse(string text)
        {
            XDocument document;
            try
            {
                using (var reader = XmlReader.Create(new System.IO.StringReader(text ?? string.Empty), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
                {
                    document = XDocument.Load(reader, LoadOptions.None);
                }
            }
            catch (XmlException exception)
            {
                throw new InvalidOperationException($"The XML is not valid (line {exception.LineNumber}, column {exception.LinePosition}): {exception.Message}");
            }
            if (document.Root.Name.LocalName != "customUI" || document.Root.Name.Namespace != Current && document.Root.Name.Namespace != Old) throw new InvalidOperationException($"The XML must start with <customUI xmlns=\"{Current}\">.");
            return document;
        }

        public static string Text(XDocument document) => document.Root.ToString().Replace("\r\n", "\n").Replace("\n", "\r\n");

        /// <summary>The list of tabs; made when it is missing.</summary>
        public static XElement Tabs(XDocument document)
        {
            var ns = document.Root.Name.Namespace;
            var ribbon = document.Root.Element(ns + "ribbon");
            if (ribbon == null)
            {
                ribbon = new XElement(ns + "ribbon");
                var commands = document.Root.Element(ns + "commands");
                if (commands != null) commands.AddAfterSelf(ribbon);
                else document.Root.AddFirst(ribbon);
            }
            var tabs = ribbon.Element(ns + "tabs");
            if (tabs == null)
            {
                tabs = new XElement(ns + "tabs");
                var contextual = ribbon.Element(ns + "contextualTabs");
                if (contextual != null) contextual.AddBeforeSelf(tabs);
                else ribbon.Add(tabs);
            }
            return tabs;
        }

        public static XElement Add(XElement parent, string name)
        {
            var element = new XElement(parent.Name.Namespace + name);
            if (name == "control") element.SetAttributeValue("idMso", "Copy");
            else
            {
                var ids = new HashSet<string>(parent.Document.Descendants().Select(e => (string)e.Attribute("id")).Where(id => id != null), StringComparer.OrdinalIgnoreCase);
                var number = 1;
                while (ids.Contains(name + number)) number++;
                element.SetAttributeValue("id", name + number);
                if (!Regex.IsMatch(name, "^(?:separator|menuSeparator|box|buttonGroup)$")) element.SetAttributeValue("label", Title(name));
            }
            parent.Add(element);
            return element;
        }

        /// <summary>The attributes shown for an element.</summary>
        public static IReadOnlyList<string> Attributes(XElement element)
        {
            switch (element.Name.LocalName)
            {
                case "tab": return new[] { "id", "idMso", "label", "keytip", "insertBeforeMso", "insertAfterMso", "visible" };
                case "group": return new[] { "id", "idMso", "label", "imageMso", "insertBeforeMso", "insertAfterMso", "visible" };
                case "button": return Images(new[] { "id", "label", "onAction" }, element.Parent?.Name.LocalName == "group");
                case "toggleButton": return Images(new[] { "id", "label", "onAction", "getPressed" }, element.Parent?.Name.LocalName == "group");
                case "checkBox": return new[] { "id", "label", "onAction", "getPressed", "screentip", "supertip", "keytip", "enabled", "visible" };
                case "editBox": return new[] { "id", "label", "onChange", "getText", "sizeString", "maxLength", "imageMso", "screentip", "supertip", "enabled", "visible" };
                case "comboBox": return new[] { "id", "label", "onChange", "getText", "sizeString", "screentip", "enabled", "visible" };
                case "dropDown": case "gallery": return new[] { "id", "label", "onAction", "sizeString", "imageMso", "screentip", "enabled", "visible" };
                case "item": return new[] { "id", "label", "imageMso", "screentip" };
                case "menu": return Images(new[] { "id", "label" }, element.Parent?.Name.LocalName == "group");
                case "control": return new[] { "idMso", "label", "size", "visible" };
                case "labelControl": return new[] { "id", "label", "getLabel", "visible" };
                case "menuSeparator": return new[] { "id", "title" };
                default: return new[] { "id", "visible" };
            }
        }

        private static string[] Images(string[] first, bool size) => first.Concat(new[] { "imageMso", "image" }).Concat(size ? new[] { "size" } : new string[0]).Concat(new[] { "screentip", "supertip", "keytip", "enabled", "visible" }).ToArray();

        public static string[] Choices(string attribute) =>
            attribute == "size" ? new[] { "", "normal", "large" } : attribute == "enabled" || attribute == "visible" ? new[] { "", "true", "false" } : null;

        /// <summary>The parameters VBA needs for a callback; null for attributes that are none.</summary>
        public static string Parameters(string element, string attribute)
        {
            switch (attribute)
            {
                case "onLoad": return "ribbon As Object";
                case "loadImage": return "imageId As String, ByRef image";
                case "onChange": return "control As Object, text As String";
                case "onAction":
                    if (element == "command") return "control As Object, ByRef cancelDefault";
                    if (element == "toggleButton" || element == "checkBox") return "control As Object, pressed As Boolean";
                    if (element == "dropDown" || element == "gallery") return "control As Object, selectedId As String, selectedIndex As Integer";
                    return "control As Object";
                case "onShow": case "onHide": return "contextObject As Object";
                default:
                    if (Regex.IsMatch(attribute, "^getItem(?!Count|Height|Width)")) return "control As Object, index As Integer, ByRef returnedVal";
                    return Regex.IsMatch(attribute, "^get[A-Z]") ? "control As Object, ByRef returnedVal" : null;
            }
        }

        public static IEnumerable<(XElement Element, XAttribute Attribute, string Parameters)> Callbacks(XDocument document) =>
            document.Descendants().SelectMany(e => e.Attributes().Where(a => !a.IsNamespaceDeclaration).Select(a => (e, a, Parameters(e.Name.LocalName, a.Name.LocalName))))
                .Where(c => c.Item3 != null && c.Item2.Value.Length > 0 && !c.Item2.Value.StartsWith("="));

        public static IReadOnlyList<string> Problems(XDocument document, IReadOnlyList<LinkTarget> targets, Func<string, bool> isImage = null)
        {
            var problems = new List<string>();
            var ids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var element in document.Descendants().Where(e => e != document.Root))
            {
                var name = element.Name.LocalName;
                var title = $"{Title(name)} '{(string)element.Attribute("label") ?? (string)element.Attribute("id") ?? (string)element.Attribute("idMso")}'";
                var id = (string)element.Attribute("id");
                if (id != null && !Regex.IsMatch(id, @"^[A-Za-z_][\w.-]*$")) problems.Add($"{title}: the id '{id}' must be a name of letters, digits and underscores.");
                else if (id != null && !ids.Add(id)) problems.Add($"{title}: the id '{id}' is used twice.");
                var own = new[] { "id", "idMso", "idQ" }.Count(a => element.Attribute(a) != null);
                if (own > 1) problems.Add($"{title}: use only one of id and idMso.");
                if (own == 0 && Regex.IsMatch(name, "^(?:tab|group|button|toggleButton|checkBox|editBox|dropDown|comboBox|menu|control|labelControl|gallery)$")) problems.Add($"{title}: it needs an id.");
                foreach (var pair in new[] { ("image", "imageMso"), ("label", "getLabel"), ("visible", "getVisible"), ("enabled", "getEnabled"), ("insertBeforeMso", "insertAfterMso"), ("screentip", "getScreentip"), ("supertip", "getSupertip"), ("size", "getSize") })
                {
                    if (element.Attribute(pair.Item1) != null && element.Attribute(pair.Item2) != null) problems.Add($"{title}: use only one of {pair.Item1} and {pair.Item2}.");
                }
                if (element.Parent != null && Children.ContainsKey(element.Parent.Name.LocalName) && element.Name.Namespace == document.Root.Name.Namespace && !Allows(element.Parent.Name.LocalName, name)) problems.Add($"{title} cannot be in a {Title(element.Parent.Name.LocalName).ToLowerInvariant()}.");
                var size = (string)element.Attribute("size");
                if (size != null && size != "normal" && size != "large") problems.Add($"{title}: the size must be normal or large.");
                foreach (var flag in new[] { "visible", "enabled" }) if (element.Attribute(flag) is XAttribute value && !Regex.IsMatch(value.Value, "^(?:true|false|0|1)$")) problems.Add($"{title}: {flag} must be true or false.");
                if (isImage != null && element.Attribute("imageMso") is XAttribute image && !isImage(image.Value)) problems.Add($"{title}: Office has no icon '{image.Value}'.");
                if (name == "button" && own > 0 && id != null && element.Attribute("onAction") == null) problems.Add($"{title}: choose a procedure.");
            }
            foreach (var (element, attribute, parameters) in Callbacks(document))
            {
                var title = $"{attribute.Name.LocalName} of '{(string)element.Attribute("id") ?? element.Name.LocalName}'";
                if (!LinkTarget.IsName(attribute.Value)) { problems.Add($"{title}: '{attribute.Value}' is not the name of a procedure."); continue; }
                var target = LinkTarget.Find(targets, attribute.Value);
                var count = parameters.Split(',').Length;
                if (target != null && target.Required == count && targets.Count(t => string.Equals(t.Name, target.Name, StringComparison.OrdinalIgnoreCase)) > 1) { problems.Add($"{title}: several modules have '{target.Name}'; the ribbon needs a name that is used once."); continue; }
                if (target == null && targets.Any(t => string.Equals(t.Name, attribute.Value, StringComparison.OrdinalIgnoreCase))) problems.Add($"{title}: several modules have '{attribute.Value}'. Write Module.Procedure.");
                else if (target != null && target.Required != count && (target.Required > 0 || attribute.Name.LocalName != "onAction" && attribute.Name.LocalName != "onChange")) problems.Add($"{title}: '{attribute.Value}' must have the parameters ({parameters}).");
            }
            return problems.Distinct().ToList();
        }

        /// <summary>Names of VBA procedures a ribbon calls.</summary>
        public static IEnumerable<string> Procedures(string xml) =>
            Callbacks(Parse(xml)).Select(c => c.Attribute.Value.Split('.').Last()).Concat(Parse(xml).Descendants().Attributes().Where(a => a.Value.StartsWith("=")).SelectMany(a => Regex.Matches(a.Value, @"\b([A-Za-z]\w*)\s*\(").Cast<Match>().Select(m => m.Groups[1].Value)));
    }

    /// <summary>The procedures a ribbon calls: wrappers for procedures without the parameters of a callback, and new ones.</summary>
    public static class RibbonCode
    {
        public const string ModuleName = "mod_Ribbon";
        public const string ImageLoader = "Ribbon_LoadImage";
        private const string WrapperMark = "'Called by the ribbon";

        private const string Start = "'@IgnoreModule ProcedureNotUsed, ParameterNotUsed, ParameterCanBeByVal, ImplicitByRefModifier\r\nOption Compare Database\r\nOption Explicit\r\n'Procedures called by the ribbon (Rubberduck > Access and Data > Menus and Ribbon). Your code in them is kept.\r\n";

        private static string WrapperName(XElement element, string attribute)
        {
            var id = Regex.Replace((string)element.Attribute("id") ?? (string)element.Attribute("idMso") ?? element.Name.LocalName, @"\W", "_");
            return "Ribbon_" + id + (attribute == "onAction" || attribute == "onChange" ? string.Empty : "_" + attribute);
        }

        /// <summary>The target of a wrapper of this module, or null.</summary>
        private static string WrappedBy(IReadOnlyList<string> lines, string name)
        {
            var procedure = VbaCode.Procedures(lines).FirstOrDefault(p => string.Equals(p.Name, name, StringComparison.OrdinalIgnoreCase));
            if (procedure == null) return null;
            var body = lines.Skip(procedure.BodyStart).Take(procedure.Last - procedure.BodyStart).Select(l => l.Trim()).Where(l => l.Length > 0).ToList();
            return body.Count == 2 && body[0] == WrapperMark && LinkTarget.IsName(body[1]) ? body[1] : null;
        }

        /// <summary>Shows the linked procedures instead of their wrappers.</summary>
        public static void Unlink(XDocument document, IReadOnlyList<string> module)
        {
            foreach (var (_, attribute, _) in RibbonXml.Callbacks(document).ToList())
            {
                var target = WrappedBy(module, attribute.Value.Split('.').Last());
                if (target != null) attribute.Value = target;
            }
        }

        /// <summary>Changes the callbacks of the ribbon to names Access can call; returns the new text of the module.</summary>
        public static string[] Link(XDocument document, IReadOnlyList<LinkTarget> targets, IReadOnlyList<string> module)
        {
            var lines = (module.Count(line => line.Trim().Length > 0) == 0 ? VbaCode.Split(Start.TrimEnd('\r', '\n')) : module).ToList();
            if (document.Descendants().Any(e => e.Attribute("image") != null) && document.Root.Attribute("loadImage") == null) document.Root.SetAttributeValue("loadImage", ImageLoader);
            foreach (var (element, attribute, parameters) in RibbonXml.Callbacks(document).ToList())
            {
                var name = attribute.Value;
                var target = LinkTarget.Find(targets, name);
                if (target != null && target.Required == parameters.Split(',').Length)
                {
                    attribute.Value = target.Name;
                }
                else if (target != null)
                {
                    attribute.Value = WrapperName(element, attribute.Name.LocalName);
                    Replace(lines, attribute.Value, new[] { $"Public Sub {attribute.Value}({parameters})", "    " + WrapperMark, "    " + target.FullName, "End Sub" });
                }
                else
                {
                    attribute.Value = name.Split('.').Last();
                    if (!VbaCode.Procedures(lines).Any(p => string.Equals(p.Name, attribute.Value, StringComparison.OrdinalIgnoreCase))) Replace(lines, attribute.Value, Stub(attribute.Value, attribute.Name.LocalName, parameters));
                }
            }
            return lines.ToArray();
        }

        private static string[] Stub(string name, string attribute, string parameters)
        {
            if (attribute == "loadImage") return new[] { $"Public Sub {name}({parameters})", "    'Pictures (bmp, jpg, gif, ico) are in the folder 'images' next to the database.", "    Set image = LoadPicture(CurrentProject.Path & \"\\images\\\" & imageId)", "End Sub" };
            if (attribute == "onLoad") return new[] { $"Public Sub {name}({parameters})", "    'Keep 'ribbon' in a variable to refresh the ribbon with ribbon.Invalidate.", "End Sub" };
            if (attribute.StartsWith("get")) return new[] { $"Public Sub {name}({parameters})", $"    returnedVal = {(Regex.IsMatch(attribute, "Pressed$") ? "False" : Regex.IsMatch(attribute, "Visible$|Enabled$") ? "True" : "\"\"")} 'your code", "End Sub" };
            return new[] { $"Public Sub {name}({parameters})", $"    MsgBox \"{name}\" 'your code", "End Sub" };
        }

        private static void Replace(List<string> lines, string name, string[] code)
        {
            var old = VbaCode.Procedures(lines).FirstOrDefault(p => string.Equals(p.Name, name, StringComparison.OrdinalIgnoreCase));
            if (old != null)
            {
                if (WrappedBy(lines, name) == null) throw new InvalidOperationException($"{ModuleName} already has a procedure '{name}' with your own code. Rename it or the control.");
                lines.RemoveRange(old.First, old.Last - old.First + 1);
                lines.InsertRange(old.First, code);
                return;
            }
            while (lines.Count > 0 && lines[lines.Count - 1].Trim().Length == 0) lines.RemoveAt(lines.Count - 1);
            lines.Add(string.Empty);
            lines.AddRange(code);
        }
    }
}
