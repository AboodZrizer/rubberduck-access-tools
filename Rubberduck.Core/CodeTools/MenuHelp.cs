using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace Rubberduck.CodeTools
{
    public sealed class HelpTopic
    {
        public HelpTopic(string key, string title, string text, string example = "")
        {
            Key = key;
            Title = title;
            Text = text.Replace("\r\n", "\n").Replace("\n", "\r\n");
            Example = example.Replace("\r\n", "\n").Replace("\n", "\r\n");
        }

        public string Key { get; }
        public string Title { get; }
        public string Text { get; }
        public string Example { get; }
        public override string ToString() => Title;
    }

    /// <summary>The help of the right-click menu and ribbon designers.</summary>
    public static class MenuHelp
    {
        private static string Callback(string name, string element, string attribute, string body) =>
            $"Public Sub {name}({RibbonXml.Parameters(element, attribute)})\n    {body}\nEnd Sub";

        /// <summary>The attributes of ribbon elements; the key is the attribute.</summary>
        public static readonly IReadOnlyList<HelpTopic> Attributes = new[]
        {
            new HelpTopic("id", "id - the name of the element", "Your own name for the element. It must be used once in the ribbon, start with a letter or an underscore, and have no spaces. Your code gets it as control.ID.", "btnSave"),
            new HelpTopic("idMso", "idMso - a part of Access", "The name of a tab, group or command that Access already has. Use it instead of id, never both. With visible = false you can hide a built-in tab or group.", "TabCreate      (the Create tab)\nCopy           (the Copy command)"),
            new HelpTopic("label", "label - the text", "The text the user sees. & marks the access key only in menus.", "Save customer"),
            new HelpTopic("title", "title - the heading", "The text on a separator line in a menu.", "Reports"),
            new HelpTopic("onAction", "Procedure (onAction) - what a click runs", "The VBA procedure that runs on a click. You can:\n- choose a public Sub without parameters: a small wrapper is written in mod_Ribbon;\n- choose a Sub that has the parameters below: it is called directly;\n- type a new name: the Sub is created in mod_Ribbon;\n- write an expression that starts with =, for example =OpenCustomer(5): it must be a public Function.\n\nThe parameters depend on the element. 'As Object' is used so that no reference to the Office library is needed.",
                "'Button\n" + Callback("OnSave", "button", "onAction", "MsgBox \"Pressed: \" & control.ID") + "\n\n'Toggle button and check box: pressed is True or False\n" + Callback("OnFilter", "toggleButton", "onAction", "Forms!frmCustomers.FilterOn = pressed") + "\n\n'Drop-down: the id and the position (from 0) of the chosen item\n" + Callback("OnCity", "dropDown", "onAction", "MsgBox selectedId & \" / \" & selectedIndex")),
            new HelpTopic("onChange", "onChange - the text was changed", "The procedure that runs when the user typed a text into an edit box and left it.", Callback("OnSearch", "editBox", "onChange", "MsgBox \"Search for: \" & text")),
            new HelpTopic("getPressed", "getPressed - on or off at the start", "Asked when the ribbon is shown: set returnedVal to True if the toggle button or check box is on. It is asked again after ribbon.Invalidate.", Callback("IsFilterOn", "toggleButton", "getPressed", "returnedVal = False")),
            new HelpTopic("getText", "getText - the text at the start", "Asked when the ribbon is shown: set returnedVal to the text of the edit box.", Callback("SearchText", "editBox", "getText", "returnedVal = \"\"")),
            new HelpTopic("getLabel", "getLabel - a text from your code", "Use it instead of label when the text changes, for example the name of the user. Set returnedVal to the text.", Callback("UserLabel", "labelControl", "getLabel", "returnedVal = Environ$(\"USERNAME\")")),
            new HelpTopic("imageMso", "imageMso - an icon of Office", "The name of an icon that comes with Office. The preview shows it; a name Office does not have is reported. Use either imageMso or image.", "FileSave, FilePrint, Copy, Delete, FindDialog, HappyFace"),
            new HelpTopic("image", "image - your own picture", "The name of a file in the folder 'images' next to the database: bmp, jpg, gif or ico (VBA cannot load png this way). The procedure Ribbon_LoadImage that loads it is created for you.", "logo.ico"),
            new HelpTopic("size", "size - large or normal", "large: a big icon with the text below it. normal: a small icon with the text next to it. Only for elements directly in a group."),
            new HelpTopic("screentip", "screentip - the bold tip", "The short text in bold when the mouse rests on the element.", "Save the customer"),
            new HelpTopic("supertip", "supertip - the long tip", "The longer explanation below the screentip.", "Checks the fields and saves the record."),
            new HelpTopic("keytip", "keytip - the key", "One to three letters that press the element after the Alt key.", "S"),
            new HelpTopic("enabled", "enabled - can be used", "false: shown in grey and cannot be pressed. Empty means true."),
            new HelpTopic("visible", "visible - is shown", "false: hidden. Together with idMso it hides a tab or group of Access. Empty means true."),
            new HelpTopic("insertBeforeMso", "insertBeforeMso - place before", "Puts your tab or group in front of one of Access. Use either insertBeforeMso or insertAfterMso.", "TabCreate"),
            new HelpTopic("insertAfterMso", "insertAfterMso - place after", "Puts your tab or group behind one of Access.", "TabHomeAccess"),
            new HelpTopic("sizeString", "sizeString - the width", "The box becomes as wide as this text.", "MMMMMMMMMM"),
            new HelpTopic("maxLength", "maxLength - number of characters", "How many characters can be typed, 1 to 1024.", "50")
        };

        public static readonly IReadOnlyList<HelpTopic> Elements = new[]
        {
            new HelpTopic("tab", "Tab", "A page of the ribbon. It contains groups."),
            new HelpTopic("group", "Group", "A framed part of a tab with a name below it. It contains the controls."),
            new HelpTopic("button", "Button", "Runs a procedure when it is pressed."),
            new HelpTopic("toggleButton", "Toggle button", "A button that stays pressed. Your procedure is told whether it is on."),
            new HelpTopic("checkBox", "Check box", "A tick. Your procedure is told whether it is on."),
            new HelpTopic("editBox", "Edit box", "The user types a text; onChange gets it."),
            new HelpTopic("dropDown", "Drop-down", "A list to choose from. Add 'Item of the drop-down' for each choice."),
            new HelpTopic("item", "Item of the drop-down", "One choice. Its id is what your procedure gets as selectedId."),
            new HelpTopic("menu", "Menu", "A button that opens a list of buttons and more menus."),
            new HelpTopic("labelControl", "Label", "A text that cannot be pressed."),
            new HelpTopic("separator", "Separator", "A vertical line between controls of a group."),
            new HelpTopic("menuSeparator", "Menu separator", "A line in a menu, with an optional heading."),
            new HelpTopic("box", "Box", "Keeps several small controls next to each other."),
            new HelpTopic("buttonGroup", "Button group", "Small buttons joined into one block."),
            new HelpTopic("control", "Command of Access", "A command Access already has; give its name in idMso. It needs no procedure.")
        };

        private static readonly HelpTopic[] RibbonGuide =
        {
            new HelpTopic("start", "First steps", "1. Press New and give the ribbon a name and a first tab.\n2. Select the button in the tree and give it a label, an icon and a procedure.\n3. Use Add for more tabs, groups and controls; what can be added depends on the selected element.\n4. Look at the messages at the bottom: Save is possible when there are none.\n5. Save, then 'Use Ribbon for Application, Form or Report'.\n6. Close the database and open it again: Access reads ribbons only then.\n\nF1 explains the field you are in."),
            new HelpTopic("refresh", "Refresh the ribbon from code", "Access asks the get... procedures once. To make it ask again (for example after a login), keep the ribbon in a variable and call Invalidate. On the XML tab add onLoad=\"Ribbon_OnLoad\" to <customUI ...>; Save creates the procedure, and you add the variable. A code reset (Stop, unhandled error) empties the variable.",
                "Public RibbonUi As Object\n\n" + Callback("Ribbon_OnLoad", "customUI", "onLoad", "Set RibbonUi = ribbon") + "\n\n'later:\nIf Not RibbonUi Is Nothing Then RibbonUi.Invalidate"),
            new HelpTopic("form", "A ribbon for one form", "'Use Ribbon' can give a form or report its own ribbon. It is shown while the form is active. The tabs of the application ribbon stay, unless 'Hide the tabs of Access' is set."),
            new HelpTopic("hidden", "If the ribbon hides too much", "Alt+F11 opens the VBA editor, where 'Use Ribbon' can set (the ribbon of Access). Earlier versions of each ribbon are kept in %LOCALAPPDATA%\\Rubberduck\\History\\Menus and Ribbon."),
            new HelpTopic("nothing", "If a button does nothing", "- Is the code enabled (trusted location)?\n- Does the project compile (Debug > Compile)?\n- Is the procedure in a standard module, and public?\n- Are its parameters those in the help of onAction?\n- Does another procedure have the same name?\nIn Access: File > Options > Client Settings > 'Show add-in user interface errors' shows mistakes in the XML.")
        };

        private static readonly HelpTopic[] MenuGuide =
        {
            new HelpTopic("start", "First steps", "1. Press New and give the menu a name, for example mnuCustomers.\n2. Add buttons. Each one needs a caption and a procedure.\n3. Save: the menu is made in the database and as code in mod_ContextMenus.\n4. 'Attach Right-Click Menu' shows it on a form, a report or one control."),
            new HelpTopic("caption", "Caption", "The text of the item. A & before a letter makes it the access key; && shows one &.", "&Print invoice"),
            new HelpTopic("icon", "Icon", "Choose an icon, or type the number of an Office icon (FaceId).", "4"),
            new HelpTopic("procedure", "Procedure", "A public procedure of a standard module without required parameters. A name that does not exist yet is created in mod_MenuActions. Write Module.Procedure when several modules have the same name.\n\nThe procedure can find out where the user clicked:", "Public Sub ShowCustomer()\n    DoCmd.OpenForm \"frmCustomer\", , , \"ID=\" & Screen.ActiveForm!ID\nEnd Sub"),
            new HelpTopic("group", "Line above it", "Draws a line above the item."),
            new HelpTopic("command", "Add Command", "A command of Access, such as Copy or Filter By Selection. It needs no procedure, and Access disables it when it cannot be used."),
            new HelpTopic("code", "The module mod_ContextMenus", "It is written anew with every Save: do not put your own code into it. After importing the code into another database, run CreateContextMenus once to make the menus there."),
            new HelpTopic("nothing", "If the menu does not appear", "- Attach it again if you renamed the menu.\n- The property Shortcut Menu of the form must be Yes (attaching sets it).\n- A control can have its own menu, which comes before the one of the form.\n- The option 'Allow Default Shortcut Menus' of the current database must be on.")
        };

        public static HelpTopic ForAttribute(string attribute) => Attributes.FirstOrDefault(topic => topic.Key == attribute);
        public static HelpTopic ForElement(string element) => Elements.FirstOrDefault(topic => topic.Key == element);

        internal static IReadOnlyList<(string Group, IReadOnlyList<HelpTopic> Topics)> Ribbon => new (string, IReadOnlyList<HelpTopic>)[] { ("Using the designer", RibbonGuide), ("Properties", Attributes), ("Elements", Elements) };
        internal static IReadOnlyList<(string Group, IReadOnlyList<HelpTopic> Topics)> Menus => new (string, IReadOnlyList<HelpTopic>)[] { ("Right-click menus", MenuGuide) };
    }

    /// <summary>Topics on the left, searchable; the text and an example to copy on the right.</summary>
    internal sealed class HelpForm : ToolForm
    {
        private readonly IReadOnlyList<(string Group, IReadOnlyList<HelpTopic> Topics)> _groups;
        private readonly TextBox _search = new TextBox { Dock = DockStyle.Top, AccessibleName = "Search help" };
        private readonly TreeView _tree = new TreeView { Dock = DockStyle.Fill, HideSelection = false, AccessibleName = "Topics" };
        private readonly TextBox _text = new TextBox { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Dock = DockStyle.Fill, AccessibleName = "Help text" };
        private readonly TextBox _example = new TextBox { Multiline = true, ReadOnly = true, WordWrap = false, ScrollBars = ScrollBars.Both, Dock = DockStyle.Bottom, Height = 220, Font = new Font("Consolas", 9.5f), AccessibleName = "Example" };
        private readonly Button _copy = new Button { Text = "Copy Example" };

        public HelpForm(string title, IReadOnlyList<(string Group, IReadOnlyList<HelpTopic> Topics)> groups, HelpTopic select)
        {
            _groups = groups;
            Text = "Rubberduck - Help: " + title;
            Size = new Size(900, 600);
            ShowInTaskbar = false;
            MinimizeBox = false;
            var left = new Panel { Dock = DockStyle.Left, Width = 290, Padding = new Padding(0, 0, 10, 0) };
            left.Controls.Add(_tree);
            left.Controls.Add(_search);
            left.Controls.Add(new Label { Text = "Search", Dock = DockStyle.Top, AutoSize = true });
            var close = new Button { Text = "Close", DialogResult = DialogResult.Cancel };
            var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft };
            buttons.Controls.AddRange(new Control[] { close, _copy });
            Controls.Add(_text);
            Controls.Add(_example);
            Controls.Add(left);
            Controls.Add(buttons);
            CancelButton = close;
            _copy.Click += (s, e) => Clipboard.SetText(_example.Text);
            _tree.AfterSelect += (s, e) => ShowTopic(e.Node.Tag as HelpTopic);
            _search.TextChanged += (s, e) => Fill(null);
            Fill(select);
            ActiveControl = _tree;
        }

        private void Fill(HelpTopic select)
        {
            var search = _search.Text.Trim();
            bool Matches(HelpTopic topic) => search.Length == 0 || new[] { topic.Title, topic.Text, topic.Example }.Any(t => t.IndexOf(search, StringComparison.OrdinalIgnoreCase) >= 0);
            _tree.BeginUpdate();
            _tree.Nodes.Clear();
            TreeNode first = null;
            foreach (var (group, topics) in _groups)
            {
                var found = topics.Where(Matches).ToList();
                if (found.Count == 0) continue;
                var node = _tree.Nodes.Add(group);
                foreach (var topic in found)
                {
                    var child = new TreeNode(topic.Title) { Tag = topic };
                    node.Nodes.Add(child);
                    if (first == null || topic == select) first = child;
                }
                node.Expand();
            }
            _tree.EndUpdate();
            _tree.SelectedNode = first;
            if (first == null) ShowTopic(null);
            else first.EnsureVisible();
        }

        private void ShowTopic(HelpTopic topic)
        {
            _text.Text = topic == null ? _search.TextLength > 0 && _tree.Nodes.Count == 0 ? "Nothing found." : string.Empty : topic.Title + "\r\n\r\n" + topic.Text;
            _example.Text = topic?.Example ?? string.Empty;
            _example.Visible = _copy.Enabled = _example.TextLength > 0;
        }
    }
}
