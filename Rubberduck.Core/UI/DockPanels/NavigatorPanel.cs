using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using Rubberduck.Parsing.Symbols;
using Rubberduck.Parsing.VBA;
using Rubberduck.UI.Tabs;
using Rubberduck.VBEditor;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;
using Rubberduck.VBEditor.Utility;

namespace Rubberduck.UI.DockPanels
{
    /// <summary>
    /// "Rubberduck Navigator" panel: the members (procedures, properties, events, module-level variables/constants, enums,
    /// types) of the module in the active code window, from Rubberduck's parser. Clicking a member moves the cursor to it.
    /// </summary>
    public sealed class NavigatorPanel : DockPanelBase
    {
        public const string PanelClassId = "5C2F1A6E-7B4D-4E2A-9C61-0D8E3B7A1F21";

        private static readonly DeclarationType[] MemberTypes =
        {
            DeclarationType.Procedure, DeclarationType.Function, DeclarationType.PropertyGet, DeclarationType.PropertyLet,
            DeclarationType.PropertySet, DeclarationType.Event, DeclarationType.Constant, DeclarationType.Variable,
            DeclarationType.Enumeration, DeclarationType.UserDefinedType, DeclarationType.LibraryFunction, DeclarationType.LibraryProcedure
        };

        private readonly IVBE _vbe;
        private readonly RubberduckParserState _state;
        private readonly ICodeWindowTracker _tracker;
        private readonly ISelectionService _selectionService;
        private readonly ListView _list;
        private readonly Label _header;
        private QualifiedModuleName? _shownModule;

        public NavigatorPanel(IVBE vbe, RubberduckParserState state, ICodeWindowTracker tracker, ISelectionService selectionService)
        {
            _vbe = vbe;
            _state = state;
            _tracker = tracker;
            _selectionService = selectionService;

            _header = new Label { Dock = DockStyle.Top, Height = 20, Padding = new Padding(4, 3, 0, 0), AutoEllipsis = true };
            _list = NewListView(("Member", 220), ("Kind", 90), ("Line", 50));
            _list.ItemActivate += OnItemActivate;
            _list.Click += OnItemActivate;
            Controls.Add(_list);
            Controls.Add(_header);

            _state.StateChanged += OnParserStateChanged;
            _tracker.Changed += OnActiveWindowMaybeChanged;
            HandleCreated += (s, e) => Reload(force: true);
        }

        public override string ClassId => PanelClassId;
        public override string Caption => "Rubberduck Navigator";

        /// <summary>Member names currently listed (diagnostics/tests).</summary>
        public IReadOnlyList<string> ListedMembers => _list.Items.Cast<ListViewItem>().Select(item => item.Text).ToList();

        private void OnParserStateChanged(object sender, ParserStateEventArgs e)
        {
            if (e.State == ParserState.Ready)
            {
                OnUiThread(() => Reload(force: true));
            }
        }

        private void OnActiveWindowMaybeChanged(object sender, EventArgs e) => OnUiThread(() => Reload(force: false));

        private void Reload(bool force)
        {
            QualifiedModuleName? module = null;
            using (var pane = _vbe.ActiveCodePane)
            {
                if (pane != null && !pane.IsWrappingNullReference)
                {
                    module = pane.QualifiedModuleName;
                }
            }

            if (!force && module.Equals(_shownModule))
            {
                return;
            }
            _shownModule = module;

            _list.BeginUpdate();
            try
            {
                _list.Items.Clear();
                if (module == null)
                {
                    _header.Text = "No active code window.";
                    return;
                }

                _header.Text = $"{module.Value.ProjectName}.{module.Value.ComponentName}";
                if (_state.Status != ParserState.Ready && _state.DeclarationFinder == null)
                {
                    _header.Text += " (not parsed yet - use Rubberduck > Refresh)";
                    return;
                }

                var members = _state.DeclarationFinder?.Members(module.Value)
                    .Where(declaration => MemberTypes.Contains(declaration.DeclarationType)
                                          && declaration.ParentDeclaration != null
                                          && declaration.ParentDeclaration.DeclarationType.HasFlag(DeclarationType.Module))
                    .OrderBy(declaration => declaration.Selection.StartLine)
                    .ToList() ?? new List<Declaration>();

                foreach (var member in members)
                {
                    var item = new ListViewItem(member.IdentifierName) { Tag = member.QualifiedSelection };
                    item.SubItems.Add(member.DeclarationType.ToString());
                    item.SubItems.Add(member.Selection.StartLine.ToString());
                    _list.Items.Add(item);
                }

                if (members.Count == 0)
                {
                    _header.Text += " (no members, or not parsed yet)";
                }
            }
            finally
            {
                _list.EndUpdate();
            }
        }

        private void OnItemActivate(object sender, EventArgs e)
        {
            if (_list.SelectedItems.Count == 1 && _list.SelectedItems[0].Tag is QualifiedSelection target)
            {
                _selectionService.TrySetActiveSelection(target);
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _state.StateChanged -= OnParserStateChanged;
                _tracker.Changed -= OnActiveWindowMaybeChanged;
            }
            base.Dispose(disposing);
        }
    }
}
