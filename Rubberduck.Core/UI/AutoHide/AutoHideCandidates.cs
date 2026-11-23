using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Rubberduck.VBEditor.SafeComWrappers;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;

namespace Rubberduck.UI.AutoHide
{
    /// <summary>The windows offered for auto-hide: the VBE's own tool windows (found by window type, not by localized caption)
    /// and Rubberduck's dockable panels (found through their presenters, which also show them).</summary>
    public static class AutoHideCandidates
    {
        public static IEnumerable<AutoHideCandidate> Create(params (IDockablePresenter Presenter, EdgeSide Side, bool Enabled)[] panels)
        {
            yield return Vbe(WindowKind.ProjectWindow, "Project Explorer", EdgeSide.Left);
            yield return Vbe(WindowKind.PropertyWindow, "Properties", EdgeSide.Left);
            yield return Vbe(WindowKind.Immediate, "Immediate", EdgeSide.Bottom);
            yield return Vbe(WindowKind.Locals, "Locals", EdgeSide.Bottom);
            yield return Vbe(WindowKind.Watch, "Watches", EdgeSide.Bottom);

            foreach (var (presenter, side, enabled) in panels)
            {
                if (presenter?.UserControl is IDockableUserControl control)
                {
                    var caption = control.Caption;
                    yield return new AutoHideCandidate("rd:" + control.ClassId, Shorten(caption), side, enabled,
                        vbe => FindWindow(vbe, window => window.Type == WindowKind.ToolWindow && window.Caption == caption),
                        presenter.Show, caption);
                }
            }
        }

        private static string Shorten(string caption) =>
            caption != null && caption.StartsWith("Rubberduck ", StringComparison.Ordinal) ? caption.Substring("Rubberduck ".Length) : caption;

        private static AutoHideCandidate Vbe(WindowKind kind, string title, EdgeSide side) =>
            new AutoHideCandidate("vbe:" + kind, title, side, false, vbe => FindWindow(vbe, window => window.Type == kind));

        internal static IWindow FindWindow(IVBE vbe, Func<IWindow, bool> match)
        {
            try
            {
                using (var windows = vbe.Windows)
                {
                    IWindow found = null;
                    foreach (var window in windows)
                    {
                        if (found == null && match(window))
                        {
                            found = window;
                        }
                        else
                        {
                            window.Dispose();
                        }
                    }
                    return found;
                }
            }
            catch (COMException)
            {
                return null;
            }
        }
    }
}
