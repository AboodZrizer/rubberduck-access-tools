using System;
using System.Collections.Generic;
using Path = System.IO.Path;
using System.Linq;
using Rubberduck.Parsing.Symbols;
using Rubberduck.Parsing.Annotations.Concrete;
using Rubberduck.VBEditor.SafeComWrappers;
using Rubberduck.Resources.CodeExplorer;
using Rubberduck.VBEditor.SafeComWrappers.Abstract;

namespace Rubberduck.Navigation.CodeExplorer
{
    public sealed class CodeExplorerComponentViewModel : CodeExplorerItemViewModel
    {
        public static readonly DeclarationType[] MemberTypes =
        {
            DeclarationType.Constant, 
            DeclarationType.Enumeration, 
            DeclarationType.Event, 
            DeclarationType.Function, 
            DeclarationType.LibraryFunction, 
            DeclarationType.LibraryProcedure, 
            DeclarationType.Procedure,
            DeclarationType.PropertyGet, 
            DeclarationType.PropertyLet, 
            DeclarationType.PropertySet, 
            DeclarationType.UserDefinedType, 
            DeclarationType.Variable
        };

        private readonly IVBE _vbe;

        public CodeExplorerComponentViewModel(ICodeExplorerNode parent, Declaration declaration, ref List<Declaration> declarations, IVBE vbe) 
            : base(parent, declaration)
        {
            _vbe = vbe;
            SetName();    
            AddNewChildren(ref declarations);
        }

        private string _name;
        public override string Name => _name;

        public override string NameWithSignature => $"{Name}{(IsPredeclared ? " (Predeclared)" : string.Empty)}";

        public override Comparer<ICodeExplorerNode> SortComparer => CodeExplorerItemComparer.ComponentType;

        public bool IsPredeclared => Declaration != null &&
                                     Declaration.IsUserDefined &&
                                     Declaration.DeclarationType == DeclarationType.ClassModule &&
                                     Declaration.QualifiedName.QualifiedModuleName.ComponentType != ComponentType.Document &&
                                     Declaration.QualifiedName.QualifiedModuleName.ComponentType != ComponentType.UserForm &&
                                     Declaration.Attributes.HasPredeclaredIdAttribute(out _);

        public bool IsTestModule => Declaration.DeclarationType == DeclarationType.ProceduralModule
                                    && Declaration.Annotations.Any(annotation => annotation.Annotation is TestModuleAnnotation);

        public override void Synchronize(ref List<Declaration> updated)
        {
            if (Declaration is null || updated is null)
            {
                base.Synchronize(ref updated);
                return;
            }

            // A component and its members only ever match declarations of their own module (the match criteria include the
            // qualified name). Synchronizing against the module's declarations instead of the whole folder's list turns the
            // per-node linear searches from O(members x all declarations) into O(members x module declarations); for a
            // 250-module project that was minutes on the parser thread (see PERFORMANCE_REPORT.md, finding P4).
            var module = Declaration.QualifiedModuleName;
            var own = new List<Declaration>();
            var rest = new List<Declaration>(updated.Count);
            foreach (var declaration in updated)
            {
                if (declaration != null && declaration.QualifiedModuleName.Equals(module))
                {
                    own.Add(declaration);
                }
                else
                {
                    rest.Add(declaration);
                }
            }

            base.Synchronize(ref own);
            if (Declaration is null)
            {
                // No longer present: as before, the caller's list is left untouched.
                return;
            }

            // As before (AddNewChildren removes every declaration of the module from the list), the module's
            // declarations are consumed.
            updated = rest;

            // Document modules might have had the underlying COM object renamed since the last reparse. Let's check...
            SetName();
        }

        protected override void AddNewChildren(ref List<Declaration> updated)
        {
            if (updated is null)
            {
                return;
            }

            var children = updated.Where(declaration =>
                !ReferenceEquals(Declaration, declaration) &&
                declaration.QualifiedModuleName.Equals(Declaration?.QualifiedModuleName)).ToList();

            updated = updated.Except(children.Concat(new [] { Declaration })).ToList();

            foreach (var member in children.Where(declaration => MemberTypes.Contains(declaration.DeclarationType)).ToList())
            {
                AddChild(new CodeExplorerMemberViewModel(this, member, ref children));
            }
        }

        private void SetName()
        {
            _name = Declaration?.IdentifierName ?? string.Empty;

            if (Declaration is null)
            {
                return;
            }

            var qualifiedModuleName = Declaration.QualifiedName.QualifiedModuleName;

            try
            {
                switch (qualifiedModuleName.ComponentType)
                {
                    case ComponentType.Document:
                        using (var app = _vbe?.HostApplication())
                        {
                            var document = app?.GetDocument(qualifiedModuleName);
                            if (document != null)
                            {
                                var parenthesized = document.DocumentName ?? string.Empty;
                                _name = string.IsNullOrEmpty(parenthesized) ? _name : $"{_name} ({parenthesized})";
                            }
                        }

                        break;
                    case ComponentType.ResFile:
                        _name = string.IsNullOrEmpty(_name)
                            ? CodeExplorerUI.CodeExplorer_ResourceFileText
                            : $"{CodeExplorerUI.CodeExplorer_ResourceFileText} ({Path.GetFileName(_name)})";
                        break;
                    case ComponentType.RelatedDocument:
                        _name = string.IsNullOrEmpty(_name) ? string.Empty : Path.GetFileName(_name);
                        break;
                }
            }
            catch (Exception ex)
            {
                Logger.Trace(ex);
            }

            OnNameChanged();
        }
    }
}
