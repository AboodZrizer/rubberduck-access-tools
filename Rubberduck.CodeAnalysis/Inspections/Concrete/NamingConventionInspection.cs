using System.Linq;
using Rubberduck.CodeAnalysis.Inspections.Abstract;
using Rubberduck.CodeAnalysis.Settings;
using Rubberduck.Parsing.Symbols;
using Rubberduck.Parsing.VBA;
using Rubberduck.Parsing.VBA.DeclarationCaching;

namespace Rubberduck.CodeAnalysis.Inspections.Concrete
{
    /// <summary>
    /// Reports names that do not satisfy the naming rules set in the inspection options.
    /// </summary>
    /// <why>
    /// A team that agreed on naming conventions can have them checked.
    /// </why>
    /// <example hasResult="true">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     Dim name As String ' with the rule: String variables have the prefix str
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    /// <example hasResult="false">
    /// <module name="MyModule" type="Standard Module">
    /// <![CDATA[
    /// Public Sub DoSomething()
    ///     Dim strName As String
    /// End Sub
    /// ]]>
    /// </module>
    /// </example>
    internal sealed class NamingConventionInspection : DeclarationInspectionBase<string>
    {
        public NamingConventionInspection(IDeclarationFinderProvider declarationFinderProvider)
            : base(declarationFinderProvider,
                DeclarationType.Variable, DeclarationType.Constant, DeclarationType.Parameter, DeclarationType.Procedure, DeclarationType.Function,
                DeclarationType.PropertyGet, DeclarationType.PropertyLet, DeclarationType.PropertySet,
                DeclarationType.ProceduralModule, DeclarationType.ClassModule, DeclarationType.UserForm, DeclarationType.Enumeration, DeclarationType.UserDefinedType)
        {}

        protected override (bool isResult, string properties) IsResultDeclarationWithAdditionalProperties(Declaration declaration, DeclarationFinder finder)
        {
            // Names that other names dictate cannot be chosen.
            if (finder.FindEventHandlers().Contains(declaration)
                || declaration is ModuleBodyElementDeclaration member && member.IsInterfaceImplementation
                || declaration is ParameterDeclaration parameter && finder.FindEventHandlers().Contains(parameter.ParentDeclaration))
            {
                return (false, null);
            }
            var violation = InspectionOptions.Current.NamingRules
                .Where(rule => rule.AppliesTo(Kind(declaration.DeclarationType), declaration.AsTypeName))
                .Select(rule => rule.Violation(declaration.IdentifierName))
                .FirstOrDefault(text => text != null);
            return (violation != null, violation);
        }

        private static string Kind(DeclarationType type)
        {
            if (type.HasFlag(DeclarationType.UserForm)) return "UserForm";
            if (type.HasFlag(DeclarationType.ProceduralModule)) return "Module";
            if (type.HasFlag(DeclarationType.ClassModule)) return "Class";
            if (type.HasFlag(DeclarationType.Property)) return "Property";
            if (type == DeclarationType.Enumeration) return "Enum";
            if (type == DeclarationType.UserDefinedType) return "Type";
            return type.ToString();
        }

        protected override string ResultDescription(Declaration declaration, string violation) =>
            string.Format(Resources.Inspections.InspectionResults.ResourceManager.GetString(Name) ?? "{0} {1}", declaration.IdentifierName, violation);
    }
}
