using System.Diagnostics;
using System.Linq;
using System.Threading.Tasks;
using NUnit.Framework;
using Rubberduck.Parsing.Symbols;
using Rubberduck.VBEditor;

namespace RubberduckTests.Symbols
{
    /// <summary>
    /// Regression tests for the reference bookkeeping of <see cref="Declaration"/> (lazy reference set, O(1) replacement).
    /// See PERFORMANCE_REPORT.md, finding P1.
    /// </summary>
    [TestFixture]
    [Category("Performance")]
    public class DeclarationReferencesTests
    {
        private static readonly QualifiedModuleName Module = new QualifiedModuleName("project", string.Empty, "module");
        private static readonly QualifiedModuleName OtherModule = new QualifiedModuleName("project", string.Empty, "otherModule");

        private static Declaration NewDeclaration(string name = "target") =>
            new Declaration(new QualifiedMemberName(Module, name), null, string.Empty, string.Empty, string.Empty, false, false,
                Accessibility.Public, DeclarationType.Variable, null, null, default, false, null);

        private static IdentifierReference AddAt(Declaration declaration, QualifiedModuleName module, int line, int column = 1,
            string identifier = "target", Declaration scope = null)
        {
            return declaration.AddReference(module, scope ?? declaration, scope ?? declaration, null, identifier, declaration,
                new Selection(line, column, line, column + identifier.Length), null);
        }

        [Test]
        public void NewDeclarationHasNoReferences()
        {
            var declaration = NewDeclaration();

            CollectionAssert.IsEmpty(declaration.References);
            CollectionAssert.IsEmpty(declaration.References);
        }

        [Test]
        public void ReferencesAtDifferentLocationsAccumulate()
        {
            var declaration = NewDeclaration();

            AddAt(declaration, Module, 1);
            AddAt(declaration, Module, 2);
            AddAt(declaration, OtherModule, 1);

            Assert.AreEqual(3, declaration.References.Count());
        }

        [Test]
        public void ReferenceAtSameLocationReplacesPreviousOne()
        {
            var declaration = NewDeclaration();
            var first = AddAt(declaration, Module, 5);

            var second = AddAt(declaration, Module, 5);

            var stored = declaration.References.Single();
            Assert.AreSame(second, stored);
            Assert.AreNotSame(first, stored);
        }

        [Test]
        public void EqualReferenceWithDifferentScopeKeepsStoredInstance()
        {
            // Previous behaviour: the old reference is only replaced when scope, parent and identifier also match;
            // otherwise the dictionary kept its existing (equal) key.
            var declaration = NewDeclaration();
            var otherScope = NewDeclaration("otherScope");
            var first = AddAt(declaration, Module, 7);

            AddAt(declaration, Module, 7, scope: otherScope);

            Assert.AreSame(first, declaration.References.Single());
        }

        [Test]
        public void ClearReferencesRemovesAll()
        {
            var declaration = NewDeclaration();
            AddAt(declaration, Module, 1);
            AddAt(declaration, OtherModule, 2);

            declaration.ClearReferences();

            CollectionAssert.IsEmpty(declaration.References);
            AddAt(declaration, Module, 3);
            Assert.AreEqual(1, declaration.References.Count());
        }

        [Test]
        public void RemoveReferencesFromRemovesOnlyThoseModules()
        {
            var declaration = NewDeclaration();
            AddAt(declaration, Module, 1);
            AddAt(declaration, Module, 2);
            var kept = AddAt(declaration, OtherModule, 3);

            declaration.RemoveReferencesFrom(new[] { Module });

            Assert.AreSame(kept, declaration.References.Single());
        }

        [Test]
        public void RemoveReferencesFromOnDeclarationWithoutReferencesIsANoOp()
        {
            var declaration = NewDeclaration();

            declaration.RemoveReferencesFrom(new[] { Module });

            CollectionAssert.IsEmpty(declaration.References);
        }

        [Test]
        public void ConcurrentAddsAreAllRecorded()
        {
            var declaration = NewDeclaration();

            Parallel.For(1, 2001, line => AddAt(declaration, line % 2 == 0 ? Module : OtherModule, line));

            Assert.AreEqual(2000, declaration.References.Count());
        }

        [Test]
        public void ParameterArgumentReferencesStartEmptyAndClear()
        {
            var parameter = new ParameterDeclaration(new QualifiedMemberName(Module, "p"), null, "Long", null, null, false, false);

            CollectionAssert.IsEmpty(parameter.ArgumentReferences);
            parameter.ClearReferences();
            parameter.RemoveReferencesFrom(new[] { Module });
            CollectionAssert.IsEmpty(parameter.ArgumentReferences);
        }

        [Test]
        public void AddingManyReferencesToOneDeclarationScalesLinearly()
        {
            // With the former linear duplicate scan, 30000 references took O(n^2) predicate evaluations (450M).
            var declaration = NewDeclaration();
            var watch = Stopwatch.StartNew();

            for (var line = 1; line <= 30000; line++)
            {
                AddAt(declaration, Module, line);
            }

            watch.Stop();
            Assert.AreEqual(30000, declaration.References.Count());
            Assert.Less(watch.ElapsedMilliseconds, 3000, $"Adding 30000 references took {watch.ElapsedMilliseconds} ms.");
        }
    }
}
