using System;
using System.Linq;
using NUnit.Framework;
using Rubberduck.CodeTools;

namespace RubberduckTests.CodeTools
{
    [TestFixture, Category("CodeTools")]
    public class MenuRibbonTests
    {
        private static readonly LinkTarget[] Targets = LinkTarget.In("modA", VbaCode.Split(
            "Public Sub DoIt()\r\nEnd Sub\r\nSub Opt(Optional x As Long)\r\nEnd Sub\r\nPublic Sub Two(control As Object, pressed As Boolean)\r\nEnd Sub\r\nPublic Sub OnB(control As Object)\r\nEnd Sub\r\nPrivate Sub Hidden()\r\nEnd Sub\r\nPublic Function F(a, b)\r\nEnd Function")).ToArray();

        [Test]
        public void TargetsArePublicProcedures()
        {
            CollectionAssert.AreEqual(new[] { "DoIt", "Opt", "Two", "OnB", "F" }, Targets.Select(t => t.Name));
            Assert.AreEqual(0, LinkTarget.Find(Targets, "modA.opt").Required);
            Assert.AreEqual(2, LinkTarget.Find(Targets, "Two").Required);
            Assert.IsNull(LinkTarget.Find(Targets.Concat(new[] { new LinkTarget { Module = "modB", Name = "DoIt" } }), "DoIt"));
        }

        private static ContextMenuModel Menu()
        {
            var menu = new ContextMenuModel { Name = "mnu \"x\"|%" };
            menu.Items.Add(new ContextItem { Caption = "حفظ & \"a\"", Number = 3, Procedure = "modA.DoIt" });
            var sub = new ContextItem { Kind = ContextItemKind.Menu, Caption = "More", BeginGroup = true };
            sub.Items.Add(new ContextItem { Caption = "Inner", Procedure = "Opt" });
            menu.Items.Add(sub);
            menu.Items.Add(new ContextItem { Kind = ContextItemKind.Standard, Caption = "Copy", Number = 19 });
            return menu;
        }

        [Test]
        public void MenusComeBackFromTheirModule()
        {
            var code = ContextMenuCode.Generate(new[] { Menu(), new ContextMenuModel { Name = "second", Items = { new ContextItem { Caption = "z", Procedure = "DoIt" } } } });
            Assert.IsTrue(code.All(c => c < 127), "only ASCII");
            var read = ContextMenuCode.Parse(VbaCode.Split(code));
            Assert.AreEqual(2, read.Count);
            Assert.AreEqual("mnu \"x\"|%", read[0].Name);
            Assert.AreEqual("حفظ & \"a\"", read[0].Items[0].Caption);
            Assert.AreEqual("modA.DoIt", read[0].Items[0].Procedure);
            Assert.AreEqual("Opt", read[0].Items[1].Items[0].Procedure);
            Assert.IsTrue(read[0].Items[1].BeginGroup);
            Assert.AreEqual(19, read[0].Items[2].Number);
            Assert.AreEqual(code, ContextMenuCode.Generate(read));
        }

        [Test]
        public void RenamedProcedureIsReadFromTheCode()
        {
            var code = ContextMenuCode.Generate(new[] { Menu() }).Replace("    modA.DoIt", "    modA.DoThis");
            Assert.AreEqual("modA.DoThis", ContextMenuCode.Parse(VbaCode.Split(code))[0].Items[0].Procedure);
        }

        [Test]
        public void MenuProblemsAreFound()
        {
            var menu = Menu();
            Assert.AreEqual(0, ContextMenuCode.Problems(new[] { menu }, Targets).Count);
            menu.Items.Add(new ContextItem { Caption = "a", Procedure = "F" });
            menu.Items.Add(new ContextItem { Caption = "b" });
            menu.Items.Add(new ContextItem { Caption = "c", Procedure = "x y" });
            menu.Items.Add(new ContextItem { Kind = ContextItemKind.Menu, Caption = "empty" });
            menu.Items.Add(new ContextItem { Caption = "new", Procedure = "NotYet" });
            Assert.AreEqual(4, ContextMenuCode.Problems(new[] { menu }, Targets).Count);
            CollectionAssert.AreEqual(new[] { "NotYet" }, ContextMenuCode.Missing(new[] { menu }, Targets));
        }

        private static string Xml(string group, string root = "") => $"<customUI xmlns=\"{RibbonXml.Current}\" {root}><ribbon><tabs><tab id=\"t\" label=\"T\"><group id=\"g\" label=\"G\">{group}</group></tab></tabs></ribbon></customUI>";

        [TestCase("<button id=\"a\" label=\"A\" onAction=\"OnB\"/>", 0)]
        [TestCase("<button id=\"a\" label=\"A\" onAction=\"=F()\"/>", 0)]
        [TestCase("<button id=\"a\" label=\"A\" onAction=\"DoIt\"/>", 0, Description = "gets a wrapper")]
        [TestCase("<button id=\"a\" label=\"A\" onAction=\"NotYet\"/>", 0, Description = "is made")]
        [TestCase("<button id=\"a\" label=\"A\"/>", 1)]
        [TestCase("<button id=\"a\" onAction=\"F\"/>", 1)]
        [TestCase("<button id=\"a\" onAction=\"OnB\"/><button id=\"A\" onAction=\"OnB\"/>", 1)]
        [TestCase("<button id=\"1 a\" onAction=\"OnB\"/>", 1)]
        [TestCase("<button id=\"a\" idMso=\"Copy\" onAction=\"OnB\"/>", 1)]
        [TestCase("<button id=\"a\" image=\"x\" imageMso=\"Copy\" size=\"big\" onAction=\"OnB\"/>", 2)]
        [TestCase("<group id=\"h\" label=\"H\"/>", 1)]
        [TestCase("<toggleButton id=\"a\" label=\"A\" onAction=\"Two\"/>", 0)]
        [TestCase("<toggleButton id=\"a\" label=\"A\" getPressed=\"DoIt\"/>", 1)]
        public void RibbonProblems(string group, int expected)
        {
            var problems = RibbonXml.Problems(RibbonXml.Parse(Xml(group)), Targets);
            Assert.AreEqual(expected, problems.Count, string.Join("; ", problems));
        }

        [TestCase("<customUI")]
        [TestCase("<x/>")]
        [TestCase("<!DOCTYPE customUI [<!ENTITY e \"x\">]><customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">&e;</customUI>")]
        public void OtherXmlIsRefused(string xml) => Assert.Throws<InvalidOperationException>(() => RibbonXml.Parse(xml));

        [Test]
        public void ProceduresAreLinkedAndShownAgain()
        {
            var document = RibbonXml.Parse(Xml("<button id=\"a\" onAction=\"modA.DoIt\"/><button id=\"b\" onAction=\"modA.OnB\"/><toggleButton id=\"c\" onAction=\"Fresh\" getPressed=\"IsC\"/><button id=\"d\" image=\"x.ico\" onAction=\"=F()\"/>"));
            var lines = RibbonCode.Link(document, Targets, new string[0]);
            var xml = RibbonXml.Text(document);
            StringAssert.Contains("onAction=\"Ribbon_a\"", xml);
            StringAssert.Contains("onAction=\"OnB\"", xml);
            StringAssert.Contains("loadImage=\"Ribbon_LoadImage\"", xml);
            var code = VbaCode.Join(lines);
            StringAssert.Contains("Public Sub Ribbon_a(control As Object)\r\n    'Called by the ribbon\r\n    modA.DoIt\r\nEnd Sub", code);
            StringAssert.Contains("Public Sub Fresh(control As Object, pressed As Boolean)", code);
            StringAssert.Contains("returnedVal = False", code);

            // again: nothing is added
            var all = Targets.Concat(LinkTarget.In(RibbonCode.ModuleName, lines)).ToList();
            RibbonCode.Unlink(document, lines);
            StringAssert.Contains("onAction=\"modA.DoIt\"", RibbonXml.Text(document));
            CollectionAssert.AreEqual(lines, RibbonCode.Link(document, all, lines));
            Assert.AreEqual(xml, RibbonXml.Text(document));

            // another procedure for the same button
            document.Descendants().First(e => (string)e.Attribute("id") == "a").SetAttributeValue("onAction", "modA.Opt");
            StringAssert.Contains("    modA.Opt\r\n", VbaCode.Join(RibbonCode.Link(document, all, lines)));
        }

        [Test]
        public void OwnCodeIsNotOverwritten()
        {
            var document = RibbonXml.Parse(Xml("<button id=\"a\" onAction=\"DoIt\"/>"));
            Assert.Throws<InvalidOperationException>(() => RibbonCode.Link(document, Targets, VbaCode.Split("Option Explicit\r\nPublic Sub Ribbon_a(x)\r\n    Stop\r\nEnd Sub")));
        }

        [Test]
        public void UnknownPartsAreKept()
        {
            var document = RibbonXml.Parse($"<customUI xmlns=\"{RibbonXml.Old}\"><!-- note --><ribbon><qat><documentControls/></qat></ribbon></customUI>");
            var tab = RibbonXml.Add(RibbonXml.Tabs(document), "tab");
            RibbonXml.Add(RibbonXml.Add(tab, "group"), "button");
            RibbonXml.Add(tab, "group");
            var text = RibbonXml.Text(document);
            StringAssert.Contains("<!-- note -->", text);
            StringAssert.Contains("documentControls", text);
            StringAssert.Contains("id=\"group2\"", text);
            CollectionAssert.AreEquivalent(new[] { "A", "F" }, RibbonXml.Procedures(Xml("<button id=\"x\" onAction=\"m.A\"/><button id=\"y\" onAction=\"=F()\"/>")));
        }

        [Test]
        public void EveryFieldOfTheDesignerHasHelp()
        {
            foreach (var (name, _) in RibbonXml.Addable)
            {
                Assert.IsNotNull(MenuHelp.ForElement(name), name);
                foreach (var parent in new[] { "group", "menu" })
                {
                    var element = new System.Xml.Linq.XElement(name);
                    _ = new System.Xml.Linq.XElement(parent, element);
                    foreach (var attribute in RibbonXml.Attributes(element)) Assert.IsNotNull(MenuHelp.ForAttribute(attribute), name + "." + attribute);
                }
            }
            foreach (var topic in MenuHelp.Attributes.Where(t => t.Key.StartsWith("get") || t.Key.StartsWith("on")))
                Assert.AreNotEqual(0, LinkTarget.In("m", VbaCode.Split(topic.Example)).Count(), topic.Key);
        }

        [Test]
        public void NewRibbonIsValid() => Assert.AreEqual(1, RibbonXml.Problems(RibbonXml.Parse(RibbonXml.New("A & <B>")), Targets).Count, "only the missing procedure");
    }
}
