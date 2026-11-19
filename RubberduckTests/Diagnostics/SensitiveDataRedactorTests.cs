using System;
using NUnit.Framework;
using Rubberduck.Diagnostics;

namespace RubberduckTests.Diagnostics
{
    [TestFixture]
    [Category("Diagnostics")]
    public class SensitiveDataRedactorTests
    {
        [TestCase("Password=Hunter2;Server=x", "Hunter2")]
        [TestCase("pwd: s3cr3t!", "s3cr3t!")]
        [TestCase("connecting with token=abc123def456", "abc123def456")]
        [TestCase("{\"api_key\": \"AbCdEf123456\"}", "AbCdEf123456")]
        [TestCase("client_secret='very-secret-value'", "very-secret-value")]
        [TestCase("Authorization: Bearer eyAbCdEfGhIjKlMnOpQrStUvWxYz0123456789", "eyAbCdEfGhIjKlMnOpQrStUvWxYz0123456789")]
        [TestCase("https://user:p4ssw0rd@example.com/path", "p4ssw0rd")]
        [TestCase("jwt eyJhbGciOiJIUzI1NiJ9.eyJzdWIiOiIxMjM0NTY3ODkwIn0.SflKxwRJSMeKKF2QT4fwpMeJf36POk6yJV_adQssw5c", "SflKxwRJSMeKKF2QT4fwpMeJf36POk6yJV_adQssw5c")]
        [TestCase("ghp_ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789", "ghp_ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789")]
        [TestCase("AKIAIOSFODNN7EXAMPLE used", "AKIAIOSFODNN7EXAMPLE")]
        [TestCase("mail from someone.private@example.org", "someone.private@example.org")]
        public void SecretsAreRemoved(string input, string secret)
        {
            var result = SensitiveDataRedactor.Redact(input);

            Assert.That(result, Does.Not.Contain(secret));
        }

        [Test]
        public void KeyIsKeptWhenValueIsMasked()
        {
            var result = SensitiveDataRedactor.Redact("Password=Hunter2;Server=db01");

            Assert.That(result, Does.Contain("Password=" + SensitiveDataRedactor.Mask));
            Assert.That(result, Does.Contain("Server=db01"));
        }

        [TestCase("Parser state changed to Ready.")]
        [TestCase("Resolving 42 declarations in 3 modules took 120 ms.")]
        [TestCase("CancellationToken was cancelled.")]
        public void OrdinaryTextIsUnchanged(string input)
        {
            Assert.AreEqual(input, SensitiveDataRedactor.Redact(input));
        }

        [Test]
        public void StackTraceIsKept()
        {
            var text = "System.InvalidOperationException: boom\r\n   at Rubberduck.Foo.Bar() in C:\\src\\Foo.cs:line 10\r\n   at Rubberduck.Foo.Baz()";

            var result = SensitiveDataRedactor.Redact(text);

            Assert.That(result, Does.Contain("at Rubberduck.Foo.Bar()"));
            Assert.That(result, Does.Contain("at Rubberduck.Foo.Baz()"));
        }

        [Test]
        public void VbaSourceCodeBlockIsRedacted()
        {
            var text = "Parse failed for module:\r\nOption Explicit\r\nPublic Sub Secret()\r\n    x = \"confidential business rule\"\r\nEnd Sub\r\ndone";

            var result = SensitiveDataRedactor.Redact(text);

            Assert.That(result, Does.Not.Contain("confidential business rule"));
            Assert.That(result, Does.Contain("[VBA source code redacted: 4 lines]"));
            Assert.That(result, Does.StartWith("Parse failed for module:"));
            Assert.That(result, Does.EndWith("done"));
        }

        [Test]
        public void SingleVbaLookingLineIsKept()
        {
            // A lone keyword-like line is too weak a signal; only blocks of code are redacted.
            var text = "Resolving reference\r\nNext step: parse";

            Assert.AreEqual(text, SensitiveDataRedactor.Redact(text));
        }

        [Test]
        public void UserProfilePathIsReplaced()
        {
            var profile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);

            var result = SensitiveDataRedactor.Redact($"Loaded {profile}\\Documents\\Book1.xlsm");

            Assert.That(result, Does.Contain("%USERPROFILE%\\Documents\\Book1.xlsm"));
            Assert.That(result, Does.Not.Contain(profile));
        }

        [Test]
        public void SecretNamedPropertiesAreMaskedEntirely()
        {
            Assert.AreEqual(SensitiveDataRedactor.Mask, SensitiveDataRedactor.RedactProperty("dbPassword", "anything at all"));
            Assert.AreEqual(SensitiveDataRedactor.Mask, SensitiveDataRedactor.RedactProperty("AccessToken", 12345));
            Assert.AreEqual("42", SensitiveDataRedactor.RedactProperty("count", 42));
        }

        [TestCase(null)]
        [TestCase("")]
        public void NullOrEmptyIsReturnedAsIs(string input)
        {
            Assert.AreEqual(input, SensitiveDataRedactor.Redact(input));
        }

        [Test]
        public void LogSafeDescribesCodeWithoutContent()
        {
            var description = LogSafe.DescribeCode("Sub Foo()\n  MsgBox \"secret\"\nEnd Sub");

            Assert.That(description, Does.StartWith("VBA code (3 lines,"));
            Assert.That(description, Does.Not.Contain("secret"));
        }
    }
}
