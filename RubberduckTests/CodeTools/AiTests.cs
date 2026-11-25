using System;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Sockets;
using System.Reflection;
using System.Text;
using System.Threading.Tasks;
using NUnit.Framework;
using Rubberduck.CodeTools;

namespace RubberduckTests.CodeTools
{
    [TestFixture, Category("CodeTools")]
    public class AiTests
    {
        private static string Run(string service, int status, string reply, out string request, out WebHeaderCollection headers, params string[] messages)
        {
            var probe = new TcpListener(IPAddress.Loopback, 0);
            probe.Start();
            var port = ((IPEndPoint)probe.LocalEndpoint).Port;
            probe.Stop();
            var address = $"http://localhost:{port}/v1/";
            using (var server = new HttpListener())
            using (var client = new WorkerClient(Path.Combine(Path.GetDirectoryName(new Uri(Assembly.GetExecutingAssembly().CodeBase).LocalPath), "Rubberduck.Worker.exe")))
            {
                server.Prefixes.Add(address);
                server.Start();
                string body = null;
                WebHeaderCollection sent = null;
                var serving = Task.Run(() =>
                {
                    var context = server.GetContext();
                    body = new StreamReader(context.Request.InputStream, Encoding.UTF8).ReadToEnd();
                    sent = new WebHeaderCollection { context.Request.Headers };
                    var bytes = Encoding.UTF8.GetBytes(reply);
                    context.Response.StatusCode = status;
                    if (status == 302) context.Response.RedirectLocation = "http://localhost:1/";
                    context.Response.OutputStream.Write(bytes, 0, bytes.Length);
                    context.Response.Close();
                });
                try
                {
                    return client.Run("ai", new[] { service, address, "model-x", "secret-key", "system text" }.Concat(messages).ToArray()).GetAwaiter().GetResult();
                }
                finally
                {
                    serving.Wait(10000);
                    request = body;
                    headers = sent;
                }
            }
        }

        [Test]
        public void ClaudeRequestAndReply()
        {
            var reply = Run("claude", 200, "{\"content\":[{\"type\":\"thinking\",\"thinking\":\"x\"},{\"type\":\"text\",\"text\":\"مرحبا\"}],\"stop_reason\":\"end_turn\"}", out var request, out var headers, "q1", "a1", "q2 \"é\"");
            Assert.AreEqual("مرحبا", reply);
            Assert.AreEqual("secret-key", headers["x-api-key"]);
            StringAssert.Contains("\"system\":\"system text\"", request);
            StringAssert.Contains("{\"role\":\"assistant\",\"content\":\"a1\"}", request);
        }

        [Test]
        public void OpenAiRequestAndReply()
        {
            var reply = Run("openai", 200, "{\"choices\":[{\"message\":{\"content\":\"hi\"},\"finish_reason\":\"length\"}]}", out var request, out var headers, "q1");
            StringAssert.StartsWith("hi", reply);
            StringAssert.Contains("cut off", reply);
            Assert.AreEqual("Bearer secret-key", headers["Authorization"]);
            StringAssert.Contains("{\"role\":\"system\",\"content\":\"system text\"}", request);
        }

        [Test]
        public void ErrorsDoNotShowTheKey()
        {
            var error = Assert.Throws<InvalidOperationException>(() => Run("claude", 401, "{\"error\":{\"message\":\"bad secret-key\"}}", out _, out _, "q"));
            Assert.AreEqual("401: bad ***", error.Message);
            Assert.Throws<InvalidOperationException>(() => Run("claude", 302, "", out _, out _, "q"));
            Assert.Throws<InvalidOperationException>(() => Run("claude", 200, "{\"content\":[],\"stop_reason\":\"refusal\"}", out _, out _, "q"));
        }

        [Test]
        public void SettingsAreEncryptedAndChecked()
        {
            var settings = new AiSettings { Enabled = true, Key = "secret" };
            StringAssert.DoesNotContain("secret", settings.Write());
            var read = AiSettings.Read(settings.Write());
            Assert.AreEqual("secret", read.Key);
            Assert.IsNull(read.Problem);
            read.Endpoint = "http://example.com/";
            Assert.IsNotNull(read.Problem);
            read.Endpoint = "http://localhost:1/";
            read.Key = null;
            Assert.IsNull(read.Problem);
            Assert.IsFalse(AiSettings.Read("").Enabled);
        }

        [Test]
        public void CodeIsTakenFromTheAnswer()
        {
            Assert.AreEqual("Sub A()\r\nEnd Sub", AiPrompts.Code("Text\n```\nx\n```\n```vba\nSub A()\nEnd Sub\n```\nmore"));
            Assert.IsNull(AiPrompts.Code("no code"));
        }

        [Test]
        public void IconSettingsRoundTrip()
        {
            var read = VbeIconSettings.Read(new VbeIconSettings { Kind = VbeIconKind.File, Path = @"C:\a=b.ico", OwnTaskbarButton = false }.Write());
            Assert.AreEqual((VbeIconKind.File, @"C:\a=b.ico", false), (read.Kind, read.Path, read.OwnTaskbarButton));
            Assert.AreEqual(VbeIconKind.Rubberduck, VbeIconSettings.Read("").Kind);
        }
    }
}
