using System;
using System.IO;
using System.Linq;
using System.Reflection;
using NUnit.Framework;
using Rubberduck.CodeTools;

namespace RubberduckTests.CodeTools
{
    [TestFixture, Category("CodeTools")]
    public class WorkerTests
    {
        private static WorkerClient Client() => new WorkerClient(Path.Combine(Path.GetDirectoryName(new Uri(Assembly.GetExecutingAssembly().CodeBase).LocalPath), "Rubberduck.Worker.exe"));

        [Test]
        public void AnswersAndEnds()
        {
            using (var client = Client())
            {
                Assert.AreEqual("pong", client.Run("ping").Result);
            }
        }

        [Test]
        public void FailureIsReported()
        {
            using (var client = Client())
            {
                var error = Assert.Throws<AggregateException>(() => client.Run("query", "Provider=Nothing.Like.This;Password=secret", "SELECT 1", "10").Wait());
                StringAssert.DoesNotContain("secret", error.ToString());
            }
        }

        [Test]
        public void FindsDuplicateCode()
        {
            var block = string.Join("\r\n", Enumerable.Range(1, 9).Select(i => "    x = x + " + i));
            using (var client = Client())
            {
                var reply = client.Run("duplicates", "A", "Sub A()\r\n" + block + "\r\nEnd Sub", "B", "Sub B()\r\n' other\r\n" + block + "\r\nEnd Sub\r\nSub C()").Result;
                StringAssert.StartsWith("1 duplicates", reply);
                StringAssert.Contains("A:2-11\tB:3-12\t10 lines", reply);
            }
        }
    }
}
