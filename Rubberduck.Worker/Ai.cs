using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using System.Web.Script.Serialization;

namespace Rubberduck.Worker
{
    /// <summary>One request to a chat service. The key only travels through the pipe and in the request; it is never stored or logged.</summary>
    internal static class Ai
    {
        /// <param name="a">service (claude or openai), address, model, key, system text, then the messages: user, assistant, user, ...</param>
        public static string Ask(string[] a)
        {
            bool claude = a[0] == "claude";
            string key = a[3];
            var json = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
            var messages = a.Skip(5).Select((text, i) => Message(i % 2 == 0 ? "user" : "assistant", text)).ToList();
            var body = new Dictionary<string, object> { ["model"] = a[2] };
            if (claude)
            {
                body["max_tokens"] = 16000;
                body["system"] = a[4];
            }
            else
            {
                messages.Insert(0, Message("system", a[4]));
            }
            body["messages"] = messages;

            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            var request = (HttpWebRequest)WebRequest.Create(a[1]);
            request.Method = "POST";
            request.ContentType = "application/json";
            request.AllowAutoRedirect = false; // the key goes to this address only
            request.Timeout = request.ReadWriteTimeout = 300000;
            if (claude)
            {
                request.Headers["x-api-key"] = key;
                request.Headers["anthropic-version"] = "2023-06-01";
            }
            else if (key.Length > 0)
            {
                request.Headers["Authorization"] = "Bearer " + key;
            }
            try
            {
                byte[] bytes = Encoding.UTF8.GetBytes(json.Serialize(body));
                using (var stream = request.GetRequestStream())
                {
                    stream.Write(bytes, 0, bytes.Length);
                }
                using (var response = (HttpWebResponse)request.GetResponse())
                {
                    if (response.StatusCode != HttpStatusCode.OK)
                    {
                        throw new InvalidOperationException("The service answered " + (int)response.StatusCode + " " + response.StatusDescription + ".");
                    }
                    var reply = (Dictionary<string, object>)json.DeserializeObject(Read(response));
                    return claude ? ClaudeText(reply) : OpenAiText(reply);
                }
            }
            catch (WebException exception)
            {
                string message = exception.Message;
                if (exception.Response is HttpWebResponse response)
                {
                    using (response)
                    {
                        message = (int)response.StatusCode + ": " + ErrorText(json, Read(response));
                    }
                }
                throw new InvalidOperationException(key.Length > 0 ? message.Replace(key, "***") : message);
            }
        }

        private static Dictionary<string, object> Message(string role, string text) => new Dictionary<string, object> { ["role"] = role, ["content"] = text };

        private static string Read(WebResponse response)
        {
            using (var reader = new StreamReader(response.GetResponseStream(), Encoding.UTF8))
            {
                return reader.ReadToEnd();
            }
        }

        private static string ErrorText(JavaScriptSerializer json, string body)
        {
            try
            {
                var error = ((Dictionary<string, object>)json.DeserializeObject(body))["error"];
                return error is Dictionary<string, object> details ? Convert.ToString(details["message"]) : Convert.ToString(error);
            }
            catch (Exception)
            {
                return body.Length > 300 ? body.Substring(0, 300) : body;
            }
        }

        private static string ClaudeText(Dictionary<string, object> reply)
        {
            string text = string.Concat(((object[])reply["content"]).Cast<Dictionary<string, object>>().Where(block => (string)block["type"] == "text").Select(block => (string)block["text"]));
            reply.TryGetValue("stop_reason", out var reason);
            return Checked(text, (string)reason == "max_tokens", (string)reason == "refusal");
        }

        private static string OpenAiText(Dictionary<string, object> reply)
        {
            var choice = (Dictionary<string, object>)((object[])reply["choices"])[0];
            choice.TryGetValue("finish_reason", out var reason);
            ((Dictionary<string, object>)choice["message"]).TryGetValue("content", out var text);
            return Checked(text as string ?? string.Empty, (string)reason == "length", (string)reason == "content_filter");
        }

        private static string Checked(string text, bool cut, bool refused)
        {
            if (refused || text.Length == 0) throw new InvalidOperationException(refused ? "The model declined to answer." : "The model gave an empty answer.");
            return cut ? text + "\n\n[The answer was cut off at the length limit.]" : text;
        }
    }
}
