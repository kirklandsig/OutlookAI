using System.IO;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// Parses tool arguments without Json.NET's date detection, which turns
    /// "2026-05-01T04:00:00+00:00" into a local time and loses the offset.
    /// </summary>
    internal static class ToolArgsJson
    {
        public static JObject Parse(string argsJson)
        {
            using (var reader = new JsonTextReader(new StringReader(string.IsNullOrWhiteSpace(argsJson) ? "{}" : argsJson)))
            {
                reader.DateParseHandling = DateParseHandling.None;
                var args = JObject.Load(reader);
                while (reader.Read()) { } // rejects trailing text, like JObject.Parse
                return args;
            }
        }
    }
}
