
using System.Threading.Tasks;


    using System;
    using System.Collections.Generic;
    using System.IO;
    using System.Linq;
    using System.Text;
    using Newtonsoft.Json;
    using Newtonsoft.Json.Linq;
namespace SNBTransferTool
{
    public static class JsonToCsv
    {
        public static void Convert(string json, string outputCsvPath)
        {
           // var json = File.ReadAllText(inputJsonPath);
            var root = JObject.Parse(json);

            // 1. Get column definitions
            var cols = root["included"]
                .First(x => x["type"].ToString() == "columnDefinition")["attributes"]["cols"]
                .ToDictionary(
                    c => c["key"].ToString(),
                    c => c["title"].ToString()
                );

            // 2. Prepare CSV header
            var headers = cols.Values.ToList();

            using (var sw = new StreamWriter(outputCsvPath, false, new UTF8Encoding(true)))
            {
                sw.WriteLine(string.Join(",", headers.Select(EscapeCsv)));

                // 3. Iterate rows
                foreach (var row in root["data"])
                {
                    var cellMap = new Dictionary<string, string>();

                    foreach (var cell in row["attributes"]["cells"])
                    {
                        var key = cell["key"]?.ToString();
                        if (key == null || !cols.ContainsKey(key)) continue;

                        string value = "";

                        // Prefer display if available
                        if (cell["userName"] != null)
                        {
                            value = cell["userName"]?.ToString();

                        }
                        else
                        if (cell["display"] != null && !string.IsNullOrEmpty(cell["display"].ToString()))
                        {
                            value = cell["display"].ToString();
                        }
                        else if (cell["value"] != null)
                        {
                            if (cell["value"].Children().Count() > 0)
                            {
                                if (cell["value"]["userName"]! != null && cell["value"]["firstName"]! != null && cell["value"]["lastName"]! != null)
                                {
                                    var v = (JObject)cell["value"];
                                    value = v["firstName"]?.ToString() + " " + v["lastName"]?.ToString();

                                }
                            }
                            else
                                if (cell["value"].Type == JTokenType.Object)
                            {
                                // Example: user object
                                var v = (JObject)cell["value"];
                                value = v["alias"]?.ToString()
                                      ?? v["userName"]?.ToString()
                                      ?? v.ToString(Formatting.None);
                            }
                            else
                            {
                                value = cell["value"]?.ToString();
                            }
                        }

                        cellMap[key] = value ?? "";
                    }

                    // Fill row according to headers order
                    var rowValues = cols.Keys.Select(k => cellMap.ContainsKey(k) ? cellMap[k] : "");
                    sw.WriteLine(string.Join(",", rowValues.Select(EscapeCsv)));
                }
            }
        }

        private static string EscapeCsv(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            bool mustQuote = s.Contains(',') || s.Contains('"') || s.Contains('\n');
            if (mustQuote)
            {
                s = s.Replace("\"", "\"\"");
                return $"\"{s}\"";
            }
            return s;
        }
        /// <summary>
        /// Convert JSON (object or array) to CSV and save to a file.
        /// - Flattens nested objects using dot paths (e.g., user.name).
        /// - Arrays are joined with "; " or indexed (configurable).
        /// </summary>
        //public static void ConvertJsonToCsv(string json, string outputCsvPath,
        //    bool indexArrays = false, string arrayJoiner = "; ")
        //{
        //    if (string.IsNullOrWhiteSpace(json))
        //        throw new ArgumentException("JSON is empty.");

        //    var token = JToken.Parse(json);

        //    // Normalize to array of objects
        //    var rows = new List<Dictionary<string, string>>();
        //    if (token is JArray arr)
        //    {
        //        foreach (var item in arr)
        //            rows.Add(Flatten(item, indexArrays, arrayJoiner));
        //    }
        //    else if (token is JObject obj)
        //    {
        //        rows.Add(Flatten(obj, indexArrays, arrayJoiner));
        //    }
        //    else
        //    {
        //        // e.g., a primitive or array of primitives
        //        rows.Add(new Dictionary<string, string> { ["value"] = token.ToString() });
        //    }

        //    // Build stable header = union of keys across rows
        //    var header = rows.SelectMany(r => r.Keys).Distinct().OrderBy(k => k).ToList();

        //    using var sw = new StreamWriter(outputCsvPath, false, new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
        //    WriteCsvLine(sw, header);

        //    foreach (var row in rows)
        //    {
        //        var fields = header.Select(h => row.TryGetValue(h, out var v) ? v : string.Empty);
        //        WriteCsvLine(sw, fields);
        //    }
        //}

        /// <summary>Flatten any JToken into a flat dictionary of path -> string value.</summary>
        //private static Dictionary<string, string> Flatten(JToken token, bool indexArrays, string arrayJoiner, string prefix = "")
        //{
        //    var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        //    switch (token.Type)
        //    {
        //        case JTokenType.Object:
        //            {
        //                foreach (var prop in ((JObject)token).Properties())
        //                {
        //                    var path = string.IsNullOrEmpty(prefix) ? prop.Name : $"{prefix}.{prop.Name}";
        //                    foreach (var kv in Flatten(prop.Value, indexArrays, arrayJoiner, path))
        //                        dict[kv.Key] = kv.Value;
        //                }
        //                break;
        //            }
        //        case JTokenType.Array:
        //            {
        //                var arr = (JArray)token;
        //                if (indexArrays)
        //                {
        //                    for (int i = 0; i < arr.Count; i++)
        //                    {
        //                        var path = string.IsNullOrEmpty(prefix) ? $"[{i}]" : $"{prefix}[{i}]";
        //                        foreach (var kv in Flatten(arr[i], indexArrays, arrayJoiner, path))
        //                            dict[kv.Key] = kv.Value;
        //                    }
        //                }
        //                else
        //                {
        //                    // If array contains scalars, join them; otherwise join flattened JSON of items.
        //                    if (arr.All(a => a is JValue))
        //                    {
        //                        dict[prefix] = string.Join(arrayJoiner, arr.Select(a => AsScalar(a)));
        //                    }
        //                    else
        //                    {
        //                        dict[prefix] = string.Join(arrayJoiner, arr.Select(a => a is JValue ? AsScalar(a) : a.ToString(Formatting.None)));
        //                    }
        //                }
        //                break;
        //            }
        //        default:
        //            dict[prefix] = AsScalar(token);
        //            break;
        //    }
        //    return dict;
        //}

        //private static string AsScalar(JToken token)
        //{
        //    if (token is JValue v)
        //    {
        //        // Convert to invariant string; keep numbers/booleans readable.
        //        return v.Value switch
        //        {
        //            null => string.Empty,
        //            bool b => b ? "true" : "false",
        //            DateTime dt => dt.ToString("o"), // ISO 8601
        //            _ => Convert.ToString(v.Value, System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty
        //        };
        //    }
        //    return token.ToString(Formatting.None);
        //}

        // CSV writer with RFC4180-ish quoting
        private static void WriteCsvLine(StreamWriter sw, IEnumerable<string> fields)
        {
            var escaped = fields.Select(EscapeCsv);
            sw.WriteLine(string.Join(",", escaped));
        }

        //private static string EscapeCsv(string? s)
        //{
        //    if (s is null) return "";
        //    bool mustQuote = s.Contains(',') || s.Contains('"') || s.Contains('\n') || s.Contains('\r');
        //    if (mustQuote)
        //    {
        //        s = s.Replace("\"", "\"\"");
        //        return $"\"{s}\"";
        //    }
        //    return s;
        //}
    }
}
