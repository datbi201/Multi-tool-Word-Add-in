// ============================================================================
//  AiClient.cs - Kết nối AI trực tuyến đa nhà cung cấp (OpenAI, Anthropic, Gemini),
//                theo dõi token phiên làm việc và hỗ trợ kiểm thử giả lập (Rev0.9.3)
// ============================================================================
using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace TroLyKyThuat
{
    /// <summary>Phản hồi HTTP trừu tượng để tách biệt lớp mạng khỏi logic kiểm thử.</summary>
    public sealed class AiHttpResponse
    {
        public int StatusCode;
        public string Body;
        public string Error;
    }

    /// <summary>Giao diện gửi yêu cầu HTTP (có thể thay thế bằng bản giả lập khi chạy unit test).</summary>
    public interface IAiTransport
    {
        AiHttpResponse Send(string method, string url, Dictionary<string, string> headers, string jsonBody, int timeoutMs);
    }

    /// <summary>Triển khai HTTP mặc định trên .NET Framework 4.x với TLS 1.2 và timeout rõ ràng.</summary>
    public sealed class HttpWebTransport : IAiTransport
    {
        public AiHttpResponse Send(string method, string url, Dictionary<string, string> headers, string jsonBody, int timeoutMs)
        {
            var res = new AiHttpResponse();
            try
            {
                // Bắt buộc bật TLS 1.2 trên .NET 4.x để kết nối Anthropic/OpenAI/Gemini
                try { ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072; }
                catch { }

                var req = (HttpWebRequest)WebRequest.Create(url);
                req.Method = method;
                req.Timeout = timeoutMs;
                req.ReadWriteTimeout = timeoutMs;
                req.AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate;
                try { req.ServicePoint.Expect100Continue = false; } catch { }
                req.Accept = "application/json";
                // Rev0.9.6.5: nhiều cổng third party (sau Cloudflare/WAF) chặn yêu cầu không có User-Agent
                req.UserAgent = "TroLyKyThuat-WordAddin/0.9 (+https://github.com/datbi201/Multi-tool-Word-Add-in)";
                if (headers != null)
                {
                    foreach (var kv in headers) req.Headers[kv.Key] = kv.Value;
                }
                if (jsonBody != null && method != "GET")
                {
                    req.ContentType = "application/json; charset=utf-8";
                    byte[] bytes = Encoding.UTF8.GetBytes(jsonBody);
                    req.ContentLength = bytes.Length;
                    using (Stream s = req.GetRequestStream()) s.Write(bytes, 0, bytes.Length);
                }
                using (var resp = (HttpWebResponse)req.GetResponse())
                using (var sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                {
                    res.StatusCode = (int)resp.StatusCode;
                    res.Body = sr.ReadToEnd();
                }
            }
            catch (WebException wex)
            {
                if (wex.Response != null)
                {
                    try
                    {
                        using (var hr = (HttpWebResponse)wex.Response)
                        using (var sr = new StreamReader(hr.GetResponseStream(), Encoding.UTF8))
                        {
                            res.StatusCode = (int)hr.StatusCode;
                            res.Body = sr.ReadToEnd();
                        }
                    }
                    catch { }
                }
                if (wex.Status == WebExceptionStatus.Timeout)
                    res.Error = "Hết thời gian chờ kết nối AI (" + (timeoutMs / 1000) + " giây).";
                else if (res.StatusCode == 401 || res.StatusCode == 403)
                    res.Error = "Khóa API không hợp lệ hoặc không đủ quyền truy cập (HTTP " + res.StatusCode + ").";
                else if (res.StatusCode == 429)
                    res.Error = "Vượt giới hạn tốc độ hoặc hết hạn mức sử dụng (HTTP 429).";
                else
                    res.Error = "Lỗi kết nối máy chủ AI: " + wex.Message;
            }
            catch (Exception ex)
            {
                res.Error = "Không gọi được API AI: " + ex.Message;
            }
            return res;
        }
    }

    /// <summary>Bộ đếm token vào/ra trong bộ nhớ cho phiên Word hiện tại (tự reset khi khởi động lại Word).</summary>
    public static class AiSessionUsage
    {
        static readonly object Sync = new object();
        static long tokensIn;
        static long tokensOut;

        public static event Action Changed;

        public static long TokensIn { get { lock (Sync) return tokensIn; } }
        public static long TokensOut { get { lock (Sync) return tokensOut; } }
        public static long TotalTokens { get { lock (Sync) return tokensIn + tokensOut; } }

        public static void Add(int inputTokens, int outputTokens)
        {
            if (inputTokens < 0) inputTokens = 0;
            if (outputTokens < 0) outputTokens = 0;
            lock (Sync)
            {
                tokensIn += inputTokens;
                tokensOut += outputTokens;
            }
            Action h = Changed;
            if (h != null) { try { h(); } catch { } }
        }

        public static void Reset()
        {
            lock (Sync)
            {
                tokensIn = 0;
                tokensOut = 0;
            }
            Action h = Changed;
            if (h != null) { try { h(); } catch { } }
        }

        public static string FormatFooter()
        {
            long i, o;
            lock (Sync) { i = tokensIn; o = tokensOut; }
            return "Token AI trong phiên: vào " + i.ToString("N0", CultureInfo.InvariantCulture)
                 + " / ra " + o.ToString("N0", CultureInfo.InvariantCulture)
                 + " (tổng " + (i + o).ToString("N0", CultureInfo.InvariantCulture) + ")";
        }
    }

    public sealed class AiModelListResult
    {
        public bool Ok;
        public string Provider = "";
        public string BaseUrl = "";
        public List<string> Models = new List<string>();
        public string Error = "";
    }

    public sealed class AiChatResult
    {
        public bool Ok;
        public string Provider = "";
        public string BaseUrl = "";
        public string Model = "";
        public string Text = "";
        public int TokensIn;
        public int TokensOut;
        public string Error = "";
    }

    /// <summary>Trình phân tích/tạo JSON gọn nhẹ cho C# 5, không phụ thuộc thư viện ngoài.</summary>
    public static class MiniJson
    {
        public static object Parse(string json)
        {
            if (string.IsNullOrEmpty(json)) return null;
            int idx = 0;
            return ParseValue(json, ref idx);
        }

        internal static object ParseStrict(string json)
        {
            int index = 0;
            ValidateValue(json, ref index, 0);
            SkipWs(json, ref index);
            if (index != json.Length) throw new FormatException();
            return Parse(json);
        }

        static readonly Regex JsonPrimitive = new Regex(
            @"\G(?:true|false|null|-?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?(?:[eE][+-]?[0-9]+)?)");

        static void ValidateValue(string json, ref int index, int depth)
        {
            if (depth > 12) throw new FormatException();
            SkipWs(json, ref index);
            if (index >= json.Length) throw new FormatException();
            char token = json[index];
            if (token == '"') { ValidateString(json, ref index); return; }
            if (token != '{' && token != '[')
            {
                Match primitive = JsonPrimitive.Match(json, index);
                if (!primitive.Success) throw new FormatException();
                index += primitive.Length;
                return;
            }
            index++;
            bool obj = token == '{';
            char close = obj ? '}' : ']';
            SkipWs(json, ref index);
            if (index < json.Length && json[index] == close) { index++; return; }
            var keys = new HashSet<string>(StringComparer.Ordinal);
            while (index < json.Length)
            {
                SkipWs(json, ref index);
                if (obj)
                {
                    int keyAt = index;
                    ValidateString(json, ref index);
                    if (!keys.Add(ParseString(json, ref keyAt))) throw new FormatException();
                    SkipWs(json, ref index);
                    if (index == json.Length || json[index++] != ':') throw new FormatException();
                }
                ValidateValue(json, ref index, depth + 1);
                SkipWs(json, ref index);
                if (index == json.Length) break;
                char separator = json[index++];
                if (separator == close) return;
                if (separator != ',') break;
            }
            throw new FormatException();
        }

        static void ValidateString(string json, ref int index)
        {
            if (index >= json.Length || json[index++] != '"') throw new FormatException();
            while (index < json.Length)
            {
                char ch = json[index++];
                if (ch == '"') return;
                if (ch < ' ') throw new FormatException();
                if (ch != '\\') continue;
                if (index == json.Length) break;
                ch = json[index++];
                if (ch == 'u')
                {
                    for (int i = 0; i < 4; i++)
                        if (index == json.Length || !Uri.IsHexDigit(json[index++])) throw new FormatException();
                }
                else if ("\"\\/bfnrt".IndexOf(ch) < 0) throw new FormatException();
            }
            throw new FormatException();
        }

        public static Dictionary<string, object> AsDict(object o) { return o as Dictionary<string, object>; }
        public static List<object> AsList(object o) { return o as List<object>; }

        public static string GetStr(Dictionary<string, object> d, string k)
        {
            object v;
            if (d == null || !d.TryGetValue(k, out v) || v == null) return "";
            return v.ToString();
        }

        public static int GetInt(Dictionary<string, object> d, string k)
        {
            object v;
            if (d == null || !d.TryGetValue(k, out v) || v == null) return 0;
            try { return Convert.ToInt32(v, CultureInfo.InvariantCulture); }
            catch { return 0; }
        }

        public static string Stringify(object val)
        {
            var sb = new StringBuilder();
            WriteVal(sb, val);
            return sb.ToString();
        }

        static void WriteVal(StringBuilder sb, object val)
        {
            if (val == null) { sb.Append("null"); return; }
            if (val is bool) { sb.Append(((bool)val) ? "true" : "false"); return; }
            if (val is int || val is long) { sb.Append(Convert.ToString(val, CultureInfo.InvariantCulture)); return; }
            if (val is float || val is double || val is decimal)
            {
                sb.Append(Convert.ToDouble(val, CultureInfo.InvariantCulture).ToString("0.######", CultureInfo.InvariantCulture));
                return;
            }
            if (val is string) { WriteStr(sb, (string)val); return; }
            var dict = val as IDictionary;
            if (dict != null)
            {
                sb.Append('{');
                bool first = true;
                foreach (DictionaryEntry de in dict)
                {
                    if (!first) sb.Append(',');
                    first = false;
                    WriteStr(sb, de.Key == null ? "" : de.Key.ToString());
                    sb.Append(':');
                    WriteVal(sb, de.Value);
                }
                sb.Append('}');
                return;
            }
            var list = val as IEnumerable;
            if (list != null)
            {
                sb.Append('[');
                bool first = true;
                foreach (object item in list)
                {
                    if (!first) sb.Append(',');
                    first = false;
                    WriteVal(sb, item);
                }
                sb.Append(']');
                return;
            }
            WriteStr(sb, val.ToString());
        }

        static void WriteStr(StringBuilder sb, string s)
        {
            sb.Append('"');
            foreach (char c in s)
            {
                if (c == '"') sb.Append("\\\"");
                else if (c == '\\') sb.Append("\\\\");
                else if (c == '\b') sb.Append("\\b");
                else if (c == '\f') sb.Append("\\f");
                else if (c == '\n') sb.Append("\\n");
                else if (c == '\r') sb.Append("\\r");
                else if (c == '\t') sb.Append("\\t");
                else if (c < ' ') sb.Append("\\u" + ((int)c).ToString("x4"));
                else sb.Append(c);
            }
            sb.Append('"');
        }

        static void SkipWs(string s, ref int i)
        {
            while (i < s.Length && char.IsWhiteSpace(s[i])) i++;
        }

        static object ParseValue(string s, ref int i)
        {
            SkipWs(s, ref i);
            if (i >= s.Length) return null;
            char c = s[i];
            if (c == '{') return ParseObject(s, ref i);
            if (c == '[') return ParseArray(s, ref i);
            if (c == '"') return ParseString(s, ref i);
            if (c == 't' && i + 4 <= s.Length && s.Substring(i, 4) == "true") { i += 4; return true; }
            if (c == 'f' && i + 5 <= s.Length && s.Substring(i, 5) == "false") { i += 5; return false; }
            if (c == 'n' && i + 4 <= s.Length && s.Substring(i, 4) == "null") { i += 4; return null; }
            return ParseNumber(s, ref i);
        }

        static Dictionary<string, object> ParseObject(string s, ref int i)
        {
            var d = new Dictionary<string, object>(StringComparer.Ordinal);
            i++; // '{'
            while (i < s.Length)
            {
                SkipWs(s, ref i);
                if (i >= s.Length) break;
                if (s[i] == '}') { i++; return d; }
                string key = ParseString(s, ref i);
                SkipWs(s, ref i);
                if (i < s.Length && s[i] == ':') i++;
                d[key] = ParseValue(s, ref i);
                SkipWs(s, ref i);
                if (i < s.Length && s[i] == ',') i++;
            }
            return d;
        }

        static List<object> ParseArray(string s, ref int i)
        {
            var l = new List<object>();
            i++; // '['
            while (i < s.Length)
            {
                SkipWs(s, ref i);
                if (i >= s.Length) break;
                if (s[i] == ']') { i++; return l; }
                l.Add(ParseValue(s, ref i));
                SkipWs(s, ref i);
                if (i < s.Length && s[i] == ',') i++;
            }
            return l;
        }

        static string ParseString(string s, ref int i)
        {
            if (i >= s.Length || s[i] != '"') return "";
            i++;
            var sb = new StringBuilder();
            while (i < s.Length)
            {
                char c = s[i++];
                if (c == '"') return sb.ToString();
                if (c == '\\' && i < s.Length)
                {
                    char e = s[i++];
                    if (e == '"' || e == '\\' || e == '/') sb.Append(e);
                    else if (e == 'b') sb.Append('\b');
                    else if (e == 'f') sb.Append('\f');
                    else if (e == 'n') sb.Append('\n');
                    else if (e == 'r') sb.Append('\r');
                    else if (e == 't') sb.Append('\t');
                    else if (e == 'u' && i + 4 <= s.Length)
                    {
                        int hex;
                        if (int.TryParse(s.Substring(i, 4), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out hex))
                            sb.Append((char)hex);
                        i += 4;
                    }
                }
                else sb.Append(c);
            }
            return sb.ToString();
        }

        static object ParseNumber(string s, ref int i)
        {
            int start = i;
            if (i < s.Length && s[i] == '-') i++;
            while (i < s.Length && (char.IsDigit(s[i]) || s[i] == '.' || s[i] == 'e' || s[i] == 'E' || s[i] == '+' || s[i] == '-'))
                i++;
            string raw = s.Substring(start, i - start);
            if (raw.IndexOf('.') >= 0 || raw.IndexOf('e') >= 0 || raw.IndexOf('E') >= 0)
            {
                double dv;
                if (double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out dv)) return dv;
            }
            else
            {
                long lv;
                if (long.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out lv)) return lv;
            }
            return 0L;
        }
    }

    /// <summary>Client gọi AI trực tuyến đa nhà cung cấp (OpenAI-compatible, Nvidia NIM, Groq, OpenRouter, Gemini, Claude, DeepL...) với nhận dạng khóa tự động.</summary>
    public static class AiClient
    {
        public const int DefaultTimeoutMs = 30000;
        public const int ProbeTimeoutMs = 8000;
        public const int MaxRewriteWords = 500;
        public static IAiTransport Transport = new HttpWebTransport();

        static AiClient()
        {
            try { ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072; } catch { }
            try { if (ServicePointManager.DefaultConnectionLimit < 16) ServicePointManager.DefaultConnectionLimit = 16; } catch { }
        }

        sealed class ProviderSpec
        {
            public readonly string Id, Display, BaseUrl, ModelsUrl, ChatUrl;
            public readonly string[] Prefixes;
            public readonly bool TranslateOnly;
            public ProviderSpec(string id, string display, string baseUrl, string[] prefixes, bool translateOnly = false, string modelsUrl = null, string chatUrl = null)
            {
                Id = id; Display = display; BaseUrl = baseUrl; Prefixes = prefixes ?? new string[0];
                TranslateOnly = translateOnly; ModelsUrl = modelsUrl; ChatUrl = chatUrl;
            }
        }

        static readonly ProviderSpec[] Specs = new[]
        {
            new ProviderSpec("anthropic", "Anthropic Claude", "https://api.anthropic.com/v1", new[] { "sk-ant-" }),
            new ProviderSpec("openrouter", "OpenRouter", "https://openrouter.ai/api/v1", new[] { "sk-or-v1-", "sk-or-" }),
            new ProviderSpec("nvidia", "Nvidia NIM", "https://integrate.api.nvidia.com/v1", new[] { "nvapi-" }),
            new ProviderSpec("groq", "Groq", "https://api.groq.com/openai/v1", new[] { "gsk_" }),
            new ProviderSpec("cerebras", "Cerebras", "https://api.cerebras.ai/v1", new[] { "csk-" }),
            new ProviderSpec("xai", "xAI (Grok)", "https://api.x.ai/v1", new[] { "xai-" }),
            new ProviderSpec("fireworks", "Fireworks AI", "https://api.fireworks.ai/inference/v1", new[] { "fw_" }),
            new ProviderSpec("together", "Together AI", "https://api.together.xyz/v1", new[] { "tgp_v1_" }),
            new ProviderSpec("github", "GitHub Models", "https://models.github.ai/inference", new[] { "github_pat_", "ghp_" }, false, "https://models.github.ai/catalog/models", "https://models.github.ai/inference/chat/completions"),
            new ProviderSpec("gemini", "Google Gemini", "https://generativelanguage.googleapis.com/v1beta", new[] { "AIza" }),
            new ProviderSpec("openai", "OpenAI", "https://api.openai.com/v1", new[] { "sk-proj-", "sk-svcacct-", "sk-" }),
            new ProviderSpec("deepseek", "DeepSeek", "https://api.deepseek.com/v1", new string[0]),
            new ProviderSpec("moonshot", "Moonshot (Kimi)", "https://api.moonshot.ai/v1", new string[0]),
            new ProviderSpec("mistral", "Mistral AI", "https://api.mistral.ai/v1", new string[0]),
            new ProviderSpec("sambanova", "SambaNova", "https://api.sambanova.ai/v1", new string[0]),
            new ProviderSpec("deepl-free", "DeepL Free (Chỉ dịch)", "https://api-free.deepl.com/v2", new string[0], true),
            new ProviderSpec("deepl-pro", "DeepL Pro (Chỉ dịch)", "https://api.deepl.com/v2", new string[0], true),
            new ProviderSpec("openai-compat", "OpenAI-compatible", "", new string[0])
        };

        static ProviderSpec FindSpec(string id)
        {
            foreach (var s in Specs) if (string.Equals(s.Id, id, StringComparison.OrdinalIgnoreCase)) return s;
            return null;
        }

        public static bool IsTranslateOnlyProvider(string provider)
        {
            var s = FindSpec(provider);
            return s != null && s.TranslateOnly;
        }

        /// <summary>Tách cú pháp custom endpoint dạng "https://host/v1|key" hoặc chỉ URL nội bộ (Ollama/LM Studio).</summary>
        public static void ParseKeyInput(string rawInput, out string cleanKey, out string customBaseUrl)
        {
            customBaseUrl = "";
            cleanKey = "";
            string raw = (rawInput ?? "").Trim().Trim(new[] { '"', '\'', '`', (char)0x201C, (char)0x201D });
            int pipe = raw.IndexOf('|');
            if (pipe > 0)
            {
                string left = raw.Substring(0, pipe).Trim();
                if (left.StartsWith("http://", StringComparison.OrdinalIgnoreCase) || left.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
                {
                    customBaseUrl = NormalizeBaseUrl(left);
                    cleanKey = NormalizeKey(raw.Substring(pipe + 1));
                    return;
                }
            }
            if (raw.StartsWith("http://", StringComparison.OrdinalIgnoreCase) || raw.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                customBaseUrl = NormalizeBaseUrl(raw);
                cleanKey = "";
                return;
            }
            cleanKey = NormalizeKey(raw);
        }

        public static string NormalizeBaseUrl(string url)
        {
            string u = (url ?? "").Trim().TrimEnd('/');
            foreach (string suf in new[] { "/chat/completions", "/models", "/messages" })
            {
                if (u.EndsWith(suf, StringComparison.OrdinalIgnoreCase))
                {
                    u = u.Substring(0, u.Length - suf.Length).TrimEnd('/');
                    break;
                }
            }
            return u;
        }

        /// <summary>Tự nhận dạng nhà cung cấp dựa vào tiền tố hoặc hậu tố đặc trưng của khóa API.</summary>
        public static string DetectProvider(string apiKey)
        {
            string k, customUrl;
            ParseKeyInput(apiKey, out k, out customUrl);
            if (customUrl.Length > 0) return "openai-compat";
            if (k.Length < 12) return "";
            foreach (var s in Specs)
            {
                foreach (string p in s.Prefixes)
                    if (k.StartsWith(p, StringComparison.Ordinal)) return s.Id;
            }
            if (k.EndsWith(":fx", StringComparison.OrdinalIgnoreCase) && k.Length >= 20) return "deepl-free";
            return "";
        }

        /// <summary>Rev0.9.6.2+: làm sạch khóa dán vào: bỏ khoảng trắng, xuống dòng, ký tự ẩn (zero-width, BOM, NBSP),
        /// dấu nháy bao quanh và tiền tố kiểu "GEMINI_API_KEY=" hoặc "Bearer ".</summary>
        public static string NormalizeKey(string apiKey)
        {
            var sb = new StringBuilder();
            foreach (char c in apiKey ?? "")
            {
                if (char.IsWhiteSpace(c) || char.IsControl(c)) continue;
                if ("\u200B\u200C\u200D\u2060\uFEFF\u00A0\u00AD".IndexOf(c) >= 0) continue;
                sb.Append(c);
            }
            string k = sb.ToString();
            if (k.StartsWith("Bearer", StringComparison.OrdinalIgnoreCase) && k.Length > 6 && !k.StartsWith("Bearer-", StringComparison.OrdinalIgnoreCase))
                k = k.Substring(6);
            if (!k.StartsWith("http://", StringComparison.OrdinalIgnoreCase) && !k.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                var m = Regex.Match(k, @"^[A-Za-z_][A-Za-z0-9_]*=(.+)$");
                if (m.Success) k = m.Groups[1].Value;
            }
            k = k.Trim(new[] { '"', '\'', '`', ';', ',', (char)0x201C, (char)0x201D, (char)0x2018, (char)0x2019 });
            return k;
        }

        static readonly Dictionary<string, Tuple<string, string>> learned = new Dictionary<string, Tuple<string, string>>();

        internal static string LearnedProvider(string key)
        {
            lock (learned) { Tuple<string, string> p; return learned.TryGetValue(key ?? "", out p) ? p.Item1 : ""; }
        }

        internal static string LearnedBaseUrl(string key)
        {
            lock (learned) { Tuple<string, string> p; return learned.TryGetValue(key ?? "", out p) ? p.Item2 : ""; }
        }

        internal static void Learn(string key, string provider, string baseUrl)
        {
            if (string.IsNullOrEmpty(provider)) return;
            lock (learned) learned[key ?? ""] = Tuple.Create(provider, baseUrl ?? "");
        }

        /// <summary>Đoán nhà cung cấp theo tên model đã chọn (gemini-*, claude-*, gpt-*/o1.../chatgpt-*).</summary>
        public static string ProviderForModel(string model)
        {
            string m = (model ?? "").Trim().ToLowerInvariant();
            if (m.StartsWith("models/")) m = m.Substring(7);
            if (m == "deepl-translate") return "deepl-pro";
            if (m.StartsWith("gemini") || m.StartsWith("gemma") || m.StartsWith("learnlm")) return "gemini";
            if (m.StartsWith("claude")) return "anthropic";
            if (m.StartsWith("gpt-") || m.StartsWith("chatgpt") || Regex.IsMatch(m, @"^o\d")) return "openai";
            return "";
        }

        /// <summary>Nhà cung cấp cho một lời gọi: ưu tiên giá trị đã lưu, rồi custom URL, khóa đã dò trong phiên, tiền tố khóa, rồi tên model.</summary>
        public static string ResolveProvider(string apiKey, string model)
        {
            string b;
            return ResolveProviderAndBase(apiKey, "", "", model, out b);
        }

        /// <summary>Rev0.9.6.5: nhà cung cấp có tiền tố khóa cố định (OpenRouter sk-or-, Groq gsk_, Nvidia nvapi-...) chỉ nhận khóa khớp tiền tố.
        /// Nhà cung cấp không có tiền tố (DeepSeek, Mistral, custom...) thì không ràng buộc.</summary>
        static bool KeyMatchesSpec(string key, ProviderSpec spec)
        {
            if (spec == null || spec.Prefixes.Length == 0) return true;
            foreach (string p in spec.Prefixes)
                if ((key ?? "").StartsWith(p, StringComparison.Ordinal)) return true;
            return false;
        }

        public static string ResolveProviderAndBase(string apiKey, string savedProvider, string savedBaseUrl, string model, out string effectiveBaseUrl)
        {
            string k, customUrl;
            ParseKeyInput(apiKey, out k, out customUrl);
            effectiveBaseUrl = NormalizeBaseUrl(savedBaseUrl);

            if (customUrl.Length > 0)
            {
                effectiveBaseUrl = customUrl;
                return "openai-compat";
            }
            if (!string.IsNullOrWhiteSpace(savedProvider))
            {
                var spec = FindSpec(savedProvider.Trim());
                // Rev0.9.6.5: nhà cung cấp đã lưu/dò nhầm (ví dụ khóa cổng third party bị gán OpenRouter): khóa chính chủ của
                // nhà cung cấp có tiền tố cố định thì phải khớp tiền tố; không khớp và không có URL riêng thì bỏ qua giá trị đã lưu.
                if (spec != null && !KeyMatchesSpec(k, spec)
                    && (effectiveBaseUrl.Length == 0 || string.Equals(effectiveBaseUrl, spec.BaseUrl, StringComparison.OrdinalIgnoreCase)))
                    spec = null;
                if (spec != null)
                {
                    if (effectiveBaseUrl.Length == 0) effectiveBaseUrl = spec.BaseUrl;
                    return spec.Id;
                }
            }
            if (k.Length >= 12)
            {
                string lp = LearnedProvider(k);
                var lspec = FindSpec(lp);
                if (lspec != null && !KeyMatchesSpec(k, lspec) && (LearnedBaseUrl(k).Length == 0 || string.Equals(LearnedBaseUrl(k), lspec.BaseUrl, StringComparison.OrdinalIgnoreCase)))
                    lp = "";
                if (lp.Length > 0)
                {
                    if (effectiveBaseUrl.Length == 0) effectiveBaseUrl = LearnedBaseUrl(k);
                    if (effectiveBaseUrl.Length == 0) { var sp = FindSpec(lp); if (sp != null) effectiveBaseUrl = sp.BaseUrl; }
                    return lp;
                }
            }
            string p = DetectProvider(apiKey);
            if (p.Length == 0 && k.Length >= 12) p = ProviderForModel(model);
            if (p.Length > 0 && effectiveBaseUrl.Length == 0)
            {
                var sp = FindSpec(p);
                if (sp != null) effectiveBaseUrl = sp.BaseUrl;
            }
            return p;
        }

        public static string ProviderDisplayName(string provider)
        {
            var s = FindSpec(provider);
            if (s != null) return s.Display;
            return "Chưa nhận dạng";
        }

        /// <summary>Ẩn khóa API nếu có lỡ xuất hiện trong thông báo lỗi hay URL.</summary>
        public static string Redact(string text, string apiKey)
        {
            string s = text ?? "";
            if (!string.IsNullOrEmpty(apiKey) && apiKey.Length >= 6)
                s = s.Replace(apiKey, Secret.Mask(apiKey));
            return s;
        }

        /// <summary>Kiểm tra tham số temperature [0.0..2.0] và số token đầu ra tối đa [64..8192].</summary>
        public static bool ValidateParams(double temp, int maxTokens, out string error)
        {
            error = "";
            if (double.IsNaN(temp) || double.IsInfinity(temp) || temp < 0.0 || temp > 2.0)
            {
                error = "Temperature phải nằm trong khoảng 0.0 đến 2.0.";
                return false;
            }
            if (maxTokens < 64 || maxTokens > 8192)
            {
                error = "Số token đầu ra tối đa phải nằm trong khoảng 64 đến 8192.";
                return false;
            }
            return true;
        }

        /// <summary>Đếm số từ theo quy chuẩn phân tách khoảng trắng cho giới hạn 500 từ khi viết lại.</summary>
        public static int CountWords(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return 0;
            int n = 0;
            foreach (string w in Regex.Split(text.Trim(), @"[\s\u00A0\r\n\t]+"))
                if (w.Length > 0 && w.Any(char.IsLetterOrDigit)) n++;
            return n;
        }

        static int ProbeTimeout { get { return Transport is HttpWebTransport ? ProbeTimeoutMs : DefaultTimeoutMs; } }

        static string GetModelsUrl(ProviderSpec spec, string customBase)
        {
            string b = !string.IsNullOrEmpty(customBase) ? customBase : (spec != null ? spec.BaseUrl : "");
            if (spec != null && !string.IsNullOrEmpty(spec.ModelsUrl) && string.IsNullOrEmpty(customBase)) return spec.ModelsUrl;
            if (spec != null && spec.TranslateOnly) return b + "/usage";
            return b + "/models";
        }

        static string GetChatUrl(ProviderSpec spec, string customBase)
        {
            string b = !string.IsNullOrEmpty(customBase) ? customBase : (spec != null ? spec.BaseUrl : "");
            if (spec != null && !string.IsNullOrEmpty(spec.ChatUrl) && string.IsNullOrEmpty(customBase)) return spec.ChatUrl;
            return b + "/chat/completions";
        }

        static readonly string[] NonChatModelTokens = new[]
        {
            "embed", "bge-", "e5-", "rerank", "whisper", "tts", "-audio", "/audio", "speech", "transcribe",
            "realtime", "dall-e", "imagen", "flux", "sdxl", "diffusion", "ocr", "guard", "shield",
            "moderation", "safety", "reward", "deplot", "paligemma", "nemoretriever", "corrdiff",
            "alphafold", "boltz", "diffdock", "genmol", "molmim", "cuopt", "fourcastnet", "vista3d"
        };

        static bool IsNonChatModel(string id)
        {
            string lo = (id ?? "").ToLowerInvariant();
            foreach (string t in NonChatModelTokens) if (lo.Contains(t)) return true;
            return false;
        }

        const string GatewayHint = "Nếu khóa này của cổng trung gian (third party) thì nhập kèm địa chỉ cổng theo dạng https://địa-chỉ-cổng/v1|khóa.";

        /// <summary>Rev0.9.6.5: URL tùy chỉnh dán thiếu "/v1" (cổng third party thường đặt API ở /v1) thì thử thêm "/v1".</summary>
        static string WithV1(string baseUrl)
        {
            string b = (baseUrl ?? "").TrimEnd('/');
            if (b.Length == 0 || Regex.IsMatch(b, @"/v\d+(beta)?$", RegexOptions.IgnoreCase)) return "";
            return b + "/v1";
        }

        static readonly Regex UuidRe =new Regex(@"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$");

        /// <summary>Nhận dạng nhà cung cấp và truy vấn danh sách model khả dụng.</summary>
        public static AiModelListResult ListModels(string apiKey)
        {
            return ListModels(apiKey, "", "");
        }

        public static AiModelListResult ListModels(string apiKey, string providerHint, string baseUrlHint)
        {
            string k, customBase;
            ParseKeyInput(apiKey, out k, out customBase);
            if (customBase.Length == 0 && !string.IsNullOrWhiteSpace(baseUrlHint)) customBase = NormalizeBaseUrl(baseUrlHint);
            if (customBase.Length > 0)
            {
                string hp = string.IsNullOrWhiteSpace(providerHint) ? "openai-compat" : providerHint.Trim();
                AiModelListResult cr = ListModelsFor(k, hp, customBase, DefaultTimeoutMs);
                if (!cr.Ok && WithV1(customBase).Length > 0)
                {
                    AiModelListResult cr2 = ListModelsFor(k, hp, WithV1(customBase), DefaultTimeoutMs);
                    if (cr2.Ok) cr = cr2;
                }
                if (cr.Ok) Learn(k, cr.Provider, cr.BaseUrl);
                return cr;
            }
            if (k.Length < 12)
                return new AiModelListResult { Error = "Khóa API quá ngắn (" + k.Length + " ký tự). Hãy dán lại đủ khóa." };

            if (!string.IsNullOrWhiteSpace(providerHint) && KeyMatchesSpec(k, FindSpec(providerHint.Trim())))
            {
                AiModelListResult hr = ListModelsFor(k, providerHint.Trim(), "", DefaultTimeoutMs);
                if (hr.Ok) { Learn(k, hr.Provider, hr.BaseUrl); return hr; }
            }

            string prov = DetectProvider(k);
            if (prov == "openai" && !k.StartsWith("sk-proj-", StringComparison.Ordinal) && !k.StartsWith("sk-svcacct-", StringComparison.Ordinal))
            {
                // Rev0.9.6.5: bỏ OpenRouter khỏi danh sách dò (khóa OpenRouter thật luôn bắt đầu bằng sk-or-, và /models của họ công khai nên luôn "thành công")
                var skCandidates = new[] { "openai", "deepseek", "moonshot" };
                if (Transport is HttpWebTransport)
                {
                    var errsSk = new List<string>();
                    AiModelListResult skHit = ProbeMany(k, skCandidates, errsSk);
                    if (skHit != null && skHit.Ok) { Learn(k, skHit.Provider, skHit.BaseUrl); return skHit; }
                    return new AiModelListResult
                    {
                        Error = "Khóa dạng sk-... không hợp lệ với OpenAI/DeepSeek/Moonshot. " + string.Join(" | ", errsSk.ToArray()) + " " + GatewayHint
                    };
                }
                AiModelListResult oai = ListModelsFor(k, "openai", "", ProbeTimeout);
                if (oai.Ok) { Learn(k, oai.Provider, oai.BaseUrl); return oai; }
                AiModelListResult alt = ProbeMany(k, new[] { "deepseek", "moonshot" }, null);
                if (alt != null && alt.Ok) { Learn(k, alt.Provider, alt.BaseUrl); return alt; }
                oai.Error = (oai.Error ?? "") + " " + GatewayHint;
                return oai;
            }
            if (prov.Length > 0)
            {
                AiModelListResult dr = ListModelsFor(k, prov, "", DefaultTimeoutMs);
                if (dr.Ok) Learn(k, dr.Provider, dr.BaseUrl);
                return dr;
            }

            // Rev0.9.6.4: chạy thực tế dò song song cả Gemini lẫn các dịch vụ không cố định tiền tố và trả về ngay khi nhà cung cấp đầu tiên phản hồi Ok
            var errs = new List<string>();
            if (Transport is HttpWebTransport)
            {
                var allUnknown = new List<string> { "gemini", "mistral", "sambanova", "openai", "anthropic" };
                if (UuidRe.IsMatch(k)) allUnknown.Add("deepl-pro");
                AiModelListResult hit = ProbeMany(k, allUnknown.ToArray(), errs);
                if (hit != null && hit.Ok) { Learn(k, hit.Provider, hit.BaseUrl); return hit; }
            }
            else
            {
                AiModelListResult gem = ListModelsFor(k, "gemini", "", ProbeTimeout);
                if (gem.Ok) { Learn(k, "gemini", gem.BaseUrl); return gem; }
                errs.Add(ProviderDisplayName("gemini") + ": " + gem.Error);

                var rest = new List<string> { "mistral", "sambanova", "openai", "anthropic" };
                if (UuidRe.IsMatch(k)) rest.Add("deepl-pro");
                AiModelListResult found = ProbeMany(k, rest.ToArray(), errs);
                if (found != null && found.Ok) { Learn(k, found.Provider, found.BaseUrl); return found; }
            }

            return new AiModelListResult
            {
                Error = "Khóa có dạng lạ (" + k.Length + " ký tự, bắt đầu \"" + k.Substring(0, 3) + "...\"). Đã thử lần lượt các nhà cung cấp nhưng đều không được. " + string.Join(" | ", errs.ToArray())
            };
        }

        /// <summary>Rev0.9.6.6: danh sách nhà cung cấp cho ô chọn trong Cài đặt (id, tên hiển thị). "openai-compat" là cổng tùy chỉnh/third party, nằm cuối.</summary>
        public static List<KeyValuePair<string, string>> ProviderChoices()
        {
            var list = new List<KeyValuePair<string, string>>();
            foreach (var s in Specs)
                if (s.Id != "openai-compat") list.Add(new KeyValuePair<string, string>(s.Id, s.Display));
            list.Add(new KeyValuePair<string, string>("openai-compat", "Cổng tùy chỉnh / third party (OpenAI-compatible)"));
            return list;
        }

        /// <summary>Rev0.9.6.6: tải danh sách model khi người dùng đã CHỌN nhà cung cấp: chỉ hỏi đúng nhà cung cấp đó, không dò các nơi khác.
        /// "openai-compat" bắt buộc có địa chỉ cổng (hoặc dạng url|khóa).</summary>
        public static AiModelListResult ListModelsForProvider(string apiKey, string provider, string baseUrl)
        {
            string k, cb;
            ParseKeyInput(apiKey, out k, out cb);
            string prov = (provider ?? "").Trim();
            if (cb.Length == 0) cb = NormalizeBaseUrl(baseUrl);
            if (prov.Length == 0) return ListModels(apiKey, "", baseUrl);
            var spec = FindSpec(prov);
            if (spec == null) return new AiModelListResult { Error = "Nhà cung cấp \"" + prov + "\" không được hỗ trợ." };
            if (prov == "openai-compat")
            {
                if (cb.Length == 0) return new AiModelListResult { Provider = prov, Error = "Cổng tùy chỉnh cần địa chỉ cổng, ví dụ https://địa-chỉ-cổng/v1. Hãy nhập vào ô Địa chỉ cổng." };
                return ListModels(cb + "|" + k);
            }
            if (k.Length < 8) return new AiModelListResult { Provider = prov, Error = "Khóa API quá ngắn (" + k.Length + " ký tự). Hãy dán lại đủ khóa." };
            AiModelListResult r = ListModelsFor(k, prov, "", DefaultTimeoutMs);
            if (r.Ok) Learn(k, r.Provider, r.BaseUrl);
            else r.Error = (r.Error ?? "") + " (đã chọn nhà cung cấp " + spec.Display + "; nếu khóa này của cổng third party thì chọn \"Cổng tùy chỉnh\" và nhập địa chỉ cổng)";
            return r;
        }

        static AiModelListResult ProbeMany(string k, string[] providers, List<string> errs)
        {
            if (!(Transport is HttpWebTransport))
            {
                foreach (string p in providers)
                {
                    AiModelListResult r = ListModelsFor(k, p, "", DefaultTimeoutMs);
                    if (r.Ok) return r;
                    if (errs != null) errs.Add(ProviderDisplayName(p) + ": " + r.Error);
                }
                return null;
            }
            var results = new AiModelListResult[providers.Length];
            var sync = new object();
            int remaining = providers.Length;
            AiModelListResult winner = null;
            using (var doneEvent = new ManualResetEvent(false))
            {
                for (int i = 0; i < providers.Length; i++)
                {
                    int idx = i;
                    ThreadPool.QueueUserWorkItem(delegate
                    {
                        AiModelListResult r;
                        try { r = ListModelsFor(k, providers[idx], "", ProbeTimeout); }
                        catch (Exception ex) { r = new AiModelListResult { Provider = providers[idx], Error = ex.Message }; }
                        lock (sync)
                        {
                            results[idx] = r;
                            if (r != null && r.Ok && winner == null) winner = r;
                        }
                        if ((r != null && r.Ok) || Interlocked.Decrement(ref remaining) == 0)
                        {
                            try { doneEvent.Set(); } catch { }
                        }
                    });
                }
                doneEvent.WaitOne(ProbeTimeoutMs + 2000);
            }
            lock (sync)
            {
                if (winner != null) return winner;
                for (int i = 0; i < providers.Length; i++)
                {
                    if (errs != null && results[i] != null) errs.Add(ProviderDisplayName(providers[i]) + ": " + results[i].Error);
                }
            }
            return null;
        }

        static AiModelListResult ListModelsFor(string k, string prov, string customBase, int timeoutMs)
        {
            var spec = FindSpec(prov);
            string baseUrl = !string.IsNullOrEmpty(customBase) ? customBase : (spec != null ? spec.BaseUrl : "");
            var res = new AiModelListResult { Provider = prov, BaseUrl = baseUrl };

            AiHttpResponse http;
            if (prov == "anthropic")
            {
                var h = new Dictionary<string, string> { { "x-api-key", k }, { "anthropic-version", "2023-06-01" } };
                http = Transport.Send("GET", GetModelsUrl(spec, customBase), h, null, timeoutMs);
            }
            else if (prov == "gemini")
            {
                var h = new Dictionary<string, string> { { "x-goog-api-key", k } };
                http = Transport.Send("GET", GetModelsUrl(spec, customBase), h, null, timeoutMs);
            }
            else if (spec != null && spec.TranslateOnly)
            {
                var h = new Dictionary<string, string> { { "Authorization", "DeepL-Auth-Key " + k } };
                http = Transport.Send("GET", GetModelsUrl(spec, customBase), h, null, timeoutMs);
            }
            else
            {
                var h = new Dictionary<string, string>();
                if (!string.IsNullOrEmpty(k)) h["Authorization"] = "Bearer " + k;
                if (prov == "openrouter")
                {
                    h["HTTP-Referer"] = "https://github.com/datbi201/Multi-tool-Word-Add-in";
                    h["X-Title"] = "Tro ly Ky thuat";
                }
                http = Transport.Send("GET", GetModelsUrl(spec, customBase), h, null, timeoutMs);
            }

            if (!string.IsNullOrEmpty(http.Error))
            {
                res.Error = Redact(ExtractErrorMessage(http.Body) ?? http.Error, k);
                return res;
            }
            if (http.StatusCode < 200 || http.StatusCode >= 300)
            {
                res.Error = Redact(ExtractErrorMessage(http.Body) ?? ("Lỗi HTTP " + http.StatusCode), k);
                return res;
            }

            if (spec != null && spec.TranslateOnly)
            {
                res.Ok = true;
                res.Models = new List<string> { "deepl-translate" };
                return res;
            }

            // Rev0.9.6.5: /models của OpenRouter là công khai (khóa sai vẫn trả 200). Phải xác thực khóa bằng điểm cuối cần khóa.
            if (prov == "openrouter" && string.IsNullOrEmpty(customBase))
            {
                var kh = new Dictionary<string, string> { { "Authorization", "Bearer " + k } };
                AiHttpResponse kr = Transport.Send("GET", baseUrl + "/key", kh, null, timeoutMs);
                if (kr.StatusCode == 401 || kr.StatusCode == 403)
                {
                    res.Error = Redact(ExtractErrorMessage(kr.Body) ?? "Khóa API không hợp lệ với OpenRouter (HTTP " + kr.StatusCode + ").", k) + " " + GatewayHint;
                    return res;
                }
            }

            object parsed = MiniJson.Parse(http.Body);
            var root = MiniJson.AsDict(parsed);
            var rootArr = MiniJson.AsList(parsed);
            if (root == null && rootArr == null)
            {
                res.Error = "Phản hồi danh sách model từ máy chủ AI không đúng định dạng JSON.";
                return res;
            }

            var models = new List<string>();
            var seen = new HashSet<string>(StringComparer.Ordinal);
            if (prov == "gemini" && root != null)
            {
                var arr = MiniJson.AsList(root.ContainsKey("models") ? root["models"] : null);
                if (arr != null)
                {
                    foreach (object item in arr)
                    {
                        var md = MiniJson.AsDict(item);
                        if (md == null) continue;
                        var methods = MiniJson.AsList(md.ContainsKey("supportedGenerationMethods") ? md["supportedGenerationMethods"] : null);
                        if (methods != null && !methods.Any(m => string.Equals(m == null ? "" : m.ToString(), "generateContent", StringComparison.OrdinalIgnoreCase)))
                            continue;
                        string name = MiniJson.GetStr(md, "name");
                        if (name.StartsWith("models/", StringComparison.Ordinal)) name = name.Substring(7);
                        if (name.Length > 0 && seen.Add(name)) models.Add(name);
                    }
                }
            }
            else
            {
                var arr = rootArr ?? MiniJson.AsList(root != null && root.ContainsKey("data") ? root["data"] : null);
                if (arr == null && root != null && root.ContainsKey("models")) arr = MiniJson.AsList(root["models"]);
                if (arr != null)
                {
                    foreach (object item in arr)
                    {
                        var md = MiniJson.AsDict(item);
                        string id = MiniJson.GetStr(md, "id");
                        if (id.Length == 0) id = MiniJson.GetStr(md, "name");
                        if (id.Length > 0 && seen.Add(id)) models.Add(id);
                    }
                }
            }

            if (prov == "openai")
            {
                models = models
                    .OrderByDescending(id => (id.StartsWith("gpt-", StringComparison.OrdinalIgnoreCase) || Regex.IsMatch(id, @"^o\d", RegexOptions.IgnoreCase)) && !IsNonChatModel(id))
                    .ThenBy(id => IsNonChatModel(id) ? 1 : 0)
                    .ThenBy(id => id, StringComparer.OrdinalIgnoreCase)
                    .ToList();
            }
            else if (prov != "gemini" && prov != "anthropic")
            {
                var filtered = models.Where(id => !IsNonChatModel(id)).ToList();
                if (filtered.Count > 0) models = filtered;
                if (prov == "openrouter")
                {
                    models = models
                        .OrderByDescending(id => id.EndsWith(":free", StringComparison.OrdinalIgnoreCase))
                        .ThenBy(id => id, StringComparer.OrdinalIgnoreCase)
                        .ToList();
                }
                else if (prov == "nvidia")
                {
                    models = models
                        .OrderByDescending(id =>
                            id.StartsWith("meta/llama", StringComparison.OrdinalIgnoreCase) ||
                            id.StartsWith("deepseek-ai/", StringComparison.OrdinalIgnoreCase) ||
                            id.StartsWith("qwen/", StringComparison.OrdinalIgnoreCase) ||
                            id.StartsWith("mistralai/", StringComparison.OrdinalIgnoreCase) ||
                            id.StartsWith("google/gemma", StringComparison.OrdinalIgnoreCase) ||
                            id.StartsWith("nvidia/llama", StringComparison.OrdinalIgnoreCase))
                        .ThenBy(id => id, StringComparer.OrdinalIgnoreCase)
                        .ToList();
                }
                else
                {
                    models = models.OrderBy(id => id, StringComparer.OrdinalIgnoreCase).ToList();
                }
            }
            if (models.Count == 0)
            {
                res.Error = "Kết nối thành công nhưng tài khoản chưa trả về model nào khả dụng.";
                return res;
            }
            res.Ok = true;
            res.Models = models;
            return res;
        }

        /// <summary>Gửi một lời gọi sinh văn bản tới model đã chọn và ghi nhận token vào bộ đếm phiên.</summary>
        public static AiChatResult Complete(string apiKey, string model, string systemPrompt, string userPrompt, double temp, int maxTokens)
        {
            return Complete(apiKey, "", "", model, systemPrompt, userPrompt, temp, maxTokens);
        }

        public static AiChatResult Complete(string apiKey, string providerHint, string baseUrlHint, string model, string systemPrompt, string userPrompt, double temp, int maxTokens)
        {
            var res = new AiChatResult { Model = model ?? "" };
            string k, customBase;
            ParseKeyInput(apiKey, out k, out customBase);
            string baseUrl;
            string prov = ResolveProviderAndBase(apiKey, providerHint, baseUrlHint, model, out baseUrl);
            res.Provider = prov;
            res.BaseUrl = baseUrl;
            if (string.IsNullOrEmpty(prov))
            {
                res.Error = "Khóa API chưa được cấu hình hoặc không hợp lệ.";
                return res;
            }
            if (IsTranslateOnlyProvider(prov))
            {
                res.Error = "Khóa DeepL đang chọn chỉ hỗ trợ dịch thuật (không phải mô hình LLM cho Viết lại, Văn phong, Ngữ pháp, Thuật ngữ hay Hỏi AI). Hãy chọn khóa AI khác.";
                return res;
            }
            if (string.IsNullOrWhiteSpace(model))
            {
                res.Error = "Chưa chọn model AI. Hãy vào Cài đặt để kiểm tra và chọn model.";
                return res;
            }
            string pErr;
            if (!ValidateParams(temp, maxTokens, out pErr))
            {
                res.Error = pErr;
                return res;
            }

            var spec = FindSpec(prov);
            AiHttpResponse http;
            if (prov == "anthropic")
            {
                var h = new Dictionary<string, string> { { "x-api-key", k }, { "anthropic-version", "2023-06-01" } };
                var bodyObj = new Dictionary<string, object>
                {
                    { "model", model },
                    { "max_tokens", maxTokens },
                    { "temperature", temp },
                    { "system", systemPrompt ?? "" },
                    { "messages", new object[] { new Dictionary<string, object> { { "role", "user" }, { "content", userPrompt ?? "" } } } }
                };
                http = Transport.Send("POST", baseUrl + "/messages", h, MiniJson.Stringify(bodyObj), DefaultTimeoutMs);
            }
            else if (prov == "gemini")
            {
                var h = new Dictionary<string, string> { { "x-goog-api-key", k } };
                string encodedModel = Uri.EscapeDataString(model.Trim());
                var bodyObj = new Dictionary<string, object>
                {
                    { "systemInstruction", new Dictionary<string, object> { { "parts", new object[] { new Dictionary<string, object> { { "text", systemPrompt ?? "" } } } } } },
                    { "contents", new object[] { new Dictionary<string, object> { { "role", "user" }, { "parts", new object[] { new Dictionary<string, object> { { "text", userPrompt ?? "" } } } } } } },
                    { "generationConfig", new Dictionary<string, object> { { "temperature", temp }, { "maxOutputTokens", maxTokens } } }
                };
                http = Transport.Send("POST", baseUrl + "/models/" + encodedModel + ":generateContent", h, MiniJson.Stringify(bodyObj), DefaultTimeoutMs);
            }
            else
            {
                var h = new Dictionary<string, string>();
                if (!string.IsNullOrEmpty(k)) h["Authorization"] = "Bearer " + k;
                if (prov == "openrouter")
                {
                    h["HTTP-Referer"] = "https://github.com/datbi201/Multi-tool-Word-Add-in";
                    h["X-Title"] = "Tro ly Ky thuat";
                }
                var bodyObj = new Dictionary<string, object>
                {
                    { "model", model },
                    { "temperature", temp },
                    { "max_tokens", maxTokens },
                    { "messages", new object[]
                        {
                            new Dictionary<string, object> { { "role", "system" }, { "content", systemPrompt ?? "" } },
                            new Dictionary<string, object> { { "role", "user" }, { "content", userPrompt ?? "" } }
                        }
                    }
                };
                string chatBase = customBase.Length > 0 ? customBase : baseUrl;
                string chatBody = MiniJson.Stringify(bodyObj);
                http = Transport.Send("POST", GetChatUrl(spec, chatBase), h, chatBody, DefaultTimeoutMs);
                // Rev0.9.6.5: URL cổng tùy chỉnh thiếu "/v1" thì thử lại với "/v1" và dùng địa chỉ đúng cho các lần sau
                bool customEndpoint = customBase.Length > 0 || prov == "openai-compat";
                if (customEndpoint && (http.StatusCode == 404 || http.StatusCode == 405) && WithV1(chatBase).Length > 0)
                {
                    AiHttpResponse http2 = Transport.Send("POST", GetChatUrl(spec, WithV1(chatBase)), h, chatBody, DefaultTimeoutMs);
                    if (http2.StatusCode >= 200 && http2.StatusCode < 300 && string.IsNullOrEmpty(http2.Error))
                    {
                        http = http2;
                        baseUrl = WithV1(chatBase);
                        res.BaseUrl = baseUrl;
                    }
                }
            }

            bool defaultHost = customBase.Length == 0 && (prov == "openai" || prov == "openrouter" || prov == "anthropic");
            string authHint = (defaultHost && (http.StatusCode == 401 || http.StatusCode == 403)) ? " " + GatewayHint : "";
            if (!string.IsNullOrEmpty(http.Error))
            {
                res.Error = Redact(ExtractErrorMessage(http.Body) ?? http.Error, k) + authHint;
                return res;
            }
            if (http.StatusCode < 200 || http.StatusCode >= 300)
            {
                res.Error = Redact(ExtractErrorMessage(http.Body) ?? ("Lỗi HTTP " + http.StatusCode), k) + authHint;
                return res;
            }

            Dictionary<string, object> root = null;
            try { root = MiniJson.AsDict(MiniJson.ParseStrict(http.Body)); }
            catch (FormatException) { }
            if (root == null)
            {
                res.Error = "Máy chủ AI trả về dữ liệu không phải JSON hợp lệ.";
                return res;
            }

            string stopReason = "";
            bool incomplete;
            if (prov == "anthropic")
            {
                stopReason = MiniJson.GetStr(root, "stop_reason");
                incomplete = stopReason != "" && stopReason != "end_turn" && stopReason != "stop_sequence";
                var content = MiniJson.AsList(root.ContainsKey("content") ? root["content"] : null);
                if (content != null && content.Count > 0)
                {
                    var sb = new StringBuilder();
                    foreach (object c in content)
                    {
                        var cd = MiniJson.AsDict(c);
                        if (cd != null && MiniJson.GetStr(cd, "type") == "text") sb.Append(MiniJson.GetStr(cd, "text"));
                    }
                    res.Text = sb.ToString().Trim();
                }
                var usage = MiniJson.AsDict(root.ContainsKey("usage") ? root["usage"] : null);
                res.TokensIn = MiniJson.GetInt(usage, "input_tokens");
                res.TokensOut = MiniJson.GetInt(usage, "output_tokens");
            }
            else if (prov == "gemini")
            {
                var cands = MiniJson.AsList(root.ContainsKey("candidates") ? root["candidates"] : null);
                if (cands != null && cands.Count > 0)
                {
                    var c0 = MiniJson.AsDict(cands[0]);
                    stopReason = MiniJson.GetStr(c0, "finishReason");
                    var content = MiniJson.AsDict(c0 != null && c0.ContainsKey("content") ? c0["content"] : null);
                    var parts = MiniJson.AsList(content != null && content.ContainsKey("parts") ? content["parts"] : null);
                    if (parts != null)
                    {
                        var sb = new StringBuilder();
                        foreach (object p in parts)
                        {
                            var pd = MiniJson.AsDict(p);
                            if (pd != null && !(pd.ContainsKey("thought") && object.Equals(pd["thought"], true)))
                                sb.Append(MiniJson.GetStr(pd, "text"));
                        }
                        res.Text = sb.ToString().Trim();
                    }
                }
                incomplete = stopReason != "" && stopReason != "STOP";
                var usage = MiniJson.AsDict(root.ContainsKey("usageMetadata") ? root["usageMetadata"] : null);
                res.TokensIn = MiniJson.GetInt(usage, "promptTokenCount");
                res.TokensOut = MiniJson.GetInt(usage, "candidatesTokenCount");
            }
            else
            {
                var choices = MiniJson.AsList(root.ContainsKey("choices") ? root["choices"] : null);
                if (choices != null && choices.Count > 0)
                {
                    var ch0 = MiniJson.AsDict(choices[0]);
                    stopReason = MiniJson.GetStr(ch0, "finish_reason");
                    var msg = MiniJson.AsDict(ch0 != null && ch0.ContainsKey("message") ? ch0["message"] : null);
                    res.Text = MiniJson.GetStr(msg, "content").Trim();
                }
                var usage = MiniJson.AsDict(root.ContainsKey("usage") ? root["usage"] : null);
                incomplete = stopReason != "" && stopReason != "stop";
                res.TokensIn = MiniJson.GetInt(usage, "prompt_tokens");
                res.TokensOut = MiniJson.GetInt(usage, "completion_tokens");
            }

            AiSessionUsage.Add(res.TokensIn, res.TokensOut);
            if (incomplete)
            {
                res.Text = "";
                res.Error = "Model dừng trước khi trả đủ kết quả. Hãy thử tăng số token tối đa hoặc chọn model khác.";
                return res;
            }
            if (string.IsNullOrEmpty(res.Text))
            {
                res.Error = "Model không trả về nội dung văn bản.";
                return res;
            }
            res.Ok = true;
            return res;
        }

        /// <summary>Kiểm tra khóa và model bằng một lời gọi tối giản trước khi lưu cài đặt.</summary>
        public static AiChatResult TestConnection(string apiKey, string model, double temp, int maxTokens)
        {
            return TestConnection(apiKey, "", "", model, temp, maxTokens);
        }

        public static AiChatResult TestConnection(string apiKey, string providerHint, string baseUrlHint, string model, double temp, int maxTokens)
        {
            string k, customBase;
            ParseKeyInput(apiKey, out k, out customBase);
            string baseUrl;
            string prov = ResolveProviderAndBase(apiKey, providerHint, baseUrlHint, model, out baseUrl);
            if (IsTranslateOnlyProvider(prov))
            {
                var h = new Dictionary<string, string> { { "Authorization", "DeepL-Auth-Key " + k } };
                AiHttpResponse http = Transport.Send("GET", baseUrl + "/usage", h, null, DefaultTimeoutMs);
                var r = new AiChatResult { Provider = prov, BaseUrl = baseUrl, Model = string.IsNullOrEmpty(model) ? "deepl-translate" : model };
                if (!string.IsNullOrEmpty(http.Error)) { r.Error = Redact(ExtractErrorMessage(http.Body) ?? http.Error, k); return r; }
                if (http.StatusCode < 200 || http.StatusCode >= 300) { r.Error = Redact(ExtractErrorMessage(http.Body) ?? ("Lỗi HTTP " + http.StatusCode), k); return r; }
                r.Ok = true;
                r.Text = "OK";
                return r;
            }
            return Complete(apiKey, providerHint, baseUrlHint, model,
                "You are a connection test assistant.",
                "Respond ONLY with OK.",
                temp, Math.Min(maxTokens, 64));
        }

        /// <summary>Nhận ngôn ngữ của văn bản: "vi", "en" hoặc "other". Nhận dạng sơ bộ bằng dấu tiếng Việt và chữ Latin.</summary>
        internal static string DetectLang(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return "other";
            string t = text.Trim();
            int letters = 0;
            int viMark = 0;
            int latin = 0;
            foreach (char c in t)
            {
                if (char.IsLetter(c))
                {
                    letters++;
                    char lower = char.ToLowerInvariant(c);
                    if (lower > 127 && "àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđ".IndexOf(lower) >= 0)
                        viMark++;
                    else if (lower >= 'a' && lower <= 'z')
                        latin++;
                }
            }
            if (letters < 4) return "other";


            if (viMark > 0) return "vi";
            if (latin > 0) return "en";
            return "other";
        }

        /// <summary>Kiểm tra sai khác ngôn ngữ giữa đầu vào và đầu ra (Anh ra Việt hoặc Việt ra Anh).</summary>
        internal static string TextKey(string value)
        {
            return Regex.Replace((value ?? "").Trim().Normalize(NormalizationForm.FormC), @"\s+", " ").ToLowerInvariant();
        }

        internal static bool LanguageMismatch(string input, string output)
        {
            if (string.IsNullOrWhiteSpace(input) || string.IsNullOrWhiteSpace(output)) return false;
            string inLang = DetectLang(input);
            if (inLang == "other") return false;
            string outLang = DetectLang(output);
            if (outLang == "other") return false;
            return (inLang == "en" && outLang == "vi") || (inLang == "vi" && outLang == "en");
        }

        internal static string MapTone(string tone)
        {
            string t = (tone ?? "").Trim();
            string desc;
            if (t.IndexOf("Trang trọng", StringComparison.OrdinalIgnoreCase) >= 0)
                desc = "Formal and authoritative";
            else if (t.IndexOf("Ngắn gọn", StringComparison.OrdinalIgnoreCase) >= 0 || t.IndexOf("súc tích", StringComparison.OrdinalIgnoreCase) >= 0)
                desc = "Concise and direct";
            else if (t.IndexOf("Tự nhiên", StringComparison.OrdinalIgnoreCase) >= 0 || t.IndexOf("mạch lạc", StringComparison.OrdinalIgnoreCase) >= 0)
                desc = "Natural and coherent";
            else if (t.IndexOf("Học thuật", StringComparison.OrdinalIgnoreCase) >= 0 || t.IndexOf("khoa học", StringComparison.OrdinalIgnoreCase) >= 0)
                desc = "Academic and scholarly";
            else
                desc = "Professional technical";
            return desc + " (apply the tone in the input's own language)";
        }

        internal static string GetLanguageMandate(string lang)
        {
            string inputClause = "";
            if (lang == "en") inputClause = " The input is English.";
            else if (lang == "vi") inputClause = " The input is Vietnamese.";
            return "Write the output in the SAME language as the input text." + inputClause + " NEVER translate. Do not switch language. Keep every number, unit, formula, symbol, citation like [1] and technical term unchanged. Return only the rewritten text, with no preface, quotes, or explanation.";
        }

        internal static Tuple<string, string> BuildRewritePrompt(string tone, string selectedText, string docContext)
        {
            string lang = DetectLang(selectedText);
            string mandate = GetLanguageMandate(lang);
            string mappedTone = MapTone(tone);

            var sbSys = new StringBuilder();
            sbSys.AppendLine("You are an expert technical editor.");
            sbSys.AppendLine(mandate);
            sbSys.AppendLine("Rewrite the user's text following this tone: " + mappedTone + ".");
            sbSys.AppendLine("Mandatory rules:");
            sbSys.AppendLine("1. Preserve the exact number of paragraphs and line breaks (if input has multiple paragraphs, output must have the same number).");
            sbSys.AppendLine("2. Maintain consistency with the overall document context.");
            sbSys.AppendLine("3. The document context is provided strictly as reference material to help you understand the topic. NEVER copy, quote, or include any part of the document context in your output.");
            sbSys.Append("4. Return only the rewritten text without commentary, quotes, or markdown wrappers.");

            int wc = CountWords(selectedText);
            var sbUsr = new StringBuilder();
            sbUsr.AppendLine("--- Text to rewrite (" + wc + " words) ---");
            sbUsr.Append(selectedText ?? "");

            return Tuple.Create(sbSys.ToString(), sbUsr.ToString());
        }

        internal static Tuple<string, string> BuildSplitPrompt(string sentence, string context)
        {
            string lang = DetectLang(sentence);
            string mandate = GetLanguageMandate(lang);

            var sbSys = new StringBuilder();
            sbSys.AppendLine("You are an expert technical document editor.");
            sbSys.AppendLine(mandate);
            sbSys.AppendLine("Rewrite or split the long sentence into 1-2 concise, clear sentences.");
            sbSys.AppendLine("Keep all numbers, units, symbols, and technical terms unchanged.");
            sbSys.AppendLine("The surrounding context is for reference only; do not copy context into output.");
            sbSys.Append("Return only the revised sentence(s) with no explanation or preface.");

            var sbUsr = new StringBuilder();
            if (!string.IsNullOrWhiteSpace(context))
            {
                sbUsr.AppendLine("Surrounding context (reference only):\n" + context);
                sbUsr.AppendLine();
            }
            sbUsr.Append("Sentence to revise:\n" + (sentence ?? ""));

            return Tuple.Create(sbSys.ToString(), sbUsr.ToString());
        }

        internal static Tuple<string, string> BuildSynonymPrompt(string phrase, string context)
        {
            string lang = DetectLang(phrase);
            if (lang == "other" && !string.IsNullOrWhiteSpace(context))
                lang = DetectLang(context);
            string mandate = GetLanguageMandate(lang);

            var sbSys = new StringBuilder();
            sbSys.AppendLine("You are a linguistic expert and technical editor.");
            sbSys.AppendLine(mandate);
            sbSys.AppendLine("Every suggested synonym MUST be in the SAME language as the target phrase/word.");
            sbSys.AppendLine("Propose up to 6 synonyms that can naturally replace the target phrase in the given sentence context.");
            sbSys.Append("Write each suggestion on a separate line, with no bullet points, numbering, quotes, or additional explanation.");

            var sbUsr = new StringBuilder();
            sbUsr.AppendLine("Target phrase/word to replace: \"" + (phrase ?? "") + "\"");
            if (!string.IsNullOrWhiteSpace(context))
                sbUsr.Append("Sentence context: " + context);

            return Tuple.Create(sbSys.ToString(), sbUsr.ToString());
        }

        /// <summary>Yêu cầu AI tách/viết gọn lại câu dài nhưng giữ nguyên thuật ngữ, số liệu và đơn vị.</summary>
        public static AiChatResult SplitLongSentence(AppSettings st, string sentence, string context)
        {
            string key = Secret.Unprotect(st != null ? st.ApiKeyEnc : "");
            string prov = st != null ? st.ApiProvider : "";
            string baseUrl = st != null ? st.ApiBaseUrl : "";
            string model = st != null ? st.ApiModel : "";
            double temp = st != null ? st.AiTemp : 0.3;
            int maxTok = st != null ? st.AiMaxTokens : 1024;

            Tuple<string, string> prompt = BuildSplitPrompt(sentence, context);
            AiChatResult r = Complete(key, prov, baseUrl, model, prompt.Item1, prompt.Item2, temp, maxTok);
            if (!r.Ok) return r;

            string inLang = DetectLang(sentence);
            if (inLang != "other" && LanguageMismatch(sentence, r.Text))
            {
                string targetLang = inLang == "en" ? "English" : "Vietnamese";
                string retrySys = prompt.Item1 + "\n\nCRITICAL WARNING: Your previous answer was in the wrong language. Answer ONLY in " + targetLang + ". NEVER translate.";
                AiChatResult r2 = Complete(key, prov, baseUrl, model, retrySys, prompt.Item2, temp, maxTok);
                if (!r2.Ok) return r2;
                if (LanguageMismatch(sentence, r2.Text))
                {
                    return new AiChatResult
                    {
                        Ok = false,
                        Provider = r2.Provider,
                        Model = r2.Model,
                        Error = "AI trả lời sai ngôn ngữ (đã thử lại một lần). Không áp dụng.",
                        TokensIn = r.TokensIn + r2.TokensIn,
                        TokensOut = r.TokensOut + r2.TokensOut
                    };
                }
                r = r2;
            }
            return r;
        }

        /// <summary>Yêu cầu AI gợi ý 5-8 từ/cụm từ đồng nghĩa phù hợp với ngữ cảnh trong tài liệu.</summary>
        public static AiChatResult SuggestSynonymsAi(AppSettings st, string phrase, string sentenceContext, out List<string> suggestions)
        {
            suggestions = new List<string>();
            string key = Secret.Unprotect(st != null ? st.ApiKeyEnc : "");
            string prov = st != null ? st.ApiProvider : "";
            string baseUrl = st != null ? st.ApiBaseUrl : "";
            string model = st != null ? st.ApiModel : "";
            double temp = st != null ? st.AiTemp : 0.3;
            int maxTok = st != null ? st.AiMaxTokens : 512;

            Tuple<string, string> prompt = BuildSynonymPrompt(phrase, sentenceContext);
            AiChatResult r = Complete(key, prov, baseUrl, model, prompt.Item1, prompt.Item2, temp, maxTok);
            if (!r.Ok) return r;
            string origKey = TextKey(phrase);
            string phraseLang = DetectLang(phrase);
            foreach (string raw in r.Text.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                string line = Regex.Replace(raw.Trim(), @"^(?:[-*•]+|\d+[.)])\s*", "").Trim().Trim('"', '“', '”', '`');
                if (line.Length == 0 || TextKey(line) == origKey) continue;
                if (phraseLang != "other")
                {
                    string lineLang = DetectLang(line);
                    if (lineLang != "other" && lineLang != phraseLang) continue;
                }
                if (!suggestions.Contains(line)) suggestions.Add(line);
            }
            return r;
        }

        /// <summary>Viết lại đoạn văn đang bôi đen theo tone và ngữ cảnh toàn tài liệu (tối đa 500 từ).</summary>
        public static AiChatResult RewriteText(AppSettings st, string selectedText, string tone, string docContext)
        {
            int wc = CountWords(selectedText);
            if (wc == 0)
                return new AiChatResult { Ok = false, Error = "Chưa có đoạn văn nào được bôi đen." };
            if (wc > MaxRewriteWords)
                return new AiChatResult { Ok = false, Error = "Đoạn đang chọn có " + wc + " từ, vượt quá giới hạn tối đa " + MaxRewriteWords + " từ." };

            string key = Secret.Unprotect(st != null ? st.ApiKeyEnc : "");
            string prov = st != null ? st.ApiProvider : "";
            string baseUrl = st != null ? st.ApiBaseUrl : "";
            string model = st != null ? st.ApiModel : "";
            double temp = st != null ? st.AiTemp : 0.3;
            int maxTok = st != null ? st.AiMaxTokens : 1024;

            Tuple<string, string> prompt = BuildRewritePrompt(tone, selectedText, docContext);
            AiChatResult r = Complete(key, prov, baseUrl, model, prompt.Item1, prompt.Item2, temp, maxTok);
            if (!r.Ok) return r;

            string inLang = DetectLang(selectedText);
            if (inLang != "other" && LanguageMismatch(selectedText, r.Text))
            {
                string targetLang = inLang == "en" ? "English" : "Vietnamese";
                string retrySys = prompt.Item1 + "\n\nCRITICAL WARNING: Your previous answer was in the wrong language. Answer ONLY in " + targetLang + ". NEVER translate.";
                AiChatResult r2 = Complete(key, prov, baseUrl, model, retrySys, prompt.Item2, temp, maxTok);
                if (!r2.Ok) return r2;
                if (LanguageMismatch(selectedText, r2.Text))
                {
                    return new AiChatResult
                    {
                        Ok = false,
                        Provider = r2.Provider,
                        Model = r2.Model,
                        Error = "AI trả lời sai ngôn ngữ (đã thử lại một lần). Không áp dụng.",
                        TokensIn = r.TokensIn + r2.TokensIn,
                        TokensOut = r.TokensOut + r2.TokensOut
                    };
                }
                r = r2;
            }
            return r;
        }

        // ============================================================ Rev0.9.5.6: Công cụ AI, Viết lại và Dịch
        // Mã, tên tiếng Việt, tên bản ngữ, tên tiếng Anh (dùng trong lời nhắc). Danh sách 10 ngôn ngữ do Muse đề xuất.
        public static readonly string[][] TargetLangs = new string[][]
        {
            new[] { "vi", "Tiếng Việt", "Tiếng Việt", "Vietnamese" },
            new[] { "en", "Tiếng Anh", "English", "English" },
            new[] { "zh-CN", "Tiếng Trung giản thể", "中文 (简体)", "Simplified Chinese" },
            new[] { "ja", "Tiếng Nhật", "日本語", "Japanese" },
            new[] { "ko", "Tiếng Hàn", "한국어", "Korean" },
            new[] { "ru", "Tiếng Nga", "Русский", "Russian" },
            new[] { "fr", "Tiếng Pháp", "Français", "French" },
            new[] { "de", "Tiếng Đức", "Deutsch", "German" },
            new[] { "es", "Tiếng Tây Ban Nha", "Español", "Spanish" },
            new[] { "id", "Tiếng Indonesia", "Bahasa Indonesia", "Indonesian" }
        };

        internal static string LangEnglishName(string code)
        {
            foreach (string[] l in TargetLangs) if (string.Equals(l[0], code, StringComparison.OrdinalIgnoreCase)) return l[3];
            return "English";
        }

        internal static string SourceLangName(string text)
        {
            string d = DetectLang(text);
            return d == "vi" ? "Vietnamese" : (d == "en" ? "English" : "the same language as the input");
        }

        const string PreserveRules = "HARD PRESERVATION RULES: reproduce every number, decimal, unit, formula, mathematical or chemical symbol, standard code, proper name and citation such as [1] or [12] character for character. Keep exactly the same number of paragraphs and the same line breaks as the input. ";
        const string OutputRules = "OUTPUT RULES: output only the result, with no preamble, no explanation, no quotation marks around it and no markdown formatting.";

        /// <summary>Dựng lời nhắc cho ba chế độ: chỉ viết lại, chỉ dịch, vừa dịch vừa viết lại. Trả (system, user).</summary>
        internal static Tuple<string, string> BuildTransformPrompt(string tone, string text, string docContext, bool rewrite, bool translate, string targetCode)
        {
            string src = SourceLangName(text);
            string tgt = LangEnglishName(targetCode);
            string toneEn = MapTone(tone);
            string sys, mode;
            string translationRules = TranslationNumbers.Supports(targetCode)
                ? PreserveRules + "Keep numeric literals and the unit symbols exactly as written, including all trailing zeros, signs and exponents. The add-in will localize the decimal marker and digit grouping. Keep technical values and citations in their original sequence. "
                : PreserveRules;
            if (translate && rewrite)
            {
                sys = "You are a technical translator and editor inside a Word add-in. First translate the user's text from " + src + " into " + tgt
                    + ", then rewrite that translation inside " + tgt + " so it reads naturally and matches the requested tone. The final output must be entirely in " + tgt
                    + ", with nothing left in " + src + " except items covered by the preservation rules. Keep the meaning, facts and level of detail unchanged, do not add or drop information. "
                    + translationRules + "Translate technical terms with their standard equivalent in " + tgt + ", but never alter codes, symbols or formulas. " + OutputRules;
                mode = "Mode: TRANSLATE AND REWRITE.\nSource language detected by the add-in: " + src + "\nTarget language: " + tgt + "\nTarget tone, applied in " + tgt + ": " + toneEn;
            }
            else if (translate)
            {
                sys = "You are a professional technical translator inside a Word add-in. Translate the user's text from " + src + " into " + tgt
                    + ". Translate faithfully and completely. Do NOT rewrite, paraphrase for style, summarise, expand or improve the text, and do NOT change its tone, register or sentence intent. "
                    + translationRules + "Translate technical terms with their standard equivalent in " + tgt + ", but never alter codes, symbols or formulas. "
                    + "Output in " + tgt + " only. " + OutputRules;
                mode = "Mode: TRANSLATE ONLY, do not rewrite and do not change the tone.\nSource language detected by the add-in: " + src + "\nTarget language: " + tgt;
            }
            else
            {
                sys = "You are a technical rewriting engine inside a Word add-in. Rewrite the user's text in " + src
                    + " ONLY. Never translate any part of it into another language; foreign words, names and quoted terms stay exactly as they are. "
                    + "Rewrite for clarity and for the requested tone while keeping the meaning, facts and level of detail unchanged. "
                    + PreserveRules + "Keep technical terms unchanged. " + OutputRules;
                mode = "Mode: REWRITE ONLY, do not translate.\nLanguage of the text and of your answer: " + src + "\nTarget tone: " + toneEn;
            }
            var usr = new StringBuilder();
            usr.AppendLine(mode);
            usr.AppendLine((translate ? "Translate" : "Rewrite") + " the text between the markers:");
            usr.AppendLine("---TEXT START---");
            usr.AppendLine(text ?? "");
            usr.Append("---TEXT END---");
            return Tuple.Create(sys, usr.ToString());
        }

        /// <summary>Câu lệnh thử lại khi AI trả sai ngôn ngữ.</summary>
        internal static string RetryInstruction(bool translate, string targetCode, string sourceName)
        {
            string lang = translate ? LangEnglishName(targetCode) : sourceName;
            return "Retry: your previous output was in the wrong language, so regenerate the output entirely in " + lang + " only, following all the same rules, and output only the result.";
        }

        static int ScriptShare(string text, string code)
        {
            int letters = 0, hit = 0;
            foreach (char c in text ?? "")
            {
                if (!char.IsLetter(c)) continue;
                letters++;
                bool ok;
                switch (code)
                {
                    case "zh-CN": ok = (c >= 0x4E00 && c <= 0x9FFF) || (c >= 0x3400 && c <= 0x4DBF); break;
                    case "ja": ok = (c >= 0x3040 && c <= 0x30FF) || (c >= 0x4E00 && c <= 0x9FFF); break;
                    case "ko": ok = c >= 0xAC00 && c <= 0xD7AF; break;
                    case "ru": ok = c >= 0x0400 && c <= 0x04FF; break;
                    default: ok = true; break;
                }
                if (ok) hit++;
            }
            return letters == 0 ? 100 : hit * 100 / letters;
        }

        /// <summary>Kết quả có sai ngôn ngữ so với mong đợi không. Chỉ kiểm tra được: Việt, Anh (nhận theo dấu và từ), Trung, Nhật, Hàn, Nga (nhận theo chữ viết).</summary>
        internal static bool WrongLanguage(string input, string output, bool translate, string targetCode)
        {
            if (string.IsNullOrWhiteSpace(output)) return false;
            if (!translate) return LanguageMismatch(input, output);
            if (targetCode == "vi" || targetCode == "en")
            {
                string o = DetectLang(output);
                return o != "other" && o != targetCode;
            }
            if (targetCode == "zh-CN" || targetCode == "ja" || targetCode == "ko" || targetCode == "ru")
                return ScriptShare(output, targetCode) < 40;
            return false;   // Pháp, Đức, Tây Ban Nha, Indonesia dùng chữ Latin, không kiểm tra được
        }

        /// <summary>Công cụ AI: viết lại và/hoặc dịch đoạn bôi đen (tối đa 500 từ). Ít nhất một trong hai phải bật.</summary>
        public static AiChatResult TransformText(AppSettings st, string selectedText, string tone, string docContext, bool rewrite, bool translate, string targetCode)
        {
            if (!rewrite && !translate)
                return new AiChatResult { Ok = false, Error = "Hãy chọn Viết lại hoặc Dịch (hoặc cả hai)." };
            int wc = CountWords(selectedText);
            if (wc == 0)
                return new AiChatResult { Ok = false, Error = "Chưa có đoạn văn nào được bôi đen." };
            if (wc > MaxRewriteWords)
                return new AiChatResult { Ok = false, Error = "Đoạn đang chọn có " + wc + " từ, vượt quá giới hạn tối đa " + MaxRewriteWords + " từ." };
            if (translate)
            {
                string inLang = DetectLang(selectedText);
                if ((targetCode == "vi" || targetCode == "en") && inLang == targetCode && !rewrite)
                    return new AiChatResult { Ok = false, Error = "Đoạn đang chọn đã là " + (targetCode == "vi" ? "tiếng Việt" : "tiếng Anh") + ", hãy chọn ngôn ngữ đích khác hoặc chọn Viết lại." };
            }
            string key = Secret.Unprotect(st != null ? st.ApiKeyEnc : "");
            string prov = st != null ? st.ApiProvider : "";
            string baseUrl = st != null ? st.ApiBaseUrl : "";
            string model = st != null ? st.ApiModel : "";
            double temp = st != null ? st.AiTemp : 0.3;
            int maxTok = st != null ? st.AiMaxTokens : 1024;
            string effBase;
            string effProv = ResolveProviderAndBase(key, prov, baseUrl, model, out effBase);
            AiChatResult r;
            if (IsTranslateOnlyProvider(effProv))
            {
                if (rewrite)
                    return new AiChatResult { Ok = false, Provider = effProv, Model = model,
                        Error = "Khóa DeepL chỉ hỗ trợ dịch thuật (không hỗ trợ Viết lại). Hãy bỏ chọn Viết lại hoặc chọn khóa AI khác." };
                r = TranslateWithDeepL(key, effProv, effBase, selectedText, targetCode);
                if (!r.Ok) return r;
            }
            else
            {
                Tuple<string, string> prompt = BuildTransformPrompt(tone, selectedText, docContext, rewrite, translate, targetCode);
                r = Complete(key, prov, baseUrl, model, prompt.Item1, prompt.Item2, temp, maxTok);
                if (!r.Ok) return r;
                if (WrongLanguage(selectedText, r.Text, translate, targetCode))
                {
                    string retrySys = prompt.Item1 + "\n\n" + RetryInstruction(translate, targetCode, SourceLangName(selectedText));
                    AiChatResult r2 = Complete(key, prov, baseUrl, model, retrySys, prompt.Item2, temp, maxTok);
                    if (!r2.Ok) return r2;
                    if (WrongLanguage(selectedText, r2.Text, translate, targetCode))
                        return new AiChatResult { Ok = false, Provider = r2.Provider, Model = r2.Model, TokensIn = r.TokensIn + r2.TokensIn, TokensOut = r.TokensOut + r2.TokensOut,
                            Error = "AI trả lời sai ngôn ngữ (đã thử lại một lần). Không áp dụng." };
                    r2.TokensIn += r.TokensIn; r2.TokensOut += r.TokensOut;
                    r = r2;
                }
            }
            if (translate && TranslationNumbers.Supports(targetCode))
            {
                string localized;
                if (!TranslationNumbers.TryNormalize(selectedText, r.Text, targetCode, out localized))
                    return new AiChatResult { Provider = r.Provider, Model = r.Model, TokensIn = r.TokensIn, TokensOut = r.TokensOut,
                        Error = "Bản dịch không khớp số liệu, đơn vị, số hiệu hoặc trích dẫn của bản gốc." };
                r.Text = localized;
            }
            return r;
        }

        static string DeepLTargetCode(string code)
        {
            switch ((code ?? "").ToLowerInvariant())
            {
                case "vi": return "VI";
                case "en": return "EN-US";
                case "zh-cn": return "ZH-HANS";
                case "ja": return "JA";
                case "ko": return "KO";
                case "ru": return "RU";
                case "fr": return "FR";
                case "de": return "DE";
                case "es": return "ES";
                case "id": return "ID";
                default: return "EN-US";
            }
        }

        static AiChatResult TranslateWithDeepL(string apiKey, string prov, string baseUrl, string text, string targetCode)
        {
            var res = new AiChatResult { Provider = prov, BaseUrl = baseUrl, Model = "deepl-translate" };
            string k, customBase;
            ParseKeyInput(apiKey, out k, out customBase);
            var h = new Dictionary<string, string> { { "Authorization", "DeepL-Auth-Key " + k } };
            var body = new Dictionary<string, object>
            {
                { "text", new[] { text ?? "" } },
                { "target_lang", DeepLTargetCode(targetCode) }
            };
            AiHttpResponse http = Transport.Send("POST", baseUrl + "/translate", h, MiniJson.Stringify(body), DefaultTimeoutMs);
            if (!string.IsNullOrEmpty(http.Error))
            {
                res.Error = Redact(ExtractErrorMessage(http.Body) ?? http.Error, k);
                return res;
            }
            if (http.StatusCode < 200 || http.StatusCode >= 300)
            {
                res.Error = Redact(ExtractErrorMessage(http.Body) ?? ("Lỗi HTTP " + http.StatusCode), k);
                return res;
            }
            var root = MiniJson.AsDict(MiniJson.Parse(http.Body));
            var arr = root != null ? MiniJson.AsList(root.ContainsKey("translations") ? root["translations"] : null) : null;
            if (arr != null && arr.Count > 0)
            {
                var t0 = MiniJson.AsDict(arr[0]);
                res.Text = MiniJson.GetStr(t0, "text").Trim();
            }
            if (string.IsNullOrEmpty(res.Text))
            {
                res.Error = "DeepL không trả về nội dung dịch.";
                return res;
            }
            res.Ok = true;
            return res;
        }

        /// <summary>Hỏi đáp / yêu cầu tự do bằng ngôn ngữ tự nhiên (có thể kèm đoạn văn đang chọn trong Word).</summary>
        public static AiChatResult AskAi(AppSettings st, string instruction, string selectedContext)
        {
            if (string.IsNullOrWhiteSpace(instruction))
                return new AiChatResult { Ok = false, Error = "Hãy nhập câu hỏi hoặc yêu cầu cho AI." };
            string key = Secret.Unprotect(st != null ? st.ApiKeyEnc : "");
            string prov = st != null ? st.ApiProvider : "";
            string baseUrl = st != null ? st.ApiBaseUrl : "";
            string model = st != null ? st.ApiModel : "";
            double temp = st != null ? st.AiTemp : 0.3;
            int maxTok = st != null ? Math.Max(st.AiMaxTokens, 1024) : 1024;

            string sys = "You are a helpful, accurate technical assistant inside Microsoft Word. " +
                "Respond clearly in the language of the user's request (default Vietnamese if ambiguous). " +
                "Keep numbers, units, formulas, and standard codes accurate. " +
                "Return clean text ready to read or insert into a Word document.";
            string usr = instruction.Trim();
            if (!string.IsNullOrWhiteSpace(selectedContext))
                usr += "\n\n--- Context selected in Word ---\n" + selectedContext.Trim();
            return Complete(key, prov, baseUrl, model, sys, usr, temp, maxTok);
        }

        static string ExtractErrorMessage(string body)
        {
            if (string.IsNullOrWhiteSpace(body)) return null;
            try
            {
                var d = MiniJson.AsDict(MiniJson.Parse(body));
                if (d == null) return null;
                if (d.ContainsKey("error"))
                {
                    var errObj = MiniJson.AsDict(d["error"]);
                    if (errObj != null)
                    {
                        string msg = MiniJson.GetStr(errObj, "message");
                        if (msg.Length > 0) return msg;
                    }
                    string s = MiniJson.GetStr(d, "error");
                    if (s.Length > 0) return s;
                }
                string m = MiniJson.GetStr(d, "message");
                if (m.Length > 0) return m;
            }
            catch { }
            return null;
        }
    }

    /// <summary>Một hồ sơ khóa API đã lưu (nhà cung cấp, endpoint, model, khóa mã hóa trong AppSettings).</summary>
    public sealed class ApiProfile
    {
        public string Id = "";
        public string Label = "";
        public string Provider = "";
        public string BaseUrl = "";
        public string Model = "";
        public string Key = "";

        public static string FormatLabel(string provider, string model, string key, string baseUrl)
        {
            string pname = AiClient.ProviderDisplayName(provider);
            string tail = "";
            if (!string.IsNullOrEmpty(key)) tail = " (" + Secret.Mask(key) + ")";
            else if (!string.IsNullOrEmpty(baseUrl)) tail = " (" + baseUrl + ")";
            string m = string.IsNullOrEmpty(model) ? "" : (" / " + model);
            return pname + m + tail;
        }
    }

    /// <summary>Quản lý danh sách nhiều khóa API trong AppSettings.</summary>
    public static class ApiProfiles
    {
        public static List<ApiProfile> Load(AppSettings st)
        {
            var list = new List<ApiProfile>();
            if (st == null) return list;
            try
            {
                string raw = Secret.Unprotect(st.ApiProfilesEnc);
                var arr = MiniJson.AsList(MiniJson.Parse(raw));
                if (arr != null)
                {
                    foreach (object item in arr)
                    {
                        var d = MiniJson.AsDict(item);
                        if (d == null) continue;
                        var p = new ApiProfile
                        {
                            Id = MiniJson.GetStr(d, "id"),
                            Label = MiniJson.GetStr(d, "label"),
                            Provider = MiniJson.GetStr(d, "provider"),
                            BaseUrl = MiniJson.GetStr(d, "baseUrl"),
                            Model = MiniJson.GetStr(d, "model"),
                            Key = MiniJson.GetStr(d, "key")
                        };
                        if (p.Id.Length > 0 && (p.Key.Length > 0 || p.BaseUrl.Length > 0)) list.Add(p);
                    }
                }
            }
            catch { }
            if (list.Count == 0 && (!string.IsNullOrEmpty(st.ApiKeyEnc) || !string.IsNullOrEmpty(st.ApiBaseUrl)))
            {
                string k = Secret.Unprotect(st.ApiKeyEnc);
                if (!string.IsNullOrEmpty(k) || !string.IsNullOrEmpty(st.ApiBaseUrl))
                {
                    string prov = string.IsNullOrEmpty(st.ApiProvider) ? AiClient.ResolveProvider(k, st.ApiModel) : st.ApiProvider;
                    string id = string.IsNullOrEmpty(st.ApiProfileId) ? "default" : st.ApiProfileId;
                    list.Add(new ApiProfile
                    {
                        Id = id,
                        Label = ApiProfile.FormatLabel(prov, st.ApiModel, k, st.ApiBaseUrl),
                        Provider = prov,
                        BaseUrl = st.ApiBaseUrl ?? "",
                        Model = st.ApiModel ?? "",
                        Key = k
                    });
                }
            }
            return list;
        }

        public static void SaveList(AppSettings st, List<ApiProfile> list)
        {
            if (st == null) return;
            var arr = new List<object>();
            if (list != null)
            {
                foreach (var p in list)
                {
                    if (p == null || (string.IsNullOrEmpty(p.Key) && string.IsNullOrEmpty(p.BaseUrl))) continue;
                    arr.Add(new Dictionary<string, object>
                    {
                        { "id", p.Id ?? "" },
                        { "label", p.Label ?? "" },
                        { "provider", p.Provider ?? "" },
                        { "baseUrl", p.BaseUrl ?? "" },
                        { "model", p.Model ?? "" },
                        { "key", p.Key ?? "" }
                    });
                }
            }
            st.ApiProfilesEnc = arr.Count == 0 ? "" : Secret.Protect(MiniJson.Stringify(arr));
        }

        public static ApiProfile Upsert(AppSettings st, string provider, string baseUrl, string model, string plainKey)
        {
            var list = Load(st);
            string p = provider ?? "";
            string b = baseUrl ?? "";
            string m = model ?? "";
            string k = plainKey ?? "";
            ApiProfile match = null;
            foreach (var item in list)
            {
                if (string.Equals(item.Provider, p, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(item.BaseUrl, b, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(item.Key, k, StringComparison.Ordinal))
                {
                    match = item; break;
                }
            }
            if (match == null)
            {
                match = new ApiProfile { Id = Guid.NewGuid().ToString("N").Substring(0, 8) };
                list.Add(match);
            }
            match.Provider = p; match.BaseUrl = b; match.Model = m; match.Key = k;
            match.Label = ApiProfile.FormatLabel(p, m, k, b);
            SaveList(st, list);
            Apply(st, match);
            return match;
        }

        public static bool Select(AppSettings st, string id)
        {
            var list = Load(st);
            foreach (var item in list)
            {
                if (string.Equals(item.Id, id, StringComparison.Ordinal))
                {
                    Apply(st, item);
                    return true;
                }
            }
            return false;
        }

        public static void Delete(AppSettings st, string id)
        {
            var list = Load(st);
            list.RemoveAll(x => string.Equals(x.Id, id, StringComparison.Ordinal));
            SaveList(st, list);
            if (list.Count > 0) Apply(st, list[0]);
            else { st.ApiProfileId = ""; st.ApiProvider = ""; st.ApiBaseUrl = ""; st.ApiKeyEnc = ""; st.ApiModel = ""; }
        }

        static void Apply(AppSettings st, ApiProfile p)
        {
            st.ApiProfileId = p.Id ?? "";
            st.ApiProvider = p.Provider ?? "";
            st.ApiBaseUrl = p.BaseUrl ?? "";
            st.ApiModel = p.Model ?? "";
            st.ApiKeyEnc = string.IsNullOrEmpty(p.Key) ? "" : Secret.Protect(p.Key);
        }
    }
}
