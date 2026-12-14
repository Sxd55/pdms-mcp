using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace PdmsMcpAddin
{
    /// <summary>
    /// 零依赖轻量 JSON 编解码器（兼容 .NET Framework 2.0 / 3.5）
    /// </summary>
    public static class SimpleJson
    {
        public static string Serialize(object obj)
        {
            StringBuilder sb = new StringBuilder();
            WriteValue(obj, sb);
            return sb.ToString();
        }

        private static void WriteValue(object value, StringBuilder sb)
        {
            if (value == null)
            {
                sb.Append("null");
                return;
            }
            if (value is string)
            {
                WriteString((string)value, sb);
                return;
            }
            if (value is bool)
            {
                sb.Append(((bool)value) ? "true" : "false");
                return;
            }
            if (value is int || value is long || value is short || value is byte)
            {
                sb.Append(Convert.ToString(value, CultureInfo.InvariantCulture));
                return;
            }
            if (value is double)
            {
                double d = (double)value;
                if (double.IsNaN(d) || double.IsInfinity(d))
                    sb.Append("null");
                else
                    sb.Append(d.ToString("R", CultureInfo.InvariantCulture));
                return;
            }
            if (value is float)
            {
                float f = (float)value;
                if (float.IsNaN(f) || float.IsInfinity(f))
                    sb.Append("null");
                else
                    sb.Append(f.ToString("R", CultureInfo.InvariantCulture));
                return;
            }
            if (value is IDictionary)
            {
                IDictionary dict = (IDictionary)value;
                sb.Append('{');
                bool first = true;
                foreach (DictionaryEntry entry in dict)
                {
                    if (!first) sb.Append(',');
                    first = false;
                    WriteString(Convert.ToString(entry.Key, CultureInfo.InvariantCulture), sb);
                    sb.Append(':');
                    WriteValue(entry.Value, sb);
                }
                sb.Append('}');
                return;
            }
            if (value is IEnumerable)
            {
                sb.Append('[');
                bool first = true;
                foreach (object item in (IEnumerable)value)
                {
                    if (!first) sb.Append(',');
                    first = false;
                    WriteValue(item, sb);
                }
                sb.Append(']');
                return;
            }
            WriteString(Convert.ToString(value, CultureInfo.InvariantCulture), sb);
        }

        private static void WriteString(string s, StringBuilder sb)
        {
            sb.Append('"');
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                switch (c)
                {
                    case '"': sb.Append("\\\""); break;
                    case '\\': sb.Append("\\\\"); break;
                    case '\b': sb.Append("\\b"); break;
                    case '\f': sb.Append("\\f"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\t': sb.Append("\\t"); break;
                    default:
                        if (c < 0x20)
                            sb.AppendFormat(CultureInfo.InvariantCulture, "\\u{0:x4}", (int)c);
                        else
                            sb.Append(c);
                        break;
                }
            }
            sb.Append('"');
        }

        public static object Deserialize(string json)
        {
            if (string.IsNullOrEmpty(json))
                return null;
            Parser parser = new Parser(json);
            return parser.ParseValue();
        }

        public static Dictionary<string, object> DeserializeObject(string json)
        {
            object obj = Deserialize(json);
            if (obj == null) return new Dictionary<string, object>();
            Dictionary<string, object> dict = obj as Dictionary<string, object>;
            if (dict == null)
                throw new FormatException("JSON root is not an object.");
            return dict;
        }

        private sealed class Parser
        {
            private readonly string _s;
            private int _pos;

            public Parser(string s)
            {
                _s = s;
                _pos = 0;
            }

            private void SkipWs()
            {
                while (_pos < _s.Length && char.IsWhiteSpace(_s[_pos]))
                    _pos++;
            }

            public object ParseValue()
            {
                SkipWs();
                if (_pos >= _s.Length) return null;
                char c = _s[_pos];
                if (c == '{') return ParseObject();
                if (c == '[') return ParseArray();
                if (c == '"') return ParseString();
                if (c == 't' && _s.Substring(_pos).StartsWith("true")) { _pos += 4; return true; }
                if (c == 'f' && _s.Substring(_pos).StartsWith("false")) { _pos += 5; return false; }
                if (c == 'n' && _s.Substring(_pos).StartsWith("null")) { _pos += 4; return null; }
                if (c == '-' || (c >= '0' && c <= '9')) return ParseNumber();
                throw new FormatException("Unexpected character '" + c + "' at position " + _pos);
            }

            private Dictionary<string, object> ParseObject()
            {
                Dictionary<string, object> dict = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
                _pos++; // '{'
                SkipWs();
                if (_pos < _s.Length && _s[_pos] == '}')
                {
                    _pos++;
                    return dict;
                }
                while (_pos < _s.Length)
                {
                    SkipWs();
                    string key = ParseString();
                    SkipWs();
                    if (_pos >= _s.Length || _s[_pos] != ':')
                        throw new FormatException("Expected ':' at position " + _pos);
                    _pos++;
                    object val = ParseValue();
                    dict[key] = val;
                    SkipWs();
                    if (_pos < _s.Length && _s[_pos] == ',')
                    {
                        _pos++;
                        continue;
                    }
                    if (_pos < _s.Length && _s[_pos] == '}')
                    {
                        _pos++;
                        return dict;
                    }
                    throw new FormatException("Expected ',' or '}' at position " + _pos);
                }
                throw new FormatException("Unterminated JSON object.");
            }

            private List<object> ParseArray()
            {
                List<object> list = new List<object>();
                _pos++; // '['
                SkipWs();
                if (_pos < _s.Length && _s[_pos] == ']')
                {
                    _pos++;
                    return list;
                }
                while (_pos < _s.Length)
                {
                    list.Add(ParseValue());
                    SkipWs();
                    if (_pos < _s.Length && _s[_pos] == ',')
                    {
                        _pos++;
                        continue;
                    }
                    if (_pos < _s.Length && _s[_pos] == ']')
                    {
                        _pos++;
                        return list;
                    }
                    throw new FormatException("Expected ',' or ']' at position " + _pos);
                }
                throw new FormatException("Unterminated JSON array.");
            }

            private string ParseString()
            {
                if (_pos >= _s.Length || _s[_pos] != '"')
                    throw new FormatException("Expected '\"' at position " + _pos);
                _pos++;
                StringBuilder sb = new StringBuilder();
                while (_pos < _s.Length)
                {
                    char c = _s[_pos++];
                    if (c == '"') return sb.ToString();
                    if (c == '\\')
                    {
                        if (_pos >= _s.Length) break;
                        char esc = _s[_pos++];
                        switch (esc)
                        {
                            case '"': sb.Append('"'); break;
                            case '\\': sb.Append('\\'); break;
                            case '/': sb.Append('/'); break;
                            case 'b': sb.Append('\b'); break;
                            case 'f': sb.Append('\f'); break;
                            case 'n': sb.Append('\n'); break;
                            case 'r': sb.Append('\r'); break;
                            case 't': sb.Append('\t'); break;
                            case 'u':
                                if (_pos + 4 > _s.Length)
                                    throw new FormatException("Invalid unicode escape.");
                                string hex = _s.Substring(_pos, 4);
                                _pos += 4;
                                sb.Append((char)Convert.ToInt32(hex, 16));
                                break;
                            default:
                                sb.Append(esc);
                                break;
                        }
                    }
                    else
                    {
                        sb.Append(c);
                    }
                }
                throw new FormatException("Unterminated JSON string.");
            }

            private object ParseNumber()
            {
                int start = _pos;
                bool isFloat = false;
                if (_s[_pos] == '-') _pos++;
                while (_pos < _s.Length && char.IsDigit(_s[_pos])) _pos++;
                if (_pos < _s.Length && _s[_pos] == '.')
                {
                    isFloat = true;
                    _pos++;
                    while (_pos < _s.Length && char.IsDigit(_s[_pos])) _pos++;
                }
                if (_pos < _s.Length && (_s[_pos] == 'e' || _s[_pos] == 'E'))
                {
                    isFloat = true;
                    _pos++;
                    if (_pos < _s.Length && (_s[_pos] == '+' || _s[_pos] == '-')) _pos++;
                    while (_pos < _s.Length && char.IsDigit(_s[_pos])) _pos++;
                }
                string numStr = _s.Substring(start, _pos - start);
                if (!isFloat)
                {
                    long lv;
                    if (long.TryParse(numStr, NumberStyles.Integer, CultureInfo.InvariantCulture, out lv))
                    {
                        if (lv >= int.MinValue && lv <= int.MaxValue) return (int)lv;
                        return lv;
                    }
                }
                return double.Parse(numStr, CultureInfo.InvariantCulture);
            }
        }
    }
}
