using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace OrthoLink
{
    /// <summary>
    /// Just enough PDF to edit a file written by PowerPoint: read objects through the cross-reference table, replace or
    /// add some, and write the ones still in use with a new table. What is not replaced is carried over byte for byte.
    /// </summary>
    internal sealed class PdfFile
    {
        internal sealed class Obj
        {
            public string Dict;      // "<<...>>"
            public byte[] Stream;    // null when the object has none
        }

        private static readonly Encoding Latin1 = Encoding.GetEncoding(28591);   // one char per byte, both ways
        private readonly byte[] _data;
        private readonly SortedDictionary<int, int> _at = new SortedDictionary<int, int>();        // object number -> offset
        private readonly SortedDictionary<int, Obj> _changed = new SortedDictionary<int, Obj>();
        private readonly string _trailer;    // entries of the newest trailer, without << >> and Size / Prev / XRefStm
        private readonly int _start;         // offset of the newest table
        private int _size;                   // one more than the highest object number

        public PdfFile(byte[] data)
        {
            _data = data;
            string tail = Text(Math.Max(0, data.Length - 2048), 2048);
            var m = Regex.Match(tail, @"startxref\s+(\d+)\s+%%EOF\s*$");
            if (!m.Success) throw Unexpected("no startxref");
            _start = int.Parse(m.Groups[1].Value);

            for (int at = _start, guard = 0; at >= 0; guard++)
            {
                if (guard > 50) throw Unexpected("endless xref chain");
                string trailer = ReadTable(at);
                if (_trailer == null)
                {
                    var size = Regex.Match(trailer, @"/Size\s+(\d+)");
                    if (!size.Success) throw Unexpected("no size");
                    _size = int.Parse(size.Groups[1].Value);
                    _trailer = Regex.Replace(trailer.Substring(2, trailer.Length - 4), @"/(Size|Prev|XRefStm)\s+\d+", "").Trim();
                }
                var prev = Regex.Match(trailer, @"/Prev\s+(\d+)");
                at = prev.Success ? int.Parse(prev.Groups[1].Value) : -1;
            }
        }

        public IEnumerable<int> Numbers { get { return new List<int>(_at.Keys); } }

        /// <summary>The object as it is now, or null when it is missing or not a dictionary.</summary>
        public Obj Get(int number)
        {
            Obj o;
            return _changed.TryGetValue(number, out o) ? o : Original(number);
        }

        /// <summary>The object as it was in the file.</summary>
        public Obj Original(int number)
        {
            Obj o;
            int at;
            if (!_at.TryGetValue(number, out at)) return null;
            var head = Regex.Match(Text(at, 40), @"^\s*(\d+)\s+(\d+)\s+obj\s*");
            if (!head.Success || head.Groups[1].Value != number.ToString()) throw Unexpected("object " + number + " not where it should be");
            int p = at + head.Length;
            if (_data[p] != '<' || _data[p + 1] != '<') return null;
            int end = DictEnd(p);
            o = new Obj { Dict = Text(p, end - p) };
            var s = Regex.Match(Text(end, 20), @"^\s*stream\r?\n");
            if (s.Success)
            {
                var len = Regex.Match(o.Dict, @"/Length\s+(\d+)(?!\s+\d+\s+R)");
                if (!len.Success) throw Unexpected("stream length of object " + number);
                o.Stream = new byte[int.Parse(len.Groups[1].Value)];
                Buffer.BlockCopy(_data, end + s.Length, o.Stream, 0, o.Stream.Length);
            }
            return o;
        }

        /// <summary>dict without /Length; it is filled in from the stream.</summary>
        public void Set(int number, string dict, byte[] stream)
        {
            dict = Regex.Replace(dict, @"/Length\s+\d+", "");
            if (stream != null) dict = dict.Substring(0, dict.Length - 2) + "/Length " + stream.Length + ">>";
            _changed[number] = new Obj { Dict = dict, Stream = stream };
        }

        public int Add(string dict, byte[] stream) { Set(_size, dict, stream); return _size++; }

        public byte[] Save() { return Compact() ?? Append(); }

        /// <summary>Only the objects in use, so replaced pictures do not take up room. Null when an object is stored in a way
        /// not known here.</summary>
        private byte[] Compact()
        {
            var bodies = new SortedDictionary<int, byte[]>();
            var next = new Stack<string>();
            next.Push(_trailer);
            while (next.Count > 0)
                foreach (Match m in Regex.Matches(next.Pop(), @"(\d+)\s+0\s+R\b"))
                {
                    int n = int.Parse(m.Groups[1].Value);
                    if (bodies.ContainsKey(n)) continue;
                    Obj o;
                    int at;
                    if (_changed.TryGetValue(n, out o))
                    {
                        bodies[n] = null;
                        next.Push(o.Dict);
                        continue;
                    }
                    if (!_at.TryGetValue(n, out at)) { Log.Write("PdfFile: object " + n + " is not in the table"); return null; }
                    o = Original(n);
                    int text = o == null ? 0 : at + Text(at, 40).IndexOf("obj") + 3 + o.Dict.Length;       // past the dictionary at least
                    int end = Find("endobj", o != null && o.Stream != null ? text + o.Stream.Length : at);
                    if (end < 0) { Log.Write("PdfFile: object " + n + " does not end"); return null; }
                    var body = new byte[end + 6 - at];
                    Buffer.BlockCopy(_data, at, body, 0, body.Length);
                    bodies[n] = body;
                    next.Push(o != null ? o.Dict : Latin1.GetString(body));
                }

            int first = _data.Length;
            foreach (int at in _at.Values) first = Math.Min(first, at);
            using (var o = new MemoryStream())
            {
                o.Write(_data, 0, first);       // version and marker
                var table = new StringBuilder();
                for (int n = 0; n < _size; n++)
                {
                    byte[] body;
                    if (!bodies.TryGetValue(n, out body)) { table.Append(n == 0 ? "0000000000 65535 f\r\n" : "0000000000 00000 f\r\n"); continue; }
                    table.Append(o.Length.ToString("0000000000")).Append(" 00000 n\r\n");
                    if (body == null) Put(o, n, _changed[n]);
                    else { o.Write(body, 0, body.Length); Put(o, "\r\n"); }
                }
                long start = o.Length;
                Put(o, "xref\r\n0 " + _size + "\r\n" + table + "trailer\r\n<</Size " + _size + _trailer + ">>\r\nstartxref\r\n" + start + "\r\n%%EOF\r\n");
                return o.ToArray();
            }
        }

        private int Find(string word, int from)
        {
            for (int i = from; i + word.Length <= _data.Length; i++)
            {
                int k = 0;
                while (k < word.Length && _data[i + k] == word[k]) k++;
                if (k == word.Length) return i;
            }
            return -1;
        }

        /// <summary>The file as it was plus the changes, with a table of their own (an "incremental update").</summary>
        private byte[] Append()
        {
            using (var o = new MemoryStream())
            {
                o.Write(_data, 0, _data.Length);
                if (_data[_data.Length - 1] != '\n') Put(o, "\r\n");
                var table = new StringBuilder("xref\r\n");
                foreach (var c in _changed)
                {
                    table.Append(c.Key).Append(" 1\r\n").Append(o.Length.ToString("0000000000")).Append(" 00000 n\r\n");
                    Put(o, c.Key, c.Value);
                }
                long at = o.Length;
                Put(o, table + "trailer\r\n<</Size " + _size + _trailer + "/Prev " + _start + ">>\r\nstartxref\r\n" + at + "\r\n%%EOF\r\n");
                return o.ToArray();
            }
        }

        internal static Exception Unexpected(string what)
        {
            Log.Write("PdfFile: " + what);
            return new InvalidOperationException("PowerPoint 导出的 PDF 和预期的格式不一样，没能处理（" + what + "）。");
        }

        /// <summary>Reads one table into _at (newer entries win) and returns its trailer.</summary>
        private string ReadTable(int at)
        {
            var m = Regex.Match(Text(at, 20), @"^\s*xref\s+");
            if (!m.Success) throw Unexpected("no xref table at " + at);
            int p = at + m.Length;
            while (true)
            {
                m = Regex.Match(Text(p, 40), @"^\s*(\d+)\s+(\d+)\s*?\r?\n");
                if (!m.Success) break;
                int first = int.Parse(m.Groups[1].Value), count = int.Parse(m.Groups[2].Value);
                p += m.Length;
                for (int i = 0; i < count; i++, p += 20)
                {
                    string e = Text(p, 20);
                    if (e.Length < 18 || (e[17] != 'n' && e[17] != 'f')) throw Unexpected("xref entry " + (first + i));
                    if (e[17] == 'n' && !_at.ContainsKey(first + i)) _at[first + i] = int.Parse(e.Substring(0, 10));
                }
            }
            m = Regex.Match(Text(p, 40), @"^\s*trailer\s*");
            if (!m.Success) throw Unexpected("no trailer");
            p += m.Length;
            return Text(p, DictEnd(p) - p);
        }

        /// <summary>Offset just after the dictionary starting at p.</summary>
        private int DictEnd(int p)
        {
            int depth = 0;
            for (int i = p; i < _data.Length - 1; i++)
            {
                byte c = _data[i];
                if (c == '(')      // text: skip to the matching bracket
                {
                    for (int level = 0; i < _data.Length; i++)
                    {
                        if (_data[i] == '\\') i++;
                        else if (_data[i] == '(') level++;
                        else if (_data[i] == ')' && --level == 0) break;
                    }
                }
                else if (c == '<' && _data[i + 1] == '<') { depth++; i++; }
                else if (c == '>' && _data[i + 1] == '>') { depth--; i++; if (depth == 0) return i + 1; }
                else if (c == '<') while (_data[i] != '>') i++;   // hex text
            }
            throw Unexpected("unfinished dictionary");
        }

        private string Text(int at, int length)
        {
            if (at < 0 || at >= _data.Length) throw Unexpected("offset " + at);
            return Latin1.GetString(_data, at, Math.Min(length, _data.Length - at));
        }

        private static void Put(Stream o, int number, Obj v)
        {
            Put(o, number + " 0 obj\r\n" + v.Dict);
            if (v.Stream != null) { Put(o, "stream\r\n"); o.Write(v.Stream, 0, v.Stream.Length); Put(o, "\r\nendstream"); }
            Put(o, "\r\nendobj\r\n");
        }

        private static void Put(Stream o, string s) { var b = Latin1.GetBytes(s); o.Write(b, 0, b.Length); }

        internal static float Num(string s) { return float.Parse(s, CultureInfo.InvariantCulture); }
        internal static string Num(float v) { return v.ToString("0.###", CultureInfo.InvariantCulture); }
    }
}
