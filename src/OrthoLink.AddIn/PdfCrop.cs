using System;
using System.Drawing;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OrthoLink
{
    /// <summary>
    /// Sets the page box of a one-page PDF written by PowerPoint. Appends a new version of the page object and a
    /// cross-reference section for it (an "incremental update", the way PDF is meant to be edited), so the drawing
    /// itself is carried over byte for byte.
    /// </summary>
    internal static class PdfCrop
    {
        private static readonly Encoding Latin1 = Encoding.GetEncoding(28591);   // one char per byte, both ways
        private const string Number = @"\s*(-?[\d.]+)";
        private static readonly Regex MediaBox = new Regex(@"/MediaBox\s*\[" + Number + Number + Number + Number + @"\s*\]");

        /// <summary>box: the part to keep, in pt from the top left corner of the page.</summary>
        public static byte[] Crop(byte[] pdf, RectangleF box)
        {
            string t = Latin1.GetString(pdf);

            // the page object, e.g.  3 0 obj <</Type/Page ... /MediaBox[ 0 0 960 540] ... >> endobj
            Match head = null;
            string body = null;
            for (int at = t.IndexOf("/MediaBox", StringComparison.Ordinal); at >= 0; at = t.IndexOf("/MediaBox", at + 1, StringComparison.Ordinal))
            {
                int obj = t.LastIndexOf(" obj", at, StringComparison.Ordinal), end = t.IndexOf("endobj", at, StringComparison.Ordinal);
                if (obj < 0 || end < 0) continue;
                var h = Regex.Match(t.Substring(Math.Max(0, obj - 20), obj - Math.Max(0, obj - 20)), @"(\d+)\s+(\d+)$");
                string b = t.Substring(obj + 4, end - obj - 4);
                if (!h.Success || !Regex.IsMatch(b, @"/Type\s*/Page\b") || !MediaBox.IsMatch(b)) continue;
                if (head != null) throw Unexpected("more than one page");
                head = h; body = b;
            }
            if (head == null) throw Unexpected("no page object");

            var m = MediaBox.Match(body);
            float left = Num(m, 1), bottom = Num(m, 2), right = Num(m, 3), top = Num(m, 4);
            float l = Math.Max(left, left + box.Left), r = Math.Min(right, left + box.Right);
            float b0 = Math.Max(bottom, top - box.Bottom), t0 = Math.Min(top, top - box.Top);   // PDF counts upwards
            if (r <= l || t0 <= b0) throw Unexpected("empty crop box");
            string page = MediaBox.Replace(body, "/MediaBox[ " + Text(l) + " " + Text(b0) + " " + Text(r) + " " + Text(t0) + "]", 1);

            // the last trailer, whose entries the new one has to repeat
            int start = t.LastIndexOf("startxref", StringComparison.Ordinal);
            int trailer = start < 0 ? -1 : t.LastIndexOf("trailer", start, StringComparison.Ordinal);
            var prev = start < 0 ? Match.Empty : new Regex(@"startxref\s+(\d+)").Match(t, start);
            if (trailer < 0 || !prev.Success) throw Unexpected("no trailer");
            string dict = Regex.Replace(t.Substring(trailer + 7, start - trailer - 7), @"/(Prev|XRefStm)\s+\d+", "").Trim();
            if (!dict.StartsWith("<<") || !dict.EndsWith(">>")) throw Unexpected("trailer " + dict);
            dict = dict.Substring(0, dict.Length - 2) + "/Prev " + prev.Groups[1].Value + ">>";

            string num = head.Groups[1].Value, gen = head.Groups[2].Value;
            string lead = t.EndsWith("\n") ? "" : "\r\n";
            string obj1 = num + " " + gen + " obj" + page + "endobj\r\n";
            int objAt = pdf.Length + lead.Length, xrefAt = objAt + obj1.Length;
            string add = lead + obj1 +
                "xref\r\n" + num + " 1\r\n" + objAt.ToString("0000000000") + " " + int.Parse(gen).ToString("00000") + " n\r\n" +
                "trailer\r\n" + dict + "\r\nstartxref\r\n" + xrefAt + "\r\n%%EOF\r\n";

            var tail = Latin1.GetBytes(add);
            var result = new byte[pdf.Length + tail.Length];
            Buffer.BlockCopy(pdf, 0, result, 0, pdf.Length);
            Buffer.BlockCopy(tail, 0, result, pdf.Length, tail.Length);
            return result;
        }

        private static float Num(Match m, int group) { return float.Parse(m.Groups[group].Value, CultureInfo.InvariantCulture); }
        private static string Text(float v) { return v.ToString("0.###", CultureInfo.InvariantCulture); }

        private static Exception Unexpected(string what)
        {
            Log.Write("PdfCrop: " + what);
            return new InvalidOperationException("PowerPoint 导出的 PDF 和预期的格式不一样，没能裁掉白边（" + what + "）。");
        }
    }
}
