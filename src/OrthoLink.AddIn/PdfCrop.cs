using System;
using System.Drawing;
using System.Text.RegularExpressions;

namespace OrthoLink
{
    /// <summary>Sets the page box of a one-page PDF written by PowerPoint. The drawing itself is not touched.</summary>
    internal static class PdfCrop
    {
        private const string Number = @"\s*(-?[\d.]+)";
        private static readonly Regex MediaBox = new Regex(@"/MediaBox\s*\[" + Number + Number + Number + Number + @"\s*\]");

        /// <summary>box: the part to keep, in pt from the top left corner of the page.</summary>
        public static void Crop(PdfFile pdf, RectangleF box)
        {
            int number = -1;
            string page = null;
            foreach (int n in pdf.Numbers)
            {
                var o = pdf.Get(n);
                if (o == null || o.Stream != null || !Regex.IsMatch(o.Dict, @"/Type\s*/Page\b") || !MediaBox.IsMatch(o.Dict)) continue;
                if (page != null) throw PdfFile.Unexpected("more than one page");
                number = n; page = o.Dict;
            }
            if (page == null) throw PdfFile.Unexpected("no page object");

            var m = MediaBox.Match(page);
            float left = Num(m, 1), bottom = Num(m, 2), right = Num(m, 3), top = Num(m, 4);
            float l = Math.Max(left, left + box.Left), r = Math.Min(right, left + box.Right);
            float b = Math.Max(bottom, top - box.Bottom), t = Math.Min(top, top - box.Top);   // PDF counts upwards
            if (r <= l || t <= b) throw PdfFile.Unexpected("empty crop box");
            pdf.Set(number, MediaBox.Replace(page, "/MediaBox[ " + PdfFile.Num(l) + " " + PdfFile.Num(b) + " " + PdfFile.Num(r) + " " + PdfFile.Num(t) + "]", 1), null);
        }

        private static float Num(Match m, int group) { return PdfFile.Num(m.Groups[group].Value); }
    }
}
