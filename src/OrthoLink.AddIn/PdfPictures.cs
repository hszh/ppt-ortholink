using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;

namespace OrthoLink
{
    /// <summary>
    /// Gives the pictures in an exported PDF their full sharpness back. PowerPoint stores pictures in a PDF at no more
    /// than 200 dpi (black and white ones 600) and mostly compresses them again as JPEG. The limit goes by the size on the
    /// page, so a second export with the shapes blown up holds the same pictures, in the same order, with all their pixels.
    /// From those we recognise the file each one was made from, and put that file's own pixels into the PDF. Pictures
    /// PowerPoint has altered have no such file. Those it limits to 1536 x 1024 in a PDF at any size, but not in a picture
    /// of the slide, so recoloured ones and those with 3-D effects are drawn that way (PdfExporter) and put in here; the
    /// rest (soft edges, ...) come from the second export.
    ///
    /// Recognising has to be exact: figures often show several nearly identical pictures. Looking most alike is not enough,
    /// as JPEG smooths noise away, so the compressed copy of a noisy picture can be nearer to a denoised version of it than
    /// to its own file. But PowerPoint compresses with Windows' own JPEG encoder at quality 75, and doing the same to the
    /// right file gives the very same picture, to the last bit.
    ///
    /// Two common changes, a colour made transparent and transparency as a whole, are simple enough to do to the file
    /// ourselves. Which file an altered picture comes from follows from the order.
    /// </summary>
    internal static class PdfPictures
    {
        internal const float Enough = 600;      // dpi from which nobody needs to be told that the file has more
        private const double Same = 0.02;       // mean difference per colour value, 0..255; the right file gives 0

        private sealed class Pic
        {
            public int Number, Width, Height, Mask = -1;
            public PdfFile.Obj Obj;
            public bool Jpeg { get { return Regex.IsMatch(Obj.Dict, @"/Filter\s*\[?\s*/DCTDecode"); } }
        }

        public static bool Any(PdfFile pdf) { return List(pdf).Count > 0; }

        /// <summary>Returns how many pictures are less sharp in the PDF than their files, or than dpi asks for.
        /// done: numbers of pictures that are finished already and not in the other file. dpi: how sharp they should be at most, 0 for no limit.
        /// recolor: draws the whole file with its colour changes, pixel for pixel; the flag asks for transparency.</summary>
        public static int Restore(PdfFile pdf, PdfFile large, List<SourcePicture> sources, ICollection<int> done, float dpi, Func<SourcePicture, bool, Bitmap> recolor)
        {
            List<Pic> now = List(pdf).FindAll(p => !done.Contains(p.Number)), big = List(large);
            var places = Places(pdf);
            int fromFile = 0, drawnAgain = 0, fromExport = 0, reduced = 0;
            var from = new int[now.Count];              // which of the sources each picture is, or one of these:
            const int unknown = -1, finished = -2;      // finished: shadows and glow, which PowerPoint draws
            var twin = new bool[now.Count];             // there is a larger version of it in the other PDF
            if (now.Count != big.Count) Log.Write("pictures: " + now.Count + " in the PDF, but " + big.Count + " in the enlarged one");
            for (int i = 0; i < now.Count; i++)
            {
                Pic a = now[i], b = now.Count == big.Count ? big[i] : null;
                bool shadow = !a.Jpeg && a.Mask >= 0;
                from[i] = shadow ? finished : unknown;
                if (b == null) continue;
                if (!a.Jpeg && b.Width == a.Width && b.Height == a.Height) continue;    // lossless already
                try
                {
                    if (!Belong(pdf, a, large, b)) continue;
                    var m = Find(large, b, sources, i);
                    if (m != null) { from[i] = sources.IndexOf(m.Source); Embed(pdf, a.Number, m, OnPage(places, a.Number), dpi); fromFile++; }
                    else twin[i] = !shadow;         // blown up, a shadow would look different
                }
                catch (Exception ex) { Log.Error("restore picture " + (i + 1), ex); }
            }

            var left = sources.FindAll(s => Array.IndexOf(from, sources.IndexOf(s)) < 0);
            for (int i = 0; i < now.Count; i++)
            {
                if (from[i] != unknown) continue;
                Pic p = now[i];
                var s = ByOrder(from, i, sources);
                SizeF page = OnPage(places, p.Number);
                try
                {
                    if (twin[i])
                    {
                        var m = s == null ? null : s.SeeThrough ? MakeSeeThrough(large, big[i], s) : s.Recolored ? Recolor(large, big[i], s, recolor) : null;
                        if (m != null) { Embed(pdf, p.Number, m, page, dpi); if (m.Own) fromFile++; else drawnAgain++; continue; }
                        p = big[i];
                        if (Scale(p.Width, p.Height, page, dpi) < 1) Embed(pdf, now[i].Number, Take(large, p), page, dpi);
                        else pdf.Set(now[i].Number, CopyReferences(large, pdf, p.Obj.Dict), p.Obj.Stream);
                        fromExport++;
                    }
                }
                catch (Exception ex) { Log.Error("altered picture " + (i + 1), ex); }
                if (page.Width > 0 && p.Width >= 0.95 * (dpi > 0 ? Math.Min(dpi, Enough) : Enough) / 72 * page.Width) continue;
                if (s != null ? p.Width * (double)p.Height >= 0.95 * Shown(s).Width * Shown(s).Height : !LessThanFile(p, left)) continue;
                Log.Write("picture " + (i + 1) + " has " + p.Width + " x " + p.Height + ", less than its file");
                reduced++;
            }
            Log.Write("pictures: " + fromFile + " from their files, " + drawnAgain + " drawn again, " + fromExport + " from the enlarged export, " + reduced + " less sharp than their files" + (dpi > 0 ? ", limit " + dpi + " dpi" : ""));
            return reduced;
        }

        // ------------------------------------------------------------ where the pictures are on the page

        /// <summary>For each picture, by number, the transformations it is drawn with ("a b c d e f cm" of the page).</summary>
        private static Dictionary<int, List<float[]>> Places(PdfFile pdf)
        {
            var places = new Dictionary<int, List<float[]>>();
            foreach (int n in pdf.Numbers)
            {
                var o = pdf.Get(n);
                if (o == null || o.Stream != null || !Regex.IsMatch(o.Dict, @"/Type\s*/Page\b")) continue;
                var contents = Regex.Match(o.Dict, @"/Contents\s+(\d+)\s+0\s+R");
                if (!contents.Success) continue;
                string text = Encoding.ASCII.GetString(Inflate(pdf.Get(int.Parse(contents.Groups[1].Value))));
                const string number = @"(-?[\d.]+)\s+";
                foreach (System.Text.RegularExpressions.Match m in Regex.Matches(text, number + number + number + number + number + number + @"cm\s*/(\w+)\s+Do\b"))
                {
                    var name = Regex.Match(o.Dict, "/" + m.Groups[7].Value + @"\s+(\d+)\s+0\s+R");
                    if (!name.Success) continue;
                    var to = new float[6];
                    for (int i = 0; i < 6; i++) to[i] = PdfFile.Num(m.Groups[i + 1].Value);
                    int picture = int.Parse(name.Groups[1].Value);
                    if (!places.ContainsKey(picture)) places[picture] = new List<float[]>();
                    places[picture].Add(to);
                }
            }
            return places;
        }

        /// <summary>The largest size, in pt, at which the picture is shown; empty when it is not on the page directly.</summary>
        private static SizeF OnPage(Dictionary<int, List<float[]>> places, int picture)
        {
            var size = SizeF.Empty;
            List<float[]> all;
            if (places.TryGetValue(picture, out all))
                foreach (var m in all)
                    size = new SizeF(Math.Max(size.Width, (float)Math.Sqrt(m[0] * m[0] + m[1] * m[1])), Math.Max(size.Height, (float)Math.Sqrt(m[2] * m[2] + m[3] * m[3])));
            return size;
        }

        /// <summary>Upright pictures with transparency, which is how PowerPoint stores shapes with 3-D effects: picture number
        /// and place, in pt from the top left corner of a page as high as given.</summary>
        public static List<KeyValuePair<int, RectangleF>> Drawings(PdfFile pdf, float pageHeight)
        {
            var list = new List<KeyValuePair<int, RectangleF>>();
            var places = Places(pdf);
            foreach (var p in List(pdf))
                if (p.Mask >= 0 && places.ContainsKey(p.Number))
                    foreach (var m in places[p.Number])
                        if (Math.Abs(m[1]) + Math.Abs(m[2]) < 0.01 && m[0] > 0 && m[3] > 0)
                            list.Add(new KeyValuePair<int, RectangleF>(p.Number, new RectangleF(m[4], pageHeight - m[5] - m[3], m[0], m[3])));
            return list;
        }

        /// <summary>Mean difference, 0..255, between a drawing and a picture of the PDF, and the largest one in any place.</summary>
        public static double Compare(PdfFile pdf, int number, Bitmap drawing, out double worst)
        {
            var m = new Match { Pixels = drawing, Width = drawing.Width, Height = drawing.Height, Alpha = true };
            double alpha;
            return Math.Max(Differ(m, pdf, List(pdf).Find(q => q.Number == number), out alpha, out worst), alpha);
        }

        /// <summary>Put a drawing in the place of a picture, reduced to size, if both show the same.</summary>
        public static bool Replace(PdfFile pdf, int number, Bitmap drawing, Size size, float dpi)
        {
            var p = List(pdf).Find(q => q.Number == number);
            if (p == null || size.Width <= p.Width) return false;
            var m = new Match { Pixels = Resize(drawing, new RectangleF(0, 0, drawing.Width, drawing.Height), size), Width = size.Width, Height = size.Height, Alpha = true };
            if (!Alike(m, pdf, p, 4)) { m.Pixels.Dispose(); return false; }
            Embed(pdf, number, m, SizeF.Empty, dpi);
            return true;
        }

        /// <summary>b shows the same as a, and is at least as large.</summary>
        private static bool Belong(PdfFile pdf, Pic a, PdfFile large, Pic b)
        {
            if ((a.Mask < 0) != (b.Mask < 0) || b.Width < a.Width || b.Height < a.Height) return false;
            // same proportions, allowing for the smaller one's rounding to whole pixels
            if (Math.Abs(a.Width / (double)b.Width - a.Height / (double)b.Height) * Math.Max(b.Width, b.Height) > 2.5 * Math.Max(1, b.Width / (double)a.Width)) return false;
            using (var pa = Decode(pdf, a)) using (var pb = Decode(large, b))
                if (Difference(Thumb(pa, null, 0, 0), Thumb(pb, null, 0, 0)) > 10) return false;
            return a.Mask < 0 || Difference(Thumb(null, Mask(pdf, a), a.Width, a.Height), Thumb(null, Mask(large, b), b.Width, b.Height)) <= 10;
        }

        /// <summary>The pictures in the PDF come in the same order as the files: if there are as many unknown ones between two
        /// recognised pictures as there are files between theirs, each belongs to one of them.</summary>
        private static SourcePicture ByOrder(int[] from, int i, List<SourcePicture> sources)
        {
            int start = i, end = i, before = 0, all = 1;
            while (--start >= 0 && from[start] < 0) if (from[start] == -1) { before++; all++; }
            while (++end < from.Length && from[end] < 0) if (from[end] == -1) all++;
            int first = start < 0 ? 0 : from[start] + 1, next = end == from.Length ? sources.Count : from[end];
            return next - first == all ? sources[first + before] : null;
        }

        /// <summary>Pixels of the part that shows.</summary>
        private static SizeF Shown(SourcePicture s)
        {
            return new SizeF((float)(s.Pixels.Width * (1 - Math.Max(0, s.L) - Math.Max(0, s.R))), (float)(s.Pixels.Height * (1 - Math.Max(0, s.T) - Math.Max(0, s.B))));
        }

        /// <summary>The file with its transparent colour and transparency applied, or null when that does not look like what
        /// PowerPoint made of it. Alike is all it can be: PowerPoint makes the picture smaller first and then looks for
        /// the colour, which leaves a fringe around thin lines.</summary>
        private static unsafe Match MakeSeeThrough(PdfFile pdf, Pic p, SourcePicture s)
        {
            var file = ToArgb(s.Data);
            var d = file.LockBits(new Rectangle(0, 0, file.Width, file.Height), ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
            for (int y = 0; y < file.Height; y++)
            {
                byte* a = (byte*)d.Scan0 + (long)y * d.Stride;
                for (int x = 0; x < file.Width; x++, a += 4)
                {
                    a[3] = (a[2] << 16 | a[1] << 8 | a[0]) == s.Key ? (byte)0 : (byte)Math.Round(a[3] * s.Opacity);
                }
            }
            file.UnlockBits(d);
            return Part(file, s, p.Mask >= 0, true, pdf, p);     // a colour that does not occur leaves the picture opaque
        }

        /// <summary>The file with its colour changes, drawn by PowerPoint.</summary>
        private static Match Recolor(PdfFile pdf, Pic p, SourcePicture s, Func<SourcePicture, bool, Bitmap> draw)
        {
            var file = draw(s, p.Mask >= 0);
            return file == null ? null : Part(file, s, p.Mask >= 0, false, pdf, p);
        }

        /// <summary>The part of the altered file that shows, or null (and file is disposed of) when it does not look like p.</summary>
        private static Match Part(Bitmap file, SourcePicture s, bool alpha, bool own, PdfFile pdf, Pic p)
        {
            int x = (int)Math.Round(Math.Max(0, s.L) * file.Width), y = (int)Math.Round(Math.Max(0, s.T) * file.Height);
            int w = Math.Min(file.Width - x, (int)Math.Round(Shown(s).Width)), h = Math.Min(file.Height - y, (int)Math.Round(Shown(s).Height));
            var m = new Match { Source = s, Pixels = file, X = x, Y = y, Width = w, Height = h, Alpha = alpha, Own = own };
            if (w >= 1 && h >= 1 && Math.Abs(w * (double)p.Height / h / p.Width - 1) <= 0.01 + 1.0 / p.Width + 1.0 / p.Height && Alike(m, pdf, p, 10)) return m;
            file.Dispose();
            return null;
        }

        /// <summary>m shows the same as picture p.</summary>
        private static bool Alike(Match m, PdfFile pdf, Pic p, double limit)
        {
            if (m.Alpha != p.Mask >= 0) return false;
            double alpha, worst, color = Differ(m, pdf, p, out alpha, out worst);
            if (color <= limit && alpha <= limit) return true;
            Log.Write("altered picture looks different: " + color.ToString("0.0") + ", " + alpha.ToString("0.0"));
            return false;
        }

        /// <summary>Mean difference (0..255) of the thumbnails, for the colours and the transparency; worst: in any one place.</summary>
        private static unsafe double Differ(Match m, PdfFile pdf, Pic p, out double alpha, out double worst)
        {
            var mask = new byte[(long)m.Width * m.Height];
            using (var seen = new Bitmap(m.Width, m.Height, PixelFormat.Format24bppRgb))
            {
                var f = m.Pixels.LockBits(new Rectangle(m.X, m.Y, m.Width, m.Height), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                var o = seen.LockBits(new Rectangle(0, 0, m.Width, m.Height), ImageLockMode.WriteOnly, PixelFormat.Format24bppRgb);
                try
                {
                    for (int y = 0; y < m.Height; y++)
                    {
                        byte* a = (byte*)f.Scan0 + (long)y * f.Stride, b = (byte*)o.Scan0 + (long)y * o.Stride;
                        for (int x = 0; x < m.Width; x++, a += 4, b += 3)
                        {
                            int v = m.Alpha ? a[3] : 255;
                            mask[(long)y * m.Width + x] = (byte)v;
                            for (int c = 0; c < 3; c++) b[c] = (byte)(a[c] * v / 255);
                        }
                    }
                }
                finally { m.Pixels.UnlockBits(f); seen.UnlockBits(o); }
                using (var made = Decode(pdf, p))
                {
                    float[] one = Thumb(seen, null, 0, 0), two = Thumb(made, null, 0, 0);
                    worst = 0;
                    for (int i = 0; i < one.Length; i++) if (one[i] >= 0 && two[i] >= 0) worst = Math.Max(worst, Math.Abs(one[i] - two[i]));
                    alpha = !m.Alpha ? 0 : Difference(Thumb(null, mask, m.Width, m.Height), Thumb(null, Mask(pdf, p), p.Width, p.Height));
                    return Difference(one, two);
                }
            }
        }

        /// <summary>Going by the proportions, p comes from one of these files but has fewer pixels: PowerPoint does that to
        /// pictures with changed brightness, for example, whatever their size.</summary>
        private static bool LessThanFile(Pic p, List<SourcePicture> sources)
        {
            bool found = false;
            foreach (var s in sources)
            {
                double w = Shown(s).Width, h = Shown(s).Height;
                if (Math.Abs(w / h * p.Height / p.Width - 1) > 0.01) continue;
                if (p.Width >= 0.98 * w) return false;
                found = true;
            }
            return found;
        }

        /// <summary>dict with every object it refers to copied over to the other file.</summary>
        private static string CopyReferences(PdfFile from, PdfFile to, string dict)
        {
            return Regex.Replace(dict, @"(\d+)\s+0\s+R\b", m =>
            {
                var o = from.Get(int.Parse(m.Groups[1].Value));
                if (o == null) throw PdfFile.Unexpected("reference in a picture");
                return to.Add(CopyReferences(from, to, o.Dict), o.Stream) + " 0 R";
            });
        }

        // ------------------------------------------------------------ which file is it?

        private sealed class Match
        {
            public SourcePicture Source;
            public Bitmap Pixels;                       // 32 bit ARGB, of which this part counts:
            public int X, Y, Width, Height;
            public bool Alpha;                          // has transparency
            public bool Own;                            // the colours are the file's own
        }

        /// <summary>The file this picture was made from, or null. position: where it comes in drawing order, to try the
        /// likely one first.</summary>
        private static Match Find(PdfFile pdf, Pic p, List<SourcePicture> sources, int position)
        {
            var order = new List<SourcePicture>(sources.FindAll(s => s.Plain && !s.Solid && Fits(s, p)));
            order.Sort((x, y) => Math.Abs(sources.IndexOf(x) - position).CompareTo(Math.Abs(sources.IndexOf(y) - position)));
            if (order.Count == 0) return null;
            Match best = null;
            double least = double.MaxValue;
            byte[] mask = Mask(pdf, p);
            using (var picture = Decode(pdf, p))
                foreach (var s in order)
                {
                    double error;
                    var m = Compare(picture, mask, p.Jpeg, s, out error);
                    if (m == null) continue;
                    if (error >= least) { m.Pixels.Dispose(); continue; }
                    if (best != null) best.Pixels.Dispose();
                    best = m; least = error;
                    if (error == 0) break;
                }
            if (best != null && least <= Same) return best;
            Log.Write("picture " + p.Width + " x " + p.Height + " is none of the files, least difference " + (best == null ? "-" : least.ToString("0.000")));
            if (best != null) best.Pixels.Dispose();
            return null;
        }

        /// <summary>The part of the file that shows has as many pixels as p.</summary>
        private static bool Fits(SourcePicture s, Pic p)
        {
            // a frame can also be larger than the picture (cropped by less than nothing); the PDF has the picture only
            double room = s.Cropped ? 2.01 : 0.01;
            return Math.Abs(Shown(s).Width - p.Width) <= room && Math.Abs(Shown(s).Height - p.Height) <= room;
        }

        private static Match Compare(Bitmap picture, byte[] mask, bool jpeg, SourcePicture s, out double error)
        {
            error = double.MaxValue;
            var file = ToArgb(s.Data);
            Match m = null;
            try
            {
                bool alpha = HasAlpha(file);
                if (alpha != (mask != null)) return null;
                int x0 = (int)Math.Round(Math.Max(0, s.L) * file.Width), y0 = (int)Math.Round(Math.Max(0, s.T) * file.Height), reach = s.Cropped ? 2 : 0, bx = -1, by = -1;
                double rough = double.MaxValue;
                for (int y = y0 - reach; y <= y0 + reach; y++)
                    for (int x = x0 - reach; x <= x0 + reach; x++)
                    {
                        if (x < 0 || y < 0 || x + picture.Width > file.Width || y + picture.Height > file.Height) continue;
                        double e = Rough(picture, mask, file, x, y);
                        if (e < rough) { rough = e; bx = x; by = y; }
                    }
                if (bx < 0 || rough > 20) return null;
                error = Exact(picture, mask, jpeg, file, bx, by);
                return m = new Match { Source = s, Pixels = file, X = bx, Y = by, Width = picture.Width, Height = picture.Height, Alpha = alpha, Own = true };
            }
            finally { if (m == null) file.Dispose(); }
        }

        /// <summary>Mean difference in brightness, 0..255, from a sample: enough to find the crop's exact pixel.
        /// Pictures with transparency are stored multiplied by it, so the file is treated the same way first.</summary>
        private static unsafe double Rough(Bitmap picture, byte[] mask, Bitmap file, int x0, int y0)
        {
            int w = picture.Width, h = picture.Height, step = Math.Max(1, (int)Math.Sqrt(w * (double)h / 60000));
            var p = picture.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format24bppRgb);
            var f = file.LockBits(new Rectangle(0, 0, file.Width, file.Height), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            try
            {
                double sum = 0; long n = 0;
                for (int y = 0; y < h; y += step)
                {
                    byte* a = (byte*)p.Scan0 + (long)y * p.Stride, b = (byte*)f.Scan0 + (long)(y + y0) * f.Stride + 4L * x0;
                    for (int x = y / step % step; x < w; x += step, n++)
                    {
                        byte* c = a + 3 * x, d = b + 4 * x;
                        double one = .114 * c[0] + .587 * c[1] + .299 * c[2], two = .114 * d[0] + .587 * d[1] + .299 * d[2];
                        if (mask != null) two *= d[3] / 255.0;
                        sum += Math.Abs(one - two);
                    }
                }
                return n == 0 ? 0 : sum / n;
            }
            finally { picture.UnlockBits(p); file.UnlockBits(f); }
        }

        /// <summary>Do to that part of the file what PowerPoint does, and return the mean difference to the picture.</summary>
        private static unsafe double Exact(Bitmap picture, byte[] mask, bool jpeg, Bitmap file, int x0, int y0)
        {
            int w = picture.Width, h = picture.Height;
            using (var part = new Bitmap(w, h, PixelFormat.Format24bppRgb))
            {
                double alphaError = 0;
                var f = file.LockBits(new Rectangle(x0, y0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                var o = part.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.WriteOnly, PixelFormat.Format24bppRgb);
                try
                {
                    for (int y = 0; y < h; y++)
                    {
                        byte* a = (byte*)f.Scan0 + (long)y * f.Stride, b = (byte*)o.Scan0 + (long)y * o.Stride;
                        for (int x = 0; x < w; x++, a += 4, b += 3)
                        {
                            if (mask == null) { b[0] = a[0]; b[1] = a[1]; b[2] = a[2]; continue; }
                            int v = a[3];
                            for (int c = 0; c < 3; c++) b[c] = (byte)(a[c] * v / 255);
                            alphaError += Math.Abs(mask[(long)y * w + x] - v);
                        }
                    }
                }
                finally { file.UnlockBits(f); part.UnlockBits(o); }
                alphaError /= (double)w * h;
                if (!jpeg) return alphaError + PixelDifference(picture, part);

                using (var s = new MemoryStream())
                {
                    SaveJpeg(part, s, 75);
                    using (var copy = new Bitmap(s)) return alphaError + PixelDifference(picture, copy);
                }
            }
        }

        private static unsafe double PixelDifference(Bitmap one, Bitmap two)
        {
            int w = one.Width, h = one.Height;
            var p = one.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format24bppRgb);
            var c = two.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format24bppRgb);
            try
            {
                long sum = 0;
                for (int y = 0; y < h; y++)
                {
                    byte* a = (byte*)p.Scan0 + (long)y * p.Stride, b = (byte*)c.Scan0 + (long)y * c.Stride;
                    for (int x = 0; x < 3 * w; x++) sum += Math.Abs(a[x] - b[x]);
                }
                return sum / (3.0 * w * h);
            }
            finally { one.UnlockBits(p); two.UnlockBits(c); }
        }

        // ------------------------------------------------------------ writing a file's pixels into the PDF

        /// <summary>page: size on the page, in pt. With a dpi limit the point is a small file, so then the picture is made
        /// smaller where it exceeds the limit, and stored as JPEG where that takes less room.</summary>
        private static void Embed(PdfFile pdf, int number, Match m, SizeF page, float dpi)
        {
            double k = Scale(m.Width, m.Height, page, dpi);
            if (k < 1)
            {
                var size = new Size(Math.Max(1, (int)Math.Ceiling(m.Width * k)), Math.Max(1, (int)Math.Ceiling(m.Height * k)));
                using (m.Pixels) m = new Match { Pixels = Resize(m.Pixels, new RectangleF(m.X, m.Y, m.Width, m.Height), size), Width = size.Width, Height = size.Height, Alpha = m.Alpha };
            }
            using (m.Pixels)
            {
                string head = "<</Type/XObject/Subtype/Image/Width " + m.Width + "/Height " + m.Height + "/Interpolate true", format = null;
                byte[] data = null;
                bool whole = m.Own && !m.Source.Cropped;
                if (whole) data = PlainJpeg(m.Source.Data, out format);
                if (data == null && !(m.Alpha && Spread(m)) && whole) data = PlainPng(m.Source.Data, out format);
                if (data == null) { data = Pack(m, false); format = Packed("/DeviceRGB", 3, 8, m.Width); }
                if (dpi > 0)
                {
                    var jpeg = Jpeg(m);
                    if (jpeg.Length < data.Length) { data = jpeg; format = "/ColorSpace/DeviceRGB/BitsPerComponent 8/Filter/DCTDecode"; }
                }
                if (m.Alpha) head += "/SMask " + pdf.Add(head + Packed("/DeviceGray", 1, 8, m.Width) + ">>", Pack(m, true)) + " 0 R";
                pdf.Set(number, head + format + ">>", data);
            }
        }

        /// <summary>Give fully transparent pixels the colour of the nearest visible one. Many viewers reduce colours and
        /// transparency separately; whatever is under the transparent parts then shows, and thin lines turn pale or grey.
        /// Returns whether there are such pixels.</summary>
        private static unsafe bool Spread(Match m)
        {
            int w = m.Width, h = m.Height;
            var d = m.Pixels.LockBits(new Rectangle(m.X, m.Y, w, h), ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
            try
            {
                const int far = int.MaxValue / 2;
                var steps = new int[(long)w * h];     // to the nearest visible pixel found so far
                bool any = false;
                fixed (int* s0 = steps)
                {
                    int row = d.Stride / 4;
                    for (int y = 0; y < h; y++)
                    {
                        int* p = (int*)d.Scan0 + (long)y * row, s = s0 + (long)y * w;
                        for (int x = 0; x < w; x++)
                        {
                            if ((p[x] >> 24 & 255) != 0) continue;      // 0 steps
                            any = true;
                            s[x] = far;
                            if (x > 0 && s[x - 1] + 1 < s[x]) { s[x] = s[x - 1] + 1; p[x] = p[x - 1] & 0xFFFFFF; }
                            if (y > 0 && s[x - w] + 1 < s[x]) { s[x] = s[x - w] + 1; p[x] = p[x - row] & 0xFFFFFF; }
                        }
                    }
                    if (!any) return false;
                    for (int y = h - 1; y >= 0; y--)
                    {
                        int* p = (int*)d.Scan0 + (long)y * row, s = s0 + (long)y * w;
                        for (int x = w - 1; x >= 0; x--)
                        {
                            if (s[x] == 0) continue;
                            if (x < w - 1 && s[x + 1] + 1 < s[x]) { s[x] = s[x + 1] + 1; p[x] = p[x + 1] & 0xFFFFFF; }
                            if (y < h - 1 && s[x + w] + 1 < s[x]) { s[x] = s[x + w] + 1; p[x] = p[x + row] & 0xFFFFFF; }
                        }
                    }
                }
                return true;
            }
            finally { m.Pixels.UnlockBits(d); }
        }

        /// <summary>How much smaller to make a picture of w x h pixels to stay within dpi, 1 for not at all.</summary>
        private static double Scale(int w, int h, SizeF page, float dpi)
        {
            if (dpi <= 0 || page.Width <= 0 || page.Height <= 0) return 1;
            double k = dpi / 72 * Math.Max(page.Width / w, page.Height / h);
            return k < 0.95 ? k : 1;
        }

        private static Bitmap Resize(Bitmap b, RectangleF part, Size size)
        {
            using (var o = new Bitmap(size.Width, size.Height, PixelFormat.Format32bppPArgb))
            {
                using (var g = Graphics.FromImage(o))
                using (var edge = new ImageAttributes())
                {
                    g.CompositingMode = CompositingMode.SourceCopy;
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    edge.SetWrapMode(WrapMode.TileFlipXY);       // or the outermost pixels would fade
                    g.DrawImage(b, new Rectangle(Point.Empty, size), part.X, part.Y, part.Width, part.Height, GraphicsUnit.Pixel, edge);
                }
                return Copy(o, new Rectangle(Point.Empty, size));
            }
        }

        private static unsafe byte[] Jpeg(Match m)
        {
            using (var part = new Bitmap(m.Width, m.Height, PixelFormat.Format24bppRgb))
            using (var s = new MemoryStream())
            {
                var f = m.Pixels.LockBits(new Rectangle(m.X, m.Y, m.Width, m.Height), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                var o = part.LockBits(new Rectangle(0, 0, m.Width, m.Height), ImageLockMode.WriteOnly, PixelFormat.Format24bppRgb);
                for (int y = 0; y < m.Height; y++)
                {
                    byte* a = (byte*)f.Scan0 + (long)y * f.Stride, b = (byte*)o.Scan0 + (long)y * o.Stride;
                    for (int x = 0; x < m.Width; x++, a += 4, b += 3) { b[0] = a[0]; b[1] = a[1]; b[2] = a[2]; }
                }
                m.Pixels.UnlockBits(f); part.UnlockBits(o);
                SaveJpeg(part, s, 90);
                return s.ToArray();
            }
        }

        private static void SaveJpeg(Bitmap b, Stream to, long quality)
        {
            using (var q = new EncoderParameters(1))
            {
                q.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, quality);
                b.Save(to, Array.Find(ImageCodecInfo.GetImageEncoders(), c => c.FormatID == ImageFormat.Jpeg.Guid), q);
            }
        }

        private static string Packed(string colors, int channels, int bits, int width)
        {
            return "/ColorSpace" + colors + "/BitsPerComponent " + bits + "/Filter/FlateDecode/DecodeParms<</Predictor 15/Colors " + channels +
                   "/BitsPerComponent " + bits + "/Columns " + width + ">>";
        }

        /// <summary>The JPEG file as it is, minus camera data, GPS position, previews and comments. Null when it is not a
        /// JPEG a PDF can show directly.</summary>
        private static byte[] PlainJpeg(byte[] d, out string format)
        {
            format = null;
            if (d.Length < 4 || d[0] != 0xFF || d[1] != 0xD8) return null;
            int channels = 0;
            using (var o = new MemoryStream(d.Length))
            {
                o.Write(d, 0, 2);
                for (int p = 2; p + 4 <= d.Length; )
                {
                    if (d[p] != 0xFF) return null;
                    byte kind = d[p + 1];
                    if (kind == 0xFF) { p++; continue; }     // padding
                    int length = 2 + (d[p + 2] << 8 | d[p + 3]);
                    if (p + length > d.Length) return null;
                    if (kind >= 0xC0 && kind <= 0xCF && kind != 0xC4 && kind != 0xC8 && kind != 0xCC)
                    {
                        if (kind > 0xC2 || d[p + 4] != 8) return null;        // unusual kinds of JPEG
                        channels = d[p + 9];
                        if (channels != 1 && channels != 3) return null;      // CMYK
                    }
                    if (kind == 0xDA)                                         // the picture itself, up to the end mark
                    {
                        if (channels == 0) return null;
                        int end = d.Length;
                        while (end > p + length && !(d[end - 2] == 0xFF && d[end - 1] == 0xD9)) end--;
                        if (end <= p + length) return null;
                        // phones append further pictures (depth map, video); those must not come along
                        for (int i = p + length; i + 2 < end; i++) if (d[i] == 0xFF && d[i + 1] == 0xD8 && d[i + 2] == 0xFF) return null;
                        o.Write(d, p, end - p);
                        format = "/ColorSpace/" + (channels == 1 ? "DeviceGray" : "DeviceRGB") + "/BitsPerComponent 8/Filter/DCTDecode";
                        return o.ToArray();
                    }
                    bool drop = kind == 0xFE || (kind >= 0xE1 && kind <= 0xEF && kind != 0xEE);   // keep JFIF and Adobe's colour mark
                    if (!drop) o.Write(d, p, length);
                    p += length;
                }
                return null;
            }
        }

        /// <summary>The pixel data of a PNG file as it is: PDF knows the same compression. Null for the kinds that need
        /// converting (transparency, 16 bits, interlaced, own colour profile).</summary>
        private static byte[] PlainPng(byte[] d, out string format)
        {
            format = null;
            if (d.Length < 33 || d[0] != 0x89 || d[1] != 'P' || d[2] != 'N' || d[3] != 'G') return null;
            int width = Big(d, 16), bits = d[24], kind = d[25];
            if (bits > 8 || d[28] != 0 || (kind != 0 && kind != 2 && kind != 3)) return null;
            string colors = kind == 0 ? "/DeviceGray" : kind == 2 ? "/DeviceRGB" : null;
            using (var o = new MemoryStream(d.Length))
            {
                for (int p = 8; p + 12 <= d.Length; )
                {
                    int length = Big(d, p);
                    if (length < 0 || p + 12L + length > d.Length) return null;
                    string name = Encoding.ASCII.GetString(d, p + 4, 4);
                    if (name == "tRNS" || name == "iCCP" || (name == "gAMA" && Math.Abs(Big(d, p + 8) - 45455) > 500)) return null;
                    if (name == "PLTE" && kind == 3)
                        colors = "[/Indexed/DeviceRGB " + (length / 3 - 1) + "<" + BitConverter.ToString(d, p + 8, length).Replace("-", "") + ">]";
                    if (name == "IDAT") o.Write(d, p + 8, length);
                    if (name == "IEND") break;
                    p += 12 + length;
                }
                if (colors == null || o.Length == 0) return null;
                format = Packed(colors, kind == 2 ? 3 : 1, bits, width);
                return o.ToArray();
            }
        }

        private static int Big(byte[] d, int p) { return d[p] << 24 | d[p + 1] << 16 | d[p + 2] << 8 | d[p + 3]; }

        /// <summary>Lossless: each row as differences to its neighbours (the PNG filters Sub, Up and Paeth, whichever leaves
        /// least), then zlib.</summary>
        private static unsafe byte[] Pack(Match m, bool alpha)
        {
            int n = alpha ? 1 : 3, row = m.Width * n;
            uint s1 = 1, s2 = 0;    // zlib's checksum (Adler-32)
            using (var o = new MemoryStream())
            {
                o.WriteByte(0x78); o.WriteByte(0x9C);
                var data = m.Pixels.LockBits(new Rectangle(m.X, m.Y, m.Width, m.Height), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                try
                {
                    using (var z = new DeflateStream(o, CompressionLevel.Optimal, true))
                    {
                        // n zero bytes in front stand for the pixel left of the first one
                        byte[] now = new byte[row + n], up = new byte[row + n], sub = new byte[row + 1], above = new byte[row + 1], paeth = new byte[row + 1];
                        sub[0] = 1; above[0] = 2; paeth[0] = 4;
                        for (int y = 0; y < m.Height; y++)
                        {
                            byte* p = (byte*)data.Scan0 + (long)y * data.Stride;
                            if (alpha) for (int x = 0; x < m.Width; x++) now[1 + x] = p[4 * x + 3];
                            else for (int x = 0, i = 3; x < m.Width; x++, p += 4, i += 3) { now[i] = p[2]; now[i + 1] = p[1]; now[i + 2] = p[0]; }
                            long costSub = 0, costUp = 0, costPaeth = 0;
                            fixed (byte* cur = now, old = up, a1 = sub, a2 = above, a4 = paeth)
                                for (int i = 1; i <= row; i++)
                                {
                                    int v = cur[i + n - 1], left = cur[i - 1], top = old[i + n - 1], corner = old[i - 1];
                                    int pa = top - corner, pb = left - corner, pc = pa + pb;
                                    if (pa < 0) pa = -pa; if (pb < 0) pb = -pb; if (pc < 0) pc = -pc;
                                    byte f1 = (byte)(v - left), f2 = (byte)(v - top), f4 = (byte)(v - (pa <= pb && pa <= pc ? left : pb <= pc ? top : corner));
                                    a1[i] = f1; a2[i] = f2; a4[i] = f4;
                                    costSub += f1 < 128 ? f1 : 256 - f1; costUp += f2 < 128 ? f2 : 256 - f2; costPaeth += f4 < 128 ? f4 : 256 - f4;
                                }
                            var best = costPaeth <= costSub && costPaeth <= costUp ? paeth : costSub <= costUp ? sub : above;
                            z.Write(best, 0, best.Length);
                            for (int i = 0; i < best.Length; )
                            {
                                int stop = Math.Min(best.Length, i + 3800);     // as far as the sums stay below 2^32
                                for (; i < stop; i++) { s1 += best[i]; s2 += s1; }
                                s1 %= 65521; s2 %= 65521;
                            }
                            var swap = up; up = now; now = swap;
                        }
                    }
                }
                finally { m.Pixels.UnlockBits(data); }
                uint sum = s2 << 16 | s1;
                for (int shift = 24; shift >= 0; shift -= 8) o.WriteByte((byte)(sum >> shift));
                return o.ToArray();
            }
        }

        // ------------------------------------------------------------ reading pictures

        /// <summary>All pictures of the file in the order PowerPoint drew them, without the masks that belong to them.</summary>
        private static List<Pic> List(PdfFile pdf)
        {
            var list = new List<Pic>();
            var masks = new HashSet<int>();
            foreach (int n in pdf.Numbers)
            {
                var o = pdf.Get(n);
                if (o == null || o.Stream == null || !Regex.IsMatch(o.Dict, @"/Subtype\s*/Image\b")) continue;
                var p = new Pic { Number = n, Obj = o, Width = Int(o.Dict, "Width"), Height = Int(o.Dict, "Height") };
                p.Mask = MaskOf(o);
                masks.Add(p.Mask);
                masks.Add(MaskOf(pdf.Original(n)));     // of a picture that has been replaced
                list.Add(p);
            }
            list.RemoveAll(p => masks.Contains(p.Number));
            return list;
        }

        private static int MaskOf(PdfFile.Obj picture)
        {
            var m = Regex.Match(picture.Dict, @"/SMask\s+(\d+)\s+0\s+R");
            return m.Success ? int.Parse(m.Groups[1].Value) : -1;
        }

        private static int Int(string dict, string key)
        {
            var m = Regex.Match(dict, "/" + key + @"\s+(\d+)");
            if (!m.Success) throw PdfFile.Unexpected("picture without " + key);
            return int.Parse(m.Groups[1].Value);
        }

        private static byte[] Inflate(PdfFile.Obj o)
        {
            if (!Regex.IsMatch(o.Dict, @"/Filter")) return o.Stream;
            if (!Regex.IsMatch(o.Dict, @"/Filter\s*\[?\s*/FlateDecode\b") || o.Dict.Contains("/DecodeParms")) throw PdfFile.Unexpected("picture " + o.Dict);
            using (var z = new DeflateStream(new MemoryStream(o.Stream, 2, o.Stream.Length - 2), CompressionMode.Decompress))
            using (var all = new MemoryStream()) { z.CopyTo(all); return all.ToArray(); }
        }

        private static byte[] Mask(PdfFile pdf, Pic p)
        {
            if (p.Mask < 0) return null;
            var o = pdf.Get(p.Mask);
            var all = Inflate(o);
            if (Int(o.Dict, "Width") != p.Width || Int(o.Dict, "Height") != p.Height || Int(o.Dict, "BitsPerComponent") != 8 ||
                all.Length < (long)p.Width * p.Height) throw PdfFile.Unexpected("picture mask");
            return all;
        }

        private static unsafe Bitmap Decode(PdfFile pdf, Pic p)
        {
            Bitmap b;
            if (p.Jpeg)
            {
                b = new Bitmap(new MemoryStream(p.Obj.Stream));
                if (b.Width != p.Width || b.Height != p.Height) { b.Dispose(); throw PdfFile.Unexpected("picture size"); }
                return b;
            }
            var raw = Inflate(p.Obj);
            int bits = Int(p.Obj.Dict, "BitsPerComponent");
            var index = Regex.Match(p.Obj.Dict, @"/ColorSpace\s*\[\s*/Indexed\s*/DeviceRGB\s+(\d+)\s+(\d+)\s+0\s+R\s*\]");
            bool rgb = Regex.IsMatch(p.Obj.Dict, @"/ColorSpace\s*/DeviceRGB\b"), gray = Regex.IsMatch(p.Obj.Dict, @"/ColorSpace\s*/DeviceGray\b");
            byte[] colors = null;
            if (index.Success) colors = Inflate(pdf.Get(int.Parse(index.Groups[2].Value)));
            else if (gray)
            {
                colors = new byte[3 << bits];
                for (int i = 0; i < colors.Length; i++) colors[i] = (byte)(i / 3 * 255 / ((1 << bits) - 1));
            }
            long row = ((long)p.Width * bits * (rgb ? 3 : 1) + 7) / 8;
            if ((!rgb && colors == null) || (rgb && bits != 8) || bits > 8 || raw.Length < row * p.Height) throw PdfFile.Unexpected("picture " + p.Obj.Dict);
            b = new Bitmap(p.Width, p.Height, PixelFormat.Format24bppRgb);
            var d = b.LockBits(new Rectangle(0, 0, p.Width, p.Height), ImageLockMode.WriteOnly, PixelFormat.Format24bppRgb);
            try
            {
                for (int y = 0; y < p.Height; y++)
                {
                    byte* o = (byte*)d.Scan0 + (long)y * d.Stride;
                    long at = y * row;
                    for (int x = 0; x < p.Width; x++, o += 3)
                    {
                        if (rgb) { o[2] = raw[at++]; o[1] = raw[at++]; o[0] = raw[at++]; continue; }
                        int v = raw[at + (long)x * bits / 8] >> (8 - bits - x * bits % 8) & ((1 << bits) - 1);
                        if (3 * v + 2 < colors.Length) { o[2] = colors[3 * v]; o[1] = colors[3 * v + 1]; o[0] = colors[3 * v + 2]; }
                    }
                }
            }
            finally { b.UnlockBits(d); }
            return b;
        }

        /// <summary>A picture out of a PDF, with its transparency.</summary>
        private static unsafe Match Take(PdfFile pdf, Pic p)
        {
            var mask = Mask(pdf, p);
            Bitmap b;
            using (var d = Decode(pdf, p)) b = Copy(d, new Rectangle(0, 0, p.Width, p.Height));
            if (mask != null)
            {
                var o = b.LockBits(new Rectangle(0, 0, p.Width, p.Height), ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
                for (int y = 0; y < p.Height; y++)
                {
                    byte* c = (byte*)o.Scan0 + (long)y * o.Stride;
                    for (int x = 0; x < p.Width; x++, c += 4)
                    {
                        int v = c[3] = mask[(long)y * p.Width + x];       // the colours are stored multiplied by it
                        if (v > 0) for (int i = 0; i < 3; i++) c[i] = (byte)Math.Min(255, c[i] * 255 / v);
                    }
                }
                b.UnlockBits(o);
            }
            return new Match { Pixels = b, Width = p.Width, Height = p.Height, Alpha = mask != null };
        }

        private static Bitmap ToArgb(byte[] file)
        {
            using (var s = new MemoryStream(file)) using (var b = new Bitmap(s, false)) return Copy(b, new Rectangle(0, 0, b.Width, b.Height));
        }

        /// <summary>Part of a picture as 32 bit ARGB. Bitmap.Clone would keep the file it came from open.</summary>
        internal static unsafe Bitmap Copy(Bitmap b, Rectangle part)
        {
            var copy = new Bitmap(part.Width, part.Height, PixelFormat.Format32bppArgb);
            var f = b.LockBits(part, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            var o = copy.LockBits(new Rectangle(0, 0, part.Width, part.Height), ImageLockMode.WriteOnly, PixelFormat.Format32bppArgb);
            for (int y = 0; y < part.Height; y++)
            {
                int* from = (int*)((byte*)f.Scan0 + (long)y * f.Stride), to = (int*)((byte*)o.Scan0 + (long)y * o.Stride);
                for (int x = 0; x < part.Width; x++) to[x] = from[x];
            }
            b.UnlockBits(f); copy.UnlockBits(o);
            return copy;
        }

        private static unsafe bool HasAlpha(Bitmap b)
        {
            var d = b.LockBits(new Rectangle(0, 0, b.Width, b.Height), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            try
            {
                for (int y = 0; y < b.Height; y++)
                {
                    byte* p = (byte*)d.Scan0 + (long)y * d.Stride + 3;
                    for (int x = 0; x < b.Width; x++, p += 4) if (*p != 255) return true;
                }
                return false;
            }
            finally { b.UnlockBits(d); }
        }

        private const int ThumbSize = 24;

        /// <summary>A tiny version for comparing pictures of different sizes: each cell is the mean of its area.</summary>
        private static unsafe float[] Thumb(Bitmap b, byte[] gray, int w, int h)
        {
            if (b != null) { w = b.Width; h = b.Height; }
            var sum = new double[ThumbSize * ThumbSize * 3]; var n = new int[ThumbSize * ThumbSize];
            int step = Math.Max(1, (int)Math.Sqrt(w * (double)h / 400000));
            var d = b == null ? null : b.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format24bppRgb);
            try
            {
                for (int y = 0; y < h; y += step)
                    for (int x = 0; x < w; x += step)
                    {
                        int cell = (int)((long)y * ThumbSize / h) * ThumbSize + (int)((long)x * ThumbSize / w);
                        n[cell]++;
                        if (d == null) { for (int c = 0; c < 3; c++) sum[cell * 3 + c] += gray[(long)y * w + x]; continue; }
                        byte* p = (byte*)d.Scan0 + (long)y * d.Stride + 3L * x;
                        for (int c = 0; c < 3; c++) sum[cell * 3 + c] += p[c];
                    }
            }
            finally { if (d != null) b.UnlockBits(d); }
            var t = new float[sum.Length];
            for (int i = 0; i < t.Length; i++) t[i] = n[i / 3] == 0 ? -1 : (float)(sum[i] / n[i / 3]);
            return t;
        }

        private static double Difference(float[] a, float[] b)
        {
            double sum = 0; int n = 0;
            for (int i = 0; i < a.Length; i++) if (a[i] >= 0 && b[i] >= 0) { sum += Math.Abs(a[i] - b[i]); n++; }
            return n == 0 ? double.MaxValue : sum / n;
        }
    }
}
