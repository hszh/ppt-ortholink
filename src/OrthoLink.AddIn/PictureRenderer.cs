using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace OrthoLink
{
    /// <summary>
    /// Has PowerPoint draw things as a picture instead of into a PDF, where it would make them less sharp.
    /// Transparency comes from drawing twice, on white and on black: what differs is see-through.
    /// </summary>
    internal static class PictureRenderer
    {
        private const float MaxSide = 11520, MaxPixels = 75e6f;     // larger ones PowerPoint may leave empty
        private const float MinPage = 72, MaxPage = 4032;           // pt, what PowerPoint allows
        private const float ShapeDpi = 600;                         // for shapes with 3-D effects but no picture
        private const float Finer = 1.5f;                           // draw 3-D larger than needed, then reduce: it is blurry otherwise

        /// <summary>Set up a slide for Draw: a plain background of its own, nothing from the master.</summary>
        public static void Clear(PowerPoint.Slide s, int color)
        {
            s.DisplayMasterShapes = Office.MsoTriState.msoFalse;
            s.FollowMasterBackground = Office.MsoTriState.msoFalse;
            s.Background.Fill.Solid();
            s.Background.Fill.ForeColor.RGB = color;
        }

        /// <summary>Parts of the slide, when drawn w x h pixels large.</summary>
        private static unsafe List<Bitmap> Draw(PowerPoint.Slide s, int w, int h, List<Rectangle> parts, bool alpha, string png)
        {
            s.Background.Fill.Transparency = 0;
            var white = Shot(s, 0xFFFFFF, w, h, parts, png);
            if (!alpha) return white;
            var black = Shot(s, 0, w, h, parts, png);
            for (int i = 0; i < parts.Count; i++)
            {
                int width = parts[i].Width, height = parts[i].Height;
                using (var other = black[i])
                {
                    var o = white[i].LockBits(new Rectangle(0, 0, width, height), ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
                    var k = other.LockBits(new Rectangle(0, 0, width, height), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                    for (int y = 0; y < height; y++)
                    {
                        byte* a = (byte*)o.Scan0 + (long)y * o.Stride, b = (byte*)k.Scan0 + (long)y * k.Stride;
                        for (int x = 0; x < width; x++, a += 4, b += 4)
                        {
                            int v = 255 - Math.Max(0, (a[0] - b[0] + a[1] - b[1] + a[2] - b[2] + 1) / 3);
                            a[3] = (byte)v;
                            if (v > 0 && v < 255) for (int c = 0; c < 3; c++) a[c] = (byte)Math.Min(255, b[c] * 255 / v);
                        }
                    }
                    white[i].UnlockBits(o); other.UnlockBits(k);
                }
            }
            return white;
        }

        private static List<Bitmap> Shot(PowerPoint.Slide s, int color, int w, int h, List<Rectangle> parts, string png)
        {
            s.Background.Fill.ForeColor.RGB = color;
            s.Export(png, "PNG", w, h);
            using (var b = new Bitmap(png))
            {
                if (b.Width != w || b.Height != h) throw new InvalidOperationException("slide drawn " + b.Width + " x " + b.Height + " instead of " + w + " x " + h);
                return parts.ConvertAll(part => PdfPictures.Copy(b, part));
            }
        }

        // ------------------------------------------------------------ shapes with 3-D effects

        private sealed class Solid
        {
            public PowerPoint.Shape Top, Shape;     // the group it is in or itself, itself
            public RectangleF Frame;                // pt
            public float Want;                      // pixels per pt
            public bool Picture;
            public int Number = -1;                 // of the picture in the PDF
            public RectangleF Box;                  // and where that is, in pt
        }

        /// <summary>PowerPoint puts these into a PDF as one picture each, 200 dpi, with shadow and frame but without text. Draw
        /// them larger and put that in. Call while the slide looks as it did for the PDF. Adds the numbers of the pictures
        /// dealt with to done, hides their shapes and takes the files on them out of pictures; returns how many still fall short.</summary>
        public static int ReplaceSolids(PowerPoint.Presentation deck, PowerPoint.Slide slide, PdfFile pdf, DeckPictures pictures, float dpi, ICollection<int> done, string png)
        {
            if (dpi > 0 && dpi <= PdfExporter.PdfDpi) return 0;      // good enough as they are
            var tops = new List<PowerPoint.Shape>();
            var items = new List<PowerPoint.Shape>();       // in groups
            var solids = new List<Solid>();
            foreach (PowerPoint.Shape s in slide.Shapes)
            {
                if (s.Visible != Office.MsoTriState.msoTrue) continue;
                tops.Add(s);
                if (s.Type != Office.MsoShapeType.msoGroup) { if (IsSolid(s)) solids.Add(new Solid { Top = s, Shape = s }); continue; }
                var inside = new List<PowerPoint.Shape>();
                foreach (PowerPoint.Shape item in s.GroupItems) if (item.Visible == Office.MsoTriState.msoTrue) inside.Add(item);
                if (!inside.Exists(IsSolid)) continue;
                items.AddRange(inside);
                foreach (var item in inside) if (IsSolid(item)) solids.Add(new Solid { Top = s, Shape = item });
            }
            float pageWidth = deck.PageSetup.SlideWidth, pageHeight = deck.PageSetup.SlideHeight;
            var drawings = PdfPictures.Drawings(pdf, pageHeight);
            foreach (var s in solids)
            {
                s.Frame = Geo.Turned(new RectangleF(s.Shape.Left, s.Shape.Top, s.Shape.Width, s.Shape.Height), s.Shape.Rotation);
                SizeF px;
                s.Picture = pictures.Shown.TryGetValue(s.Shape.Id, out px);
                s.Want = s.Picture ? Math.Max(px.Width / s.Shape.Width, px.Height / s.Shape.Height) : ShapeDpi / 72;
                if (dpi > 0) s.Want = Math.Min(s.Want, dpi / 72);
            }
            solids.RemoveAll(s => s.Want <= PdfExporter.PdfDpi / 72 || !drawings.Exists(d => Near(d.Value, s.Frame)));
            if (solids.Count == 0) return 0;

            int reduced = 0;
            float most = Math.Min(MaxSide / Math.Max(pageWidth, pageHeight), (float)Math.Sqrt(MaxPixels / pageWidth / pageHeight));
            foreach (var t in tops) t.Visible = Office.MsoTriState.msoFalse;
            try
            {
                // small, to see which picture in the PDF is which shape
                foreach (var batch in Apart(solids, s => { var all = s.Frame; foreach (var d in drawings) if (Near(d.Value, s.Frame)) all = RectangleF.Union(all, d.Value); return all; }))
                {
                    Show(batch, tops, items);
                    var tries = new List<KeyValuePair<Solid, KeyValuePair<int, RectangleF>>>();
                    foreach (var s in batch) foreach (var d in drawings) if (Near(d.Value, s.Frame)) tries.Add(new KeyValuePair<Solid, KeyValuePair<int, RectangleF>>(s, d));
                    var seen = Draw(slide, pageWidth, pageHeight, Math.Min(most, PdfExporter.PdfDpi / 72), tries.ConvertAll(t => t.Value.Value), png);
                    foreach (var s in batch)
                    {
                        double least = 12, worst = 0;
                        for (int i = 0; i < tries.Count; i++)
                        {
                            if (tries[i].Key != s) continue;
                            double w, e = PdfPictures.Compare(pdf, tries[i].Value.Key, seen[i], out w);
                            if (e < least) { least = e; worst = w; s.Number = tries[i].Value.Key; s.Box = tries[i].Value.Value; }
                        }
                        // a clear difference in one place is the text, which the PDF has as text
                        if (s.Number >= 0 && worst > 8 && HasText(s.Shape)) { s.Shape.TextFrame2.AutoSize = Office.MsoAutoSize.msoAutoSizeNone; s.Shape.TextFrame2.DeleteText(); }
                    }
                    foreach (var b in seen) b.Dispose();
                }

                foreach (var batch in Apart(solids.FindAll(s => s.Number >= 0), s => s.Box))
                {
                    Show(batch, tops, items);
                    float k = 0;
                    foreach (var s in batch) k = Math.Max(k, s.Want * Finer);
                    k = Math.Min(k, most);
                    var seen = Draw(slide, pageWidth, pageHeight, k, batch.ConvertAll(s => s.Box), png);
                    for (int i = 0; i < batch.Count; i++)
                        using (seen[i])
                        {
                            var s = batch[i];
                            float get = Math.Min(s.Want, k);
                            // equal ones PowerPoint stores once, so it may have been done
                            if (!done.Contains(s.Number) && !PdfPictures.Replace(pdf, s.Number, seen[i], new Size((int)Math.Round(s.Box.Width * get), (int)Math.Round(s.Box.Height * get)), dpi)) { s.Number = -1; continue; }
                            done.Add(s.Number);
                            pictures.Sources.RemoveAll(f => f.Solid && f.ShapeId == s.Shape.Id);
                            Log.Write("3-D shape " + s.Shape.Name + " drawn at " + (get * 72).ToString("0") + " dpi");
                            if (s.Picture && get < 0.95f * Math.Min(s.Want, PdfPictures.Enough / 72)) reduced++;
                        }
                }
                foreach (var s in solids)
                    if (s.Number < 0) Log.Write("3-D shape " + s.Shape.Name + " not found among the pictures");     // counted later, if it has a file
            }
            finally
            {
                foreach (var i in items) i.Visible = Office.MsoTriState.msoTrue;
                foreach (var t in tops) t.Visible = Office.MsoTriState.msoTrue;
                // the finished ones stay away: enlarged, equal ones may become one picture, and then the numbers do not agree
                foreach (var s in solids) if (s.Number >= 0) s.Shape.Visible = Office.MsoTriState.msoFalse;
            }
            return reduced;
        }

        /// <summary>These parts (in pt) of the slide with transparency, k pixels per pt.</summary>
        private static List<Bitmap> Draw(PowerPoint.Slide slide, float width, float height, float k, List<RectangleF> parts, string png)
        {
            int w = (int)Math.Round(width * k), h = (int)Math.Round(height * k);
            return Draw(slide, w, h, parts.ConvertAll(p =>
            {
                int l = Math.Max(0, (int)Math.Round(p.Left * k)), t = Math.Max(0, (int)Math.Round(p.Top * k));
                return Rectangle.FromLTRB(l, t, Math.Max(l + 1, Math.Min(w, (int)Math.Round(p.Right * k))), Math.Max(t + 1, Math.Min(h, (int)Math.Round(p.Bottom * k))));
            }), true, png);
        }

        /// <summary>Groups of shapes that do not touch each other, so one drawing does for all of a group.</summary>
        private static List<List<Solid>> Apart(List<Solid> solids, Func<Solid, RectangleF> area)
        {
            var groups = new List<List<Solid>>();
            foreach (var s in solids)
            {
                var a = RectangleF.Inflate(area(s), 2, 2);
                var free = groups.Find(g => !g.Exists(o => area(o).IntersectsWith(a)));
                if (free == null) groups.Add(free = new List<Solid>());
                free.Add(s);
            }
            return groups;
        }

        private static void Show(List<Solid> batch, List<PowerPoint.Shape> tops, List<PowerPoint.Shape> items)
        {
            foreach (var i in items) i.Visible = batch.Exists(s => s.Shape.Id == i.Id) ? Office.MsoTriState.msoTrue : Office.MsoTriState.msoFalse;
            foreach (var t in tops) t.Visible = batch.Exists(s => s.Top.Id == t.Id) ? Office.MsoTriState.msoTrue : Office.MsoTriState.msoFalse;
        }

        private static bool HasText(PowerPoint.Shape s)
        {
            try { return s.HasTextFrame == Office.MsoTriState.msoTrue && s.TextFrame2.HasText == Office.MsoTriState.msoTrue; } catch { return false; }
        }

        private static bool Near(RectangleF a, RectangleF b) { return Overlap(a, b) > 0.3f; }

        private static bool IsSolid(PowerPoint.Shape s)
        {
            try { return s.ThreeD.Visible == Office.MsoTriState.msoTrue && s.Width > 0 && s.Height > 0; } catch { return false; }
        }

        /// <summary>Common area as a share of the area both cover.</summary>
        private static float Overlap(RectangleF a, RectangleF b)
        {
            var c = RectangleF.Intersect(a, b);
            float common = c.Width * c.Height;
            return common <= 0 ? 0 : common / (a.Width * a.Height + b.Width * b.Height - common);
        }

        // ------------------------------------------------------------ recoloured pictures

        /// <summary>Draws picture files with the colour changes PowerPoint makes to them, on a slide of their own. That is only
        /// opened when a picture is asked for.</summary>
        internal sealed class Recolorer : IDisposable
        {
            private readonly PowerPoint.Application _app;
            private readonly string _deck, _temp;
            private readonly int _index;
            private readonly List<SourcePicture> _pictures;
            private PowerPoint.Presentation _copy;

            /// <summary>deck: the saved .pptx the pictures are from, index: number of the slide, temp: start of the names of
            /// temporary files.</summary>
            public Recolorer(PowerPoint.Application app, string deck, int index, string temp, List<SourcePicture> sources)
            {
                _app = app; _deck = deck; _index = index; _temp = temp;
                _pictures = sources.FindAll(s => s.Recolored);
            }

            private string File1 { get { return _temp + "_colors.pptx"; } }
            private string File2 { get { return _temp + "_colors.png"; } }

            /// <summary>The whole file, pixel for pixel, or null when it is too large to draw.</summary>
            public Bitmap Draw(SourcePicture picture, bool alpha)
            {
                int w = picture.Pixels.Width, h = picture.Pixels.Height, q = 1;      // q: pixels per pt
                while (Math.Max(w, h) > q * (MaxPage - 32)) q *= 2;
                int pw = Math.Max(w, (int)MinPage * q), ph = Math.Max(h, (int)MinPage * q);
                if (Math.Max(pw, ph) > MaxSide || pw * (float)ph > MaxPixels) return null;
                if (_copy == null) Open();
                var s = _copy.Slides[1];
                _copy.PageSetup.SlideWidth = pw / (float)q;
                _copy.PageSetup.SlideHeight = ph / (float)q;
                string name = "ol" + _pictures.IndexOf(picture);
                foreach (PowerPoint.Shape p in s.Shapes)
                {
                    p.Visible = p.Name == name ? Office.MsoTriState.msoTrue : Office.MsoTriState.msoFalse;
                    if (p.Name != name) continue;
                    p.LockAspectRatio = Office.MsoTriState.msoFalse;
                    p.Left = 0; p.Top = 0; p.Width = w / (float)q; p.Height = h / (float)q;
                }
                return PictureRenderer.Draw(s, pw, ph, new List<Rectangle> { new Rectangle(0, 0, w, h) }, alpha, File2)[0];
            }

            private void Open()
            {
                DeckPictures.WriteRecolored(_deck, File1, _index, _pictures);
                _copy = _app.Presentations.Open(File1, Office.MsoTriState.msoFalse, Office.MsoTriState.msoFalse, Office.MsoTriState.msoFalse);
                for (int i = _copy.Slides.Count; i >= 1; i--) if (i != _index) _copy.Slides[i].Delete();
                Clear(_copy.Slides[1], 0xFFFFFF);
            }

            public void Dispose()
            {
                try { if (_copy != null) { _copy.Saved = Office.MsoTriState.msoTrue; _copy.Close(); } } catch (Exception ex) { Log.Error("close recolouring copy", ex); }
                foreach (var f in new[] { File1, File2 }) try { if (File.Exists(f)) File.Delete(f); } catch { }
            }
        }
    }
}
