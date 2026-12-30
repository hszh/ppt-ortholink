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
    /// Saves shapes of one slide as a vector PDF whose page is exactly as big as what they show: line width,
    /// arrowheads and shadows included, slide background and master graphics left out.
    /// Works on a hidden copy of the deck, so the user's file, undo list, selection and clipboard are left alone.
    /// The page is cropped in the finished PDF rather than by making the slide smaller: PowerPoint shrinks the
    /// contents (text too) along with a slide that gets smaller, but not with one that gets bigger.
    /// PowerPoint also reduces pictures to 200 dpi in a PDF; PdfPictures puts the full ones back.
    /// </summary>
    internal sealed class PdfExporter
    {
        private const float MaxPage = 4032f;     // pt, 56 inches: the largest slide PowerPoint allows
        private const float Spare = 36f;         // pt kept free around the frames for thick lines, shadows and the like
        private const float MaxPixels = 4800f;   // longest side of the picture used for measuring
        private const float MaxScale = 5f;       // its pixels per pt, so edges are found to 0.2 pt
        private const int White = 0xFFFFFF;

        internal const float PdfDpi = 200f;       // what PowerPoint reduces pictures to in a PDF

        internal struct Result
        {
            public SizeF Size;      // of the PDF page, in pt
            public int Reduced;     // pictures that could not be kept at the sharpness asked for
            public long Bytes;      // of the file
        }

        private readonly PowerPoint.Application _app;

        public PdfExporter(PowerPoint.Application app) { _app = app; }

        /// <summary>ids: Shape.Id of the top-level shapes to export, or empty for everything on the slide.
        /// dpi: make pictures no sharper than this, to save space; 0 keeps them as they are.</summary>
        public Result Export(PowerPoint.Slide slide, ICollection<int> ids, string pdfPath, float dpi)
        {
            string temp = Path.Combine(Path.GetTempPath(), "ortholink_export_" + Guid.NewGuid().ToString("N"));
            string deck = temp + ".pptx", png = temp + ".png", pdf = temp + ".pdf", large = temp + "_large.pdf";
            PowerPoint.Presentation copy = null;
            RectangleF ink;
            PdfFile file;
            int reduced = 0;
            var alerts = _app.DisplayAlerts;
            try
            {
                _app.DisplayAlerts = PowerPoint.PpAlertLevel.ppAlertsNone;   // e.g. "update links?" when opening the copy
                int index = slide.SlideIndex, paper = PaperColor(slide);
                ((PowerPoint.Presentation)slide.Parent).SaveCopyAs(deck, PowerPoint.PpSaveAsFileType.ppSaveAsOpenXMLPresentation);
                copy = _app.Presentations.Open(deck, Office.MsoTriState.msoFalse, Office.MsoTriState.msoFalse, Office.MsoTriState.msoFalse);
                for (int i = copy.Slides.Count; i >= 1; i--) if (i != index) copy.Slides[i].Delete();
                var s = copy.Slides[1];
                s.SlideShowTransition.Hidden = Office.MsoTriState.msoFalse;   // a hidden slide would give an empty PDF
                if (ids.Count > 0)
                    foreach (PowerPoint.Shape shape in s.Shapes) if (!ids.Contains(shape.Id)) shape.Visible = Office.MsoTriState.msoFalse;

                // what counts as visible is judged against the slide's own colour, as the user sees it
                PictureRenderer.Clear(s, paper);
                ink = FitPage(copy, s, png, paper);

                s.Background.Fill.Transparency = 1;   // the PDF itself is see-through (Visible = false has no effect after Solid)
                SavePdf(copy, pdf);
                file = new PdfFile(File.ReadAllBytes(pdf));
                PdfCrop.Crop(file, ink);
                if (PdfPictures.Any(file)) reduced = RestorePictures(copy, s, file, deck, index, ids, dpi, temp);
            }
            finally
            {
                try { if (copy != null) { copy.Saved = Office.MsoTriState.msoTrue; copy.Close(); } } catch (Exception ex) { Log.Error("close export copy", ex); }
                try { _app.DisplayAlerts = alerts; } catch { }
                foreach (var f in new[] { deck, png, pdf, large }) try { if (File.Exists(f)) File.Delete(f); } catch { }
            }
            var bytes = file.Save();
            try { File.WriteAllBytes(pdfPath, bytes); }
            catch (Exception ex)
            {
                if (!(ex is IOException) && !(ex is UnauthorizedAccessException)) throw;
                throw new InvalidOperationException("没能写入 " + pdfPath + "。如果这个 PDF 正在别的程序里打开，请先关掉它再导出。\n（" + ex.Message + "）", ex);
            }
            Log.Write("exported pdf " + ink.Width.ToString("0.0") + " x " + ink.Height.ToString("0.0") + " pt");
            return new Result { Size = ink.Size, Reduced = reduced, Bytes = bytes.Length };
        }

        private static void SavePdf(PowerPoint.Presentation deck, string path)
        {
            deck.ExportAsFixedFormat(path, PowerPoint.PpFixedFormatType.ppFixedFormatTypePDF,
                PowerPoint.PpFixedFormatIntent.ppFixedFormatIntentPrint, Office.MsoTriState.msoFalse,
                PowerPoint.PpPrintHandoutOrder.ppPrintHandoutVerticalFirst, PowerPoint.PpPrintOutputType.ppPrintOutputSlides,
                Office.MsoTriState.msoFalse, null, PowerPoint.PpPrintRangeType.ppPrintAll, "",
                false, true, false, true, false, Type.Missing);
        }

        /// <summary>Put the pictures back to full sharpness; returns how many stay reduced. The PDF is good without this
        /// step, so a failure here does not stop the export.</summary>
        private int RestorePictures(PowerPoint.Presentation copy, PowerPoint.Slide slide, PdfFile file, string deck, int index, ICollection<int> ids, float dpi, string temp)
        {
            string large = temp + "_large.pdf";
            try
            {
                var watch = System.Diagnostics.Stopwatch.StartNew();
                var pictures = DeckPictures.Read(deck, index, ids);
                var done = new HashSet<int>();
                int reduced = PictureRenderer.ReplaceSolids(copy, slide, file, pictures, dpi, done, temp + ".png");
                long solids = watch.ElapsedMilliseconds;
                Enlarge(copy, slide, pictures);
                SavePdf(copy, large);
                long saved = watch.ElapsedMilliseconds;
                using (var colors = new PictureRenderer.Recolorer(_app, deck, index, temp, pictures.Sources))
                    reduced += PdfPictures.Restore(file, new PdfFile(File.ReadAllBytes(large)), pictures.Sources, done, dpi, colors.Draw);
                Log.Write("pictures took " + solids + " ms for 3-D, " + (saved - solids) + " to enlarge and export, " + (watch.ElapsedMilliseconds - saved) + " to restore");
                return reduced;
            }
            catch (Exception ex)
            {
                Log.Error("RestorePictures", ex);
                return 1;
            }
        }

        /// <summary>Blow up every shape with pictures until PowerPoint's limit, which goes by the size on the page, is above
        /// what the pictures have. Where they end up does not matter, only their order, which stays the same.</summary>
        private static void Enlarge(PowerPoint.Presentation deck, PowerPoint.Slide slide, DeckPictures pictures)
        {
            deck.PageSetup.SlideWidth = MaxPage;
            deck.PageSetup.SlideHeight = MaxPage;
            foreach (PowerPoint.Shape s in slide.Shapes)
            {
                if (s.Visible != Office.MsoTriState.msoTrue) continue;
                try
                {
                    var parts = new List<PowerPoint.Shape>();
                    if (s.Type == Office.MsoShapeType.msoGroup) foreach (PowerPoint.Shape item in s.GroupItems) parts.Add(item);
                    else parts.Add(s);
                    float k = 1;
                    foreach (var p in parts)
                    {
                        SizeF px;
                        if (!pictures.Shown.TryGetValue(p.Id, out px) || p.Width <= 0 || p.Height <= 0) continue;
                        k = Math.Max(k, 1.02f * 72 / PdfDpi * Math.Max(px.Width / p.Width, px.Height / p.Height));
                    }
                    if (k == 1) continue;
                    float w = s.Width, h = s.Height;
                    var box = Geo.Turned(new RectangleF(0, 0, w, h), s.Rotation);
                    k = Math.Min(k, (MaxPage - 2) / Math.Max(box.Width, box.Height));
                    foreach (var p in parts) k = Math.Min(k, EffectLimit(p));
                    s.LockAspectRatio = Office.MsoTriState.msoFalse;
                    s.Width = w * k; s.Height = h * k;
                    s.Left = (MaxPage - w * k) / 2; s.Top = (MaxPage - h * k) / 2;
                    foreach (var p in parts) ScaleEffects(p, k);
                }
                catch (Exception ex) { Log.Error("enlarge " + s.Name, ex); }   // its pictures then stay as they are
            }
        }

        /// <summary>Soft edges and glow are part of the picture's look, so they have to grow along; PowerPoint allows 100 and
        /// 150 pt. Bevels and other 3-D do not grow along, so with those the picture would look different.</summary>
        private static float EffectLimit(PowerPoint.Shape s)
        {
            float k = float.MaxValue;
            try { if (s.ThreeD.Visible == Office.MsoTriState.msoTrue) return 1; } catch { }
            try { if (s.SoftEdge.Radius > 0) k = Math.Min(k, 100 / s.SoftEdge.Radius); } catch { }
            try { if (s.Glow.Radius > 0) k = Math.Min(k, 150 / s.Glow.Radius); } catch { }
            return Math.Max(1, k);
        }

        private static void ScaleEffects(PowerPoint.Shape s, float k)
        {
            try { if (s.SoftEdge.Radius > 0) s.SoftEdge.Radius *= k; } catch (Exception ex) { Log.Error("scale soft edge", ex); }
            try { if (s.Glow.Radius > 0) s.Glow.Radius *= k; } catch (Exception ex) { Log.Error("scale glow", ex); }
        }

        /// <summary>The slide's background when it is one plain colour, otherwise white.</summary>
        private static int PaperColor(PowerPoint.Slide slide)
        {
            try
            {
                var fill = slide.Background.Fill;
                if (fill.Type == Office.MsoFillType.msoFillSolid) return fill.ForeColor.RGB & White;
            }
            catch { }
            return White;
        }

        /// <summary>Make the page big enough to show everything (contents reaching past the slide's edge would be cut
        /// off) and return where the visible part is on it, in pt.</summary>
        private static RectangleF FitPage(PowerPoint.Presentation deck, PowerPoint.Slide slide, string png, int paper)
        {
            var shapes = new List<PowerPoint.Shape>();
            var home = new List<PointF>();
            var all = RectangleF.Empty;
            foreach (PowerPoint.Shape s in slide.Shapes)
            {
                if (s.Visible != Office.MsoTriState.msoTrue) continue;
                var r = Geo.Turned(new RectangleF(s.Left, s.Top, s.Width, s.Height), s.Rotation);
                all = shapes.Count == 0 ? r : RectangleF.Union(all, r);
                shapes.Add(s);
                home.Add(new PointF(s.Left, s.Top));
            }
            if (shapes.Count == 0) throw NothingVisible();

            var page = deck.PageSetup;
            float w0 = page.SlideWidth, h0 = page.SlideHeight, roomX = Spare, roomY = Spare;
            for (int attempt = 0; ; attempt++)
            {
                float dx, dy, w = PageSide(w0, all.Left, all.Right, roomX, out dx), h = PageSide(h0, all.Top, all.Bottom, roomY, out dy);
                if (w > page.SlideWidth) page.SlideWidth = w;
                if (h > page.SlideHeight) page.SlideHeight = h;
                w = page.SlideWidth; h = page.SlideHeight;
                // PowerPoint moves the shapes along when the page grows, and those outside the slide by another distance
                // than the rest, so place each one ourselves; twice, as a glued connector follows shapes moved after it
                for (int pass = 0; pass < 2; pass++)
                    for (int i = 0; i < shapes.Count; i++)
                    {
                        float x = home[i].X + dx, y = home[i].Y + dy;
                        if (Math.Abs(shapes[i].Left - x) > 0.01f) shapes[i].Left = x;
                        if (Math.Abs(shapes[i].Top - y) > 0.01f) shapes[i].Top = y;
                    }

                float k = Math.Min(MaxScale, MaxPixels / Math.Max(w, h));
                int pw = (int)Math.Round(w * k), ph = (int)Math.Round(h * k);
                slide.Export(png, "PNG", pw, ph);
                Rectangle px = InkBounds(png, paper);
                if (px.IsEmpty) throw NothingVisible();

                bool cutX = px.Left <= 0 || px.Right >= pw, cutY = px.Top <= 0 || px.Bottom >= ph;
                if (!cutX && !cutY)
                    return RectangleF.FromLTRB(px.Left * w / pw, px.Top * h / ph, px.Right * w / pw, px.Bottom * h / ph);
                if (attempt >= 5 || (cutX && w > MaxPage - 1) || (cutY && h > MaxPage - 1)) throw TooBig();
                if (cutX) roomX += 144f * (attempt + 1);   // a line or shadow wider than the room we left
                if (cutY) roomY += 144f * (attempt + 1);
            }
        }

        /// <summary>How long one side of the page has to be for contents spanning from..to, and how far to move them.</summary>
        private static float PageSide(float slide, float from, float to, float room, out float shift)
        {
            shift = 0;
            if (from >= room && to <= slide - room) return slide;
            if (to - from > MaxPage) throw TooBig();
            float side = Math.Min(MaxPage, Math.Max(slide, to - from + 2 * room));
            shift = (side - (to - from)) / 2 - from;
            return side;
        }

        private static Exception NothingVisible() { return new InvalidOperationException("要导出的内容里没有看得见的图形。"); }
        private static Exception TooBig()
        {
            return new InvalidOperationException("图形太大，或者彼此离得太远，超出了 PowerPoint 允许的最大页面（142 厘米）。请把离得很远的图形挪近或删掉，也可以只选中要导出的图形。");
        }

        /// <summary>The smallest rectangle, in pixels, holding everything that differs from the paper colour.</summary>
        private static Rectangle InkBounds(string png, int paper)
        {
            const int tolerance = 3;   // of 255: skips the last, invisible trace of a soft shadow
            int pr = paper & 0xFF, pg = (paper >> 8) & 0xFF, pb = (paper >> 16) & 0xFF;   // Office colours are BGR
            using (var bmp = new Bitmap(png))
            {
                int w = bmp.Width, h = bmp.Height, x0 = w, y0 = h, x1 = -1, y1 = -1;
                var data = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format24bppRgb);
                try
                {
                    unsafe
                    {
                        for (int y = 0; y < h; y++)
                        {
                            byte* p = (byte*)data.Scan0 + (long)y * data.Stride;
                            for (int x = 0; x < w; x++, p += 3)
                            {
                                if (Math.Abs(p[0] - pb) <= tolerance && Math.Abs(p[1] - pg) <= tolerance && Math.Abs(p[2] - pr) <= tolerance) continue;
                                if (x < x0) x0 = x;
                                if (x > x1) x1 = x;
                                if (y < y0) y0 = y;
                                y1 = y;
                            }
                        }
                    }
                }
                finally { bmp.UnlockBits(data); }
                return x1 < 0 ? Rectangle.Empty : Rectangle.FromLTRB(x0, y0, x1 + 1, y1 + 1);
            }
        }
    }
}
