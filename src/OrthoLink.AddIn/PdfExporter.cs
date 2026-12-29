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
    /// </summary>
    internal sealed class PdfExporter
    {
        private const float MaxPage = 4032f;     // pt, 56 inches: the largest slide PowerPoint allows
        private const float Spare = 36f;         // pt kept free around the frames for thick lines, shadows and the like
        private const float MaxPixels = 4800f;   // longest side of the picture used for measuring
        private const float MaxScale = 5f;       // its pixels per pt, so edges are found to 0.2 pt
        private const int White = 0xFFFFFF;

        private readonly PowerPoint.Application _app;

        public PdfExporter(PowerPoint.Application app) { _app = app; }

        /// <summary>ids: Shape.Id of the top-level shapes to export, or empty for everything on the slide.
        /// Returns the size of the PDF page in pt.</summary>
        public SizeF Export(PowerPoint.Slide slide, ICollection<int> ids, string pdfPath)
        {
            string temp = Path.Combine(Path.GetTempPath(), "ortholink_export_" + Guid.NewGuid().ToString("N"));
            string deck = temp + ".pptx", png = temp + ".png", pdf = temp + ".pdf";
            PowerPoint.Presentation copy = null;
            RectangleF ink;
            byte[] cropped;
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
                s.DisplayMasterShapes = Office.MsoTriState.msoFalse;
                s.FollowMasterBackground = Office.MsoTriState.msoFalse;
                s.Background.Fill.Solid();
                s.Background.Fill.ForeColor.RGB = paper;
                ink = FitPage(copy, s, png, paper);

                s.Background.Fill.Transparency = 1;   // the PDF itself is see-through (Visible = false has no effect after Solid)
                copy.ExportAsFixedFormat(pdf, PowerPoint.PpFixedFormatType.ppFixedFormatTypePDF,
                    PowerPoint.PpFixedFormatIntent.ppFixedFormatIntentPrint, Office.MsoTriState.msoFalse,
                    PowerPoint.PpPrintHandoutOrder.ppPrintHandoutVerticalFirst, PowerPoint.PpPrintOutputType.ppPrintOutputSlides,
                    Office.MsoTriState.msoFalse, null, PowerPoint.PpPrintRangeType.ppPrintAll, "",
                    false, true, false, true, false, Type.Missing);
                cropped = PdfCrop.Crop(File.ReadAllBytes(pdf), ink);
            }
            finally
            {
                try { if (copy != null) { copy.Saved = Office.MsoTriState.msoTrue; copy.Close(); } } catch (Exception ex) { Log.Error("close export copy", ex); }
                try { _app.DisplayAlerts = alerts; } catch { }
                foreach (var f in new[] { deck, png, pdf }) try { if (File.Exists(f)) File.Delete(f); } catch { }
            }
            try { File.WriteAllBytes(pdfPath, cropped); }
            catch (Exception ex)
            {
                if (!(ex is IOException) && !(ex is UnauthorizedAccessException)) throw;
                throw new InvalidOperationException("没能写入 " + pdfPath + "。如果这个 PDF 正在别的程序里打开，请先关掉它再导出。\n（" + ex.Message + "）", ex);
            }
            Log.Write("exported pdf " + ink.Width.ToString("0.0") + " x " + ink.Height.ToString("0.0") + " pt");
            return ink.Size;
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
