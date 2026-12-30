using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Xml;

namespace OrthoLink
{
    /// <summary>One use of a picture file on the slide: the file's own bytes and which part of it shows.</summary>
    internal sealed class SourcePicture
    {
        public string Part;              // name inside the .pptx
        public byte[] Data;
        public Size Pixels;
        public double L, T, R, B;        // cropped off each side, 0..1
        public bool Plain;               // shown as the file is: nothing done to it, or PowerPoint saved the result as the file
        public bool SeeThrough;          // nothing done to it but the following two
        public int Key = -1;             // colour made transparent (0xRRGGBB), -1 for none
        public double Opacity = 1;
        public bool Recolored;           // colours changed while drawing: recolour, old-style brightness and contrast
        public bool Solid;               // on a shape with 3-D settings
        public int ShapeId;              // the first shape showing it
        public string Blip;              // the XML that says so
        public string Look;              // everything that makes PowerPoint store it separately: file, crop, effects
        public bool Cropped { get { return L != 0 || T != 0 || R != 0 || B != 0; } }
    }

    /// <summary>The picture files used on one slide, read straight from a saved .pptx (which keeps the originals).</summary>
    internal sealed class DeckPictures
    {
        private const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private const string P = "http://schemas.openxmlformats.org/presentationml/2006/main";
        private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        /// <summary>In drawing order, every look once: PowerPoint stores the pictures in a PDF the same way.</summary>
        public readonly List<SourcePicture> Sources = new List<SourcePicture>();
        /// <summary>Shape id -> pixels of the picture part it shows (the largest, when it has several).</summary>
        public readonly Dictionary<int, SizeF> Shown = new Dictionary<int, SizeF>();

        /// <summary>ids: the top-level shapes that count, or empty for all.</summary>
        public static DeckPictures Read(string pptx, int slideIndex, ICollection<int> ids)
        {
            var result = new DeckPictures();
            var looks = new HashSet<string>();
            using (var file = new FileStream(pptx, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var zip = new ZipArchive(file, ZipArchiveMode.Read))
            {
                var deck = Xml(zip, "ppt/presentation.xml");
                var slides = deck.GetElementsByTagName("sldId", P);
                string slide = Targets(zip, "ppt/presentation.xml")[((XmlElement)slides[slideIndex - 1]).GetAttribute("id", Rel)];
                var targets = Targets(zip, slide);
                var files = new Dictionary<string, SourcePicture>();
                foreach (XmlElement blip in Xml(zip, slide).GetElementsByTagName("blip", A))
                {
                    string part;
                    if (!targets.TryGetValue(blip.GetAttribute("embed", Rel), out part) || !IsShown(blip, ids)) continue;
                    if (blip.GetElementsByTagName("svgBlip", "*").Count > 0) continue;    // drawn from the SVG, as vector
                    SourcePicture f;
                    if (!files.TryGetValue(part, out f)) files[part] = f = Load(zip, part);
                    if (f == null) continue;       // drawings (EMF, WMF, SVG) stay vector in the PDF anyway
                    int id = ShapeId(blip);
                    var use = new SourcePicture { Part = part, Data = f.Data, Pixels = f.Pixels, ShapeId = id, Blip = blip.OuterXml };
                    string drawn = Effects(blip, "softEdge", "innerShdw");
                    use.Solid = Effects(blip, "sp3d", "scene3d") != "";
                    bool understood = Understood(blip, use);
                    if (drawn == "")
                    {
                        use.Plain = understood && use.Key < 0 && use.Opacity == 1;
                        use.SeeThrough = understood && !use.Plain;
                        use.Recolored = !understood && !use.Solid;
                    }
                    var crop = blip.ParentNode["srcRect", A];
                    if (crop != null) { use.L = Side(crop, "l"); use.T = Side(crop, "t"); use.R = Side(crop, "r"); use.B = Side(crop, "b"); }
                    use.Look = part + "|" + (crop == null ? "" : crop.OuterXml) + "|" + (use.Plain ? "" : blip.InnerXml) + "|" + drawn + (use.Solid ? "|" + id : "");
                    if (looks.Add(use.Look)) result.Sources.Add(use);

                    SizeF old;
                    result.Shown.TryGetValue(id, out old);
                    result.Shown[id] = new SizeF(Math.Max(old.Width, (float)(use.Pixels.Width * (1 - use.L - use.R))),
                                                 Math.Max(old.Height, (float)(use.Pixels.Height * (1 - use.T - use.B))));
                }
            }
            return result;
        }

        private static SourcePicture Load(ZipArchive zip, string part)
        {
            var data = Bytes(zip, part);
            if (data == null) return null;
            try
            {
                using (var s = new MemoryStream(data))
                using (var i = Image.FromStream(s, false, false))
                    return i is Bitmap ? new SourcePicture { Data = data, Pixels = i.Size } : null;
            }
            catch (ArgumentException) { return null; }   // not a pixel format Windows knows
        }

        /// <summary>False when a child element changes how the picture looks in a way other than Key and Opacity. The
        /// corrections and artistic effects of newer versions do not count: the file already is the result of those.</summary>
        private static bool Understood(XmlElement blip, SourcePicture use)
        {
            foreach (XmlNode n in blip.ChildNodes)
            {
                var e = n as XmlElement;
                if (e == null) continue;
                if (e.LocalName == "extLst") continue;
                if (e.LocalName == "alphaModFix")
                {
                    int amount;
                    if (!int.TryParse(e.GetAttribute("amt"), out amount) || amount < 0 || amount > 100000) return false;
                    use.Opacity = amount / 100000.0;
                }
                else if (e.LocalName == "clrChange")
                {
                    XmlElement from = e["clrFrom", A], to = e["clrTo", A];
                    from = from == null ? null : from["srgbClr", A]; to = to == null ? null : to["srgbClr", A];
                    if (from == null || to == null || from.HasChildNodes || to.ChildNodes.Count != 1 || to["alpha", A] == null || to["alpha", A].GetAttribute("val") != "0") return false;
                    if (!int.TryParse(from.GetAttribute("val"), System.Globalization.NumberStyles.HexNumber, null, out use.Key)) return false;
                }
                else return false;
            }
            return true;
        }

        /// <summary>These settings of the shape the picture is on, "" when it has none of them.</summary>
        private static string Effects(XmlNode blip, params string[] names)
        {
            var shape = Shape(blip);
            string all = "";
            if (shape != null) foreach (var n in names) foreach (XmlNode e in shape.GetElementsByTagName(n, A)) all += e.OuterXml;
            return all;
        }

        /// <summary>A copy of the deck whose slide has nothing but these pictures, whole and without frame, crop or effects
        /// other than their colour changes. They are named ol0, ol1, ... in the order given.</summary>
        public static void WriteRecolored(string pptx, string copy, int slideIndex, List<SourcePicture> pictures)
        {
            File.Copy(pptx, copy, true);
            using (var file = new FileStream(copy, FileMode.Open, FileAccess.ReadWrite))
            using (var zip = new ZipArchive(file, ZipArchiveMode.Update))
            {
                string slide = Targets(zip, "ppt/presentation.xml")[((XmlElement)Xml(zip, "ppt/presentation.xml").GetElementsByTagName("sldId", P)[slideIndex - 1]).GetAttribute("id", Rel)];
                var d = Xml(zip, slide);
                Keep(d.DocumentElement, "cSld", "clrMapOvr");      // no animations: they refer to the shapes
                var tree = d.DocumentElement["cSld", P]["spTree", P];
                Keep(tree, "nvGrpSpPr", "grpSpPr");
                for (int i = 0; i < pictures.Count; i++)
                {
                    var one = d.CreateDocumentFragment();
                    one.InnerXml = "<p:pic xmlns:p=\"" + P + "\" xmlns:a=\"" + A + "\"><p:nvPicPr><p:cNvPr id=\"" + (1000 + i) + "\" name=\"ol" + i + "\"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>" +
                                   "<p:blipFill>" + pictures[i].Blip + "<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"914400\" cy=\"914400\"/></a:xfrm>" +
                                   "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr></p:pic>";
                    tree.AppendChild(one);
                }
                zip.GetEntry(slide).Delete();
                using (var s = zip.CreateEntry(slide).Open()) d.Save(s);
            }
        }

        private static void Keep(XmlElement parent, params string[] names)
        {
            for (int i = parent.ChildNodes.Count - 1; i >= 0; i--)
                if (Array.IndexOf(names, parent.ChildNodes[i].LocalName) < 0) parent.RemoveChild(parent.ChildNodes[i]);
        }

        /// <summary>The shape n belongs to (n itself included), not counting groups.</summary>
        private static XmlElement Shape(XmlNode n)
        {
            for (; n != null; n = n.ParentNode)
                if (n.LocalName == "pic" || n.LocalName == "sp" || n.LocalName == "graphicFrame") return (XmlElement)n;
            return null;
        }

        /// <summary>Its cNvPr element: id, name, hidden.</summary>
        private static XmlElement Properties(XmlNode shape) { return shape.FirstChild == null ? null : shape.FirstChild["cNvPr", P]; }

        private static int Id(XmlNode shape)
        {
            var c = Properties(shape);
            int id;
            return c != null && int.TryParse(c.GetAttribute("id"), out id) ? id : -1;
        }

        private static int ShapeId(XmlNode n) { n = Shape(n); return n == null ? -1 : Id(n); }

        /// <summary>Neither the shape nor a group around it is hidden, and the outermost one is among ids.</summary>
        private static bool IsShown(XmlNode n, ICollection<int> ids)
        {
            XmlNode top = null;
            for (n = Shape(n); n != null && n.LocalName != "spTree"; n = n.ParentNode)
            {
                var c = Properties(n);
                if (c == null) continue;       // a wrapper, not a shape
                string hidden = c.GetAttribute("hidden");
                if (hidden == "1" || hidden == "true") return false;
                top = n;
            }
            return top != null && n != null && (ids.Count == 0 || ids.Contains(Id(top)));
        }

        private static double Side(XmlElement crop, string name)
        {
            double v;
            return double.TryParse(crop.GetAttribute(name), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out v) ? v / 100000 : 0;
        }

        /// <summary>Relationship id -> full part name, for the files a part refers to.</summary>
        private static Dictionary<string, string> Targets(ZipArchive zip, string part)
        {
            var map = new Dictionary<string, string>();
            int slash = part.LastIndexOf('/');
            string folder = part.Substring(0, slash + 1), rels = folder + "_rels/" + part.Substring(slash + 1) + ".rels";
            if (zip.GetEntry(rels) == null) return map;
            foreach (XmlElement r in Xml(zip, rels).GetElementsByTagName("Relationship", "*"))
                if (r.GetAttribute("TargetMode") != "External")
                    map[r.GetAttribute("Id")] = new Uri(new Uri("http://x/" + folder), r.GetAttribute("Target")).AbsolutePath.TrimStart('/');
            return map;
        }

        private static XmlDocument Xml(ZipArchive zip, string part)
        {
            var d = new XmlDocument { XmlResolver = null };
            using (var s = new MemoryStream(Bytes(zip, part))) d.Load(s);
            return d;
        }

        private static byte[] Bytes(ZipArchive zip, string part)
        {
            var e = zip.GetEntry(part);
            if (e == null) return null;
            using (var s = e.Open())
            using (var m = new MemoryStream()) { s.CopyTo(m); return m.ToArray(); }
        }
    }
}
