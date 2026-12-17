using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using System.Xml.Linq;

namespace PptReview.OfficeCompanion
{
    public sealed class ShapeBox
    {
        public string Id;
        public string Name;
        public double X;
        public double Y;
        public double W;
        public double H;
        public string Text;
    }

    public sealed class ExtractedItem
    {
        public string ExternalId;
        public int Slide;
        public string Kind;      // "pin" | "box" | "slide"
        public double? X;
        public double? Y;
        public double? W;
        public double? H;
        public string Category;
        public string Text;
        public string Source;    // "powerpoint-comment" | "powerpoint-note"
        public string Author;
        public string Status;    // "open" | "resolved"
        public string CreatedAt;
        public Dictionary<string, object> Target;
    }

    public sealed class SyncSummary
    {
        public string DeckPath;
        public string CommentsPath;
        public int SlideCount;
        public int CommentCount;
        public int NoteCount;
        public int TotalComments;
        public int OpenComments;
        public int ResolvedComments;
        public int TotalNotes;
        public int OpenNotes;
        public int ResolvedNotes;
        public long ElapsedMs;
        public string AiPrompt;           // Default: comments only (never touches speaker notes!)
        public string PromptCommentsOnly;
        public string PromptNotesOnly;
        public string PromptAll;
    }

    public static class PptNotesExtractor
    {
        private static readonly XNamespace NsP = "http://schemas.openxmlformats.org/presentationml/2006/main";
        private static readonly XNamespace NsA = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private static readonly XNamespace NsR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly XNamespace NsRel = "http://schemas.openxmlformats.org/package/2006/relationships";

        public static string GetCommentsJsonPath(string deckPath)
        {
            string full = Path.GetFullPath(deckPath);
            string dir = Path.GetDirectoryName(full) ?? "";
            string baseName = Path.GetFileNameWithoutExtension(full);
            return Path.Combine(dir, baseName + ".ppt-comments.json");
        }

        private static double RoundPct(double val)
        {
            if (double.IsNaN(val) || double.IsInfinity(val)) return 0;
            if (val < 0) val = 0;
            if (val > 100) val = 100;
            return Math.Round(val * 10.0) / 10.0;
        }

        private static string NormalizeZipPath(string basePartPath, string target)
        {
            if (string.IsNullOrEmpty(target)) return "";
            string clean = target.Replace('\\', '/');
            if (clean.StartsWith("/"))
            {
                return clean.TrimStart('/');
            }
            string dir = "";
            int slash = basePartPath.LastIndexOf('/');
            if (slash >= 0) dir = basePartPath.Substring(0, slash + 1);

            var parts = new List<string>();
            foreach (string seg in (dir + clean).Split('/'))
            {
                if (string.IsNullOrEmpty(seg) || seg == ".") continue;
                if (seg == "..")
                {
                    if (parts.Count > 0) parts.RemoveAt(parts.Count - 1);
                }
                else
                {
                    parts.Add(seg);
                }
            }
            return string.Join("/", parts);
        }

        private static XDocument ReadXml(ZipArchive zip, string entryPath)
        {
            if (string.IsNullOrEmpty(entryPath)) return null;
            var entry = zip.GetEntry(entryPath);
            if (entry == null)
            {
                string lower = entryPath.ToLowerInvariant();
                entry = zip.Entries.FirstOrDefault(e => e.FullName.ToLowerInvariant() == lower);
            }
            if (entry == null) return null;
            using (var s = entry.Open())
            {
                return XDocument.Load(s);
            }
        }

        private static string GetRelsPath(string partPath)
        {
            int slash = partPath.LastIndexOf('/');
            if (slash < 0) return "_rels/" + partPath + ".rels";
            string dir = partPath.Substring(0, slash);
            string name = partPath.Substring(slash + 1);
            return dir + "/_rels/" + name + ".rels";
        }

        private static Dictionary<string, Tuple<string, string>> ReadRelationships(ZipArchive zip, string partPath)
        {
            var map = new Dictionary<string, Tuple<string, string>>(StringComparer.Ordinal);
            var doc = ReadXml(zip, GetRelsPath(partPath));
            if (doc == null || doc.Root == null) return map;
            foreach (var rel in doc.Root.Elements(NsRel + "Relationship"))
            {
                string id = (string)rel.Attribute("Id");
                string type = (string)rel.Attribute("Type") ?? "";
                string target = (string)rel.Attribute("Target") ?? "";
                if (!string.IsNullOrEmpty(id))
                {
                    map[id] = Tuple.Create(type, NormalizeZipPath(partPath, target));
                }
            }
            return map;
        }

        private static string ExtractAllText(XElement container)
        {
            if (container == null) return "";
            var paras = new List<string>();
            foreach (var p in container.Descendants(NsA + "p"))
            {
                var sb = new StringBuilder();
                foreach (var child in p.Elements())
                {
                    string ln = child.Name.LocalName;
                    if (ln == "r" || ln == "fld")
                    {
                        var t = child.Element(NsA + "t");
                        if (t != null) sb.Append(t.Value);
                    }
                    else if (ln == "br")
                    {
                        sb.Append("\n");
                    }
                    else if (ln == "t")
                    {
                        sb.Append(child.Value);
                    }
                }
                string line = sb.ToString().Trim();
                if (!string.IsNullOrEmpty(line)) paras.Add(line);
            }
            if (paras.Count == 0)
            {
                string raw = string.Concat(container.Descendants(NsA + "t").Select(t => t.Value));
                return Regex.Replace(raw, @"\s+", " ").Trim();
            }
            return string.Join("\n", paras);
        }

        private static void CollectShapesRecursive(XElement spTree, double slideW, double slideH, List<ShapeBox> output)
        {
            if (spTree == null) return;
            foreach (var el in spTree.Elements())
            {
                string ln = el.Name.LocalName;
                if (ln == "grpSp")
                {
                    CollectShapesRecursive(el, slideW, slideH, output);
                    continue;
                }
                if (ln != "sp" && ln != "pic" && ln != "graphicFrame") continue;

                XElement nvPr = null;
                if (ln == "sp") nvPr = el.Element(NsP + "nvSpPr");
                else if (ln == "pic") nvPr = el.Element(NsP + "nvPicPr");
                else if (ln == "graphicFrame") nvPr = el.Element(NsP + "nvGraphicFramePr");

                var cNvPr = nvPr != null ? nvPr.Element(NsP + "cNvPr") : null;
                string id = cNvPr != null ? ((string)cNvPr.Attribute("id") ?? "") : "";
                string name = cNvPr != null ? ((string)cNvPr.Attribute("name") ?? ln) : ln;

                XElement xfrm = null;
                if (ln == "graphicFrame") xfrm = el.Element(NsP + "xfrm");
                else
                {
                    var spPr = el.Element(NsP + "spPr");
                    if (spPr != null) xfrm = spPr.Element(NsA + "xfrm");
                }

                double x = 0, y = 0, w = 0, h = 0;
                if (xfrm != null)
                {
                    var off = xfrm.Element(NsA + "off");
                    var ext = xfrm.Element(NsA + "ext");
                    if (off != null && ext != null)
                    {
                        long ox, oy, cx, cy;
                        long.TryParse((string)off.Attribute("x"), out ox);
                        long.TryParse((string)off.Attribute("y"), out oy);
                        long.TryParse((string)ext.Attribute("cx"), out cx);
                        long.TryParse((string)ext.Attribute("cy"), out cy);
                        if (slideW > 0 && slideH > 0)
                        {
                            x = RoundPct((ox / slideW) * 100.0);
                            y = RoundPct((oy / slideH) * 100.0);
                            w = RoundPct((cx / slideW) * 100.0);
                            h = RoundPct((cy / slideH) * 100.0);
                        }
                    }
                }

                string text = Regex.Replace(ExtractAllText(el), @"\s+", " ").Trim();
                if (text.Length > 140) text = text.Substring(0, 140);

                output.Add(new ShapeBox
                {
                    Id = id,
                    Name = name,
                    X = x,
                    Y = y,
                    W = w,
                    H = h,
                    Text = text
                });
            }
        }

        private static Dictionary<string, object> ShapeToTarget(ShapeBox sh)
        {
            if (sh == null) return null;
            string snippet = (sh.Text ?? "").Trim();
            if (snippet.Length > 80) snippet = snippet.Substring(0, 80) + "…";
            return new Dictionary<string, object>
            {
                { "shapeName", sh.Name ?? "Shape" },
                { "textSnippet", snippet },
                { "box", new Dictionary<string, object>
                    {
                        { "x", sh.X },
                        { "y", sh.Y },
                        { "w", sh.W },
                        { "h", sh.H }
                    }
                }
            };
        }

        private static Dictionary<string, object> HitTestShapes(List<ShapeBox> shapes, double x, double y)
        {
            ShapeBox best = null;
            double bestScore = -1;
            foreach (var sh in shapes)
            {
                if (sh.W <= 0 || sh.H <= 0) continue;
                if (sh.W >= 96 && sh.H >= 96 && sh.X <= 2 && sh.Y <= 2) continue;
                if (x >= sh.X && x <= sh.X + sh.W && y >= sh.Y && y <= sh.Y + sh.H)
                {
                    double area = Math.Max(sh.W * sh.H, 1.0);
                    double score = (!string.IsNullOrWhiteSpace(sh.Text) ? 1000.0 : 1.0) / area;
                    if (score > bestScore)
                    {
                        bestScore = score;
                        best = sh;
                    }
                }
            }
            if (best != null) return ShapeToTarget(best);

            // Fallback: nearest shape center within 12% distance
            double minDist = 12.0;
            foreach (var sh in shapes)
            {
                if (sh.W <= 0 || sh.H <= 0) continue;
                if (sh.W >= 96 && sh.H >= 96 && sh.X <= 2 && sh.Y <= 2) continue;
                double cx = Math.Max(sh.X, Math.Min(x, sh.X + sh.W));
                double cy = Math.Max(sh.Y, Math.Min(y, sh.Y + sh.H));
                double dist = Math.Sqrt((x - cx) * (x - cx) + (y - cy) * (y - cy));
                if (dist < minDist)
                {
                    minDist = dist;
                    best = sh;
                }
            }
            return ShapeToTarget(best);
        }

        private static string InferCategory(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return "其他";
            if (text.Contains("删") || text.Contains("去掉") || text.Contains("精简") || text.Contains("太多")) return "删减";
            if (text.Contains("排版") || text.Contains("对齐") || text.Contains("大小") || text.Contains("位置") || text.Contains("放") || text.Contains("移")) return "排版";
            if (text.Contains("颜色") || text.Contains("配色") || text.Contains("图") || text.Contains("表") || text.Contains("样式") || text.Contains("视觉")) return "视觉";
            if (text.Contains("数据") || text.Contains("数字") || text.Contains("比例") || text.Contains("时间") || text.Contains("型号")) return "数据";
            if (text.Contains("文案") || text.Contains("字") || text.Contains("写") || text.Contains("改") || text.Contains("标题")) return "文案";
            return "其他";
        }

        private static Dictionary<string, string> ReadAuthors(ZipArchive zip)
        {
            var authors = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            // Classic commentAuthors.xml
            var classic = ReadXml(zip, "ppt/commentAuthors.xml");
            if (classic != null && classic.Root != null)
            {
                foreach (var a in classic.Root.Descendants().Where(e => e.Name.LocalName == "cmAuthor"))
                {
                    string id = (string)a.Attribute("id");
                    string name = (string)a.Attribute("name");
                    if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(name))
                    {
                        authors["classic:" + id] = name;
                    }
                }
            }

            // Modern M365 / Office 2021 authors.xml
            var modern = ReadXml(zip, "ppt/authors.xml");
            if (modern != null && modern.Root != null)
            {
                foreach (var a in modern.Root.Descendants().Where(e => e.Name.LocalName == "author"))
                {
                    string id = (string)a.Attribute("id");
                    string name = (string)a.Attribute("name");
                    if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(name))
                    {
                        authors["modern:" + id] = name;
                    }
                }
            }

            return authors;
        }

        private static void ParseClassicComments(
            XDocument doc,
            int slideIdx,
            double slideWEmu,
            double slideHEmu,
            List<ShapeBox> shapes,
            Dictionary<string, string> authors,
            List<ExtractedItem> results)
        {
            if (doc == null || doc.Root == null) return;
            double slideWPt = slideWEmu / 12700.0;
            double slideHPt = slideHEmu / 12700.0;

            int seq = 0;
            foreach (var cm in doc.Root.Descendants().Where(e => e.Name.LocalName == "cm"))
            {
                seq++;
                string authorId = (string)cm.Attribute("authorId") ?? "";
                string idx = (string)cm.Attribute("idx") ?? seq.ToString(CultureInfo.InvariantCulture);
                string dt = (string)cm.Attribute("dt") ?? DateTime.UtcNow.ToString("o");
                var textEl = cm.Elements().FirstOrDefault(e => e.Name.LocalName == "text");
                string text = textEl != null ? textEl.Value.Trim() : "";
                if (string.IsNullOrEmpty(text)) continue;

                double xPct = 50.0, yPct = 50.0;
                var posEl = cm.Elements().FirstOrDefault(e => e.Name.LocalName == "pos");
                if (posEl != null)
                {
                    double rawX, rawY;
                    if (double.TryParse((string)posEl.Attribute("x"), NumberStyles.Any, CultureInfo.InvariantCulture, out rawX) &&
                        double.TryParse((string)posEl.Attribute("y"), NumberStyles.Any, CultureInfo.InvariantCulture, out rawY))
                    {
                        // Standard ECMA-376 p:pos is in 1/8 pt; guard if stored in EMUs
                        if (rawX > slideWPt * 16.0 || rawY > slideHPt * 16.0)
                        {
                            xPct = RoundPct((rawX / slideWEmu) * 100.0);
                            yPct = RoundPct((rawY / slideHEmu) * 100.0);
                        }
                        else
                        {
                            xPct = RoundPct(((rawX / 8.0) / slideWPt) * 100.0);
                            yPct = RoundPct(((rawY / 8.0) / slideHPt) * 100.0);
                        }
                    }
                }

                string author;
                authors.TryGetValue("classic:" + authorId, out author);
                var target = HitTestShapes(shapes, xPct, yPct);

                results.Add(new ExtractedItem
                {
                    ExternalId = "ppt-cm-" + slideIdx + "-" + authorId + "-" + idx,
                    Slide = slideIdx,
                    Kind = "pin",
                    X = xPct,
                    Y = yPct,
                    Category = InferCategory(text),
                    Text = text,
                    Source = "powerpoint-comment",
                    Author = author,
                    Status = "open",
                    CreatedAt = dt,
                    Target = target
                });
            }
        }

        private sealed class ModernCommentRaw
        {
            public string Id;
            public string ParentId;
            public string Author;
            public string Created;
            public string Status;
            public string Text;
            public double? XPct;
            public double? YPct;
            public string AnchoredSpId;
        }

        private static void ParseModernComments(
            XDocument doc,
            int slideIdx,
            double slideWEmu,
            double slideHEmu,
            List<ShapeBox> shapes,
            Dictionary<string, string> authors,
            List<ExtractedItem> results)
        {
            if (doc == null || doc.Root == null) return;
            var rawList = new List<ModernCommentRaw>();

            foreach (var cm in doc.Root.Elements().Where(e => e.Name.LocalName == "cm"))
            {
                string id = (string)cm.Attribute("id") ?? "";
                string authorId = (string)cm.Attribute("authorId") ?? "";
                string created = (string)cm.Attribute("created") ?? DateTime.UtcNow.ToString("o");
                string statusAttr = ((string)cm.Attribute("status") ?? "").ToLowerInvariant();
                string status = (statusAttr == "resolved" || statusAttr == "closed" || statusAttr == "done") ? "resolved" : "open";
                string parentId = (string)cm.Attribute("parentCmId") ?? "";

                // Extract comment body text
                var txBody = cm.Elements().FirstOrDefault(e => e.Name.LocalName == "txBody");
                string text = txBody != null ? ExtractAllText(txBody) : ExtractAllText(cm);
                if (string.IsNullOrWhiteSpace(text)) continue;

                double? xPct = null;
                double? yPct = null;
                var posEl = cm.Elements().FirstOrDefault(e => e.Name.LocalName == "pos");
                if (posEl != null)
                {
                    double rx, ry;
                    if (double.TryParse((string)posEl.Attribute("x"), NumberStyles.Any, CultureInfo.InvariantCulture, out rx) &&
                        double.TryParse((string)posEl.Attribute("y"), NumberStyles.Any, CultureInfo.InvariantCulture, out ry))
                    {
                        if (slideWEmu > 0 && slideHEmu > 0)
                        {
                            // Modern comments store pos in EMUs (or 1/8pt in rare older writers)
                            double slideWPt = slideWEmu / 12700.0;
                            if (rx <= slideWPt * 16.0 && ry <= (slideHEmu / 12700.0) * 16.0 && (rx > 0 || ry > 0))
                            {
                                xPct = RoundPct(((rx / 8.0) / slideWPt) * 100.0);
                                yPct = RoundPct(((ry / 8.0) / (slideHEmu / 12700.0)) * 100.0);
                            }
                            else
                            {
                                xPct = RoundPct((rx / slideWEmu) * 100.0);
                                yPct = RoundPct((ry / slideHEmu) * 100.0);
                            }
                        }
                    }
                }

                // Extract anchored shape ID if present (spMkLst / spId / txMkLst / sp)
                string spId = null;
                foreach (var desc in cm.Descendants())
                {
                    var attr = desc.Attribute("spId") ?? desc.Attribute("id");
                    if (attr != null && (desc.Name.LocalName.IndexOf("sp", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                         desc.Name.LocalName.IndexOf("txMk", StringComparison.OrdinalIgnoreCase) >= 0))
                    {
                        if (desc.Name.LocalName != "cm" && !string.IsNullOrEmpty(attr.Value))
                        {
                            spId = attr.Value;
                            break;
                        }
                    }
                }

                string author;
                authors.TryGetValue("modern:" + authorId, out author);

                rawList.Add(new ModernCommentRaw
                {
                    Id = id,
                    ParentId = parentId,
                    Author = author,
                    Created = created,
                    Status = status,
                    Text = text.Trim(),
                    XPct = xPct,
                    YPct = yPct,
                    AnchoredSpId = spId
                });
            }

            // Group replies onto root comments so AI sees full conversation thread cleanly
            var roots = new List<ModernCommentRaw>();
            var repliesByParent = new Dictionary<string, List<ModernCommentRaw>>(StringComparer.OrdinalIgnoreCase);
            foreach (var r in rawList)
            {
                if (!string.IsNullOrEmpty(r.ParentId))
                {
                    List<ModernCommentRaw> list;
                    if (!repliesByParent.TryGetValue(r.ParentId, out list))
                    {
                        list = new List<ModernCommentRaw>();
                        repliesByParent[r.ParentId] = list;
                    }
                    list.Add(r);
                }
                else
                {
                    roots.Add(r);
                }
            }

            int idx = 0;
            foreach (var root in roots)
            {
                idx++;
                var sb = new StringBuilder(root.Text);
                List<ModernCommentRaw> replies;
                if (!string.IsNullOrEmpty(root.Id) && repliesByParent.TryGetValue(root.Id, out replies))
                {
                    foreach (var rep in replies)
                    {
                        sb.Append("\n↳ ");
                        if (!string.IsNullOrEmpty(rep.Author)) sb.Append(rep.Author).Append(": ");
                        sb.Append(rep.Text);
                    }
                }

                ShapeBox anchored = null;
                if (!string.IsNullOrEmpty(root.AnchoredSpId))
                {
                    anchored = shapes.FirstOrDefault(s => s.Id == root.AnchoredSpId);
                }

                double? xPct = root.XPct;
                double? yPct = root.YPct;
                Dictionary<string, object> target = null;

                if (anchored != null)
                {
                    target = ShapeToTarget(anchored);
                    if (!xPct.HasValue || !yPct.HasValue)
                    {
                        xPct = RoundPct(anchored.X + anchored.W * 0.5);
                        yPct = RoundPct(anchored.Y + anchored.H * 0.5);
                    }
                }
                else if (xPct.HasValue && yPct.HasValue)
                {
                    target = HitTestShapes(shapes, xPct.Value, yPct.Value);
                }

                string kind = (xPct.HasValue && yPct.HasValue) ? "pin" : "slide";
                string fullText = sb.ToString();

                results.Add(new ExtractedItem
                {
                    ExternalId = "ppt-mc-" + slideIdx + "-" + (string.IsNullOrEmpty(root.Id) ? idx.ToString(CultureInfo.InvariantCulture) : root.Id),
                    Slide = slideIdx,
                    Kind = kind,
                    X = xPct,
                    Y = yPct,
                    Category = InferCategory(fullText),
                    Text = fullText,
                    Source = "powerpoint-comment",
                    Author = root.Author,
                    Status = root.Status,
                    CreatedAt = root.Created,
                    Target = target
                });
            }
        }

        private static string ExtractSpeakerNotes(XDocument notesDoc)
        {
            if (notesDoc == null || notesDoc.Root == null) return "";
            var spTree = notesDoc.Root.Descendants(NsP + "spTree").FirstOrDefault();
            if (spTree == null) return "";

            var parts = new List<string>();
            foreach (var sp in spTree.Elements(NsP + "sp"))
            {
                var ph = sp.Descendants(NsP + "ph").FirstOrDefault();
                string phType = ph != null ? ((string)ph.Attribute("type") ?? "") : "";
                // Skip slide number, header, footer, date, slide thumbnail
                if (phType == "sldNum" || phType == "sldImg" || phType == "hdr" || phType == "ftr" || phType == "dt")
                {
                    continue;
                }
                if (phType == "body" || string.IsNullOrEmpty(phType))
                {
                    string txt = ExtractAllText(sp);
                    if (!string.IsNullOrWhiteSpace(txt)) parts.Add(txt);
                }
            }
            return string.Join("\n", parts).Trim();
        }

        private static byte[] ReadDeckBytesNonLocking(string resolvedDeck, string overrideArchivePath)
        {
            if (!string.IsNullOrEmpty(overrideArchivePath) && File.Exists(overrideArchivePath))
            {
                return File.ReadAllBytes(overrideArchivePath);
            }

            try
            {
                using (var fs = new FileStream(resolvedDeck, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                using (var ms = new MemoryStream())
                {
                    fs.CopyTo(ms);
                    return ms.ToArray();
                }
            }
            catch (IOException)
            {
                // Microsoft PowerPoint holds an exclusive lock on an open .pptx file.
                // Ask the running PowerPoint instance for a detached SaveCopyAs snapshot (does not alter FullName or Saved flag).
                string tempSnap = Path.Combine(
                    Path.GetTempPath(),
                    "ppt-review-snap-" + System.Diagnostics.Process.GetCurrentProcess().Id + "-" + Environment.TickCount + ".pptx");
                try
                {
                    object appObj = System.Runtime.InteropServices.Marshal.GetActiveObject("PowerPoint.Application");
                    if (appObj != null)
                    {
                        dynamic app = appObj;
                        try
                        {
                            for (int retry = 0; retry < 3; retry++)
                            {
                                try
                                {
                                    foreach (dynamic p in app.Presentations)
                                    {
                                        string pName = null;
                                        try { pName = (string)p.FullName; } catch { }
                                        if (!string.IsNullOrEmpty(pName) &&
                                            string.Equals(Path.GetFullPath(pName), resolvedDeck, StringComparison.OrdinalIgnoreCase))
                                        {
                                            p.SaveCopyAs(tempSnap);
                                            break;
                                        }
                                    }
                                    if (File.Exists(tempSnap)) break;
                                }
                                catch (System.Runtime.InteropServices.COMException)
                                {
                                    System.Threading.Thread.Sleep(200);
                                }
                            }
                        }
                        finally
                        {
                            try { System.Runtime.InteropServices.Marshal.ReleaseComObject(appObj); } catch { }
                        }
                    }
                    if (File.Exists(tempSnap))
                    {
                        return File.ReadAllBytes(tempSnap);
                    }
                }
                finally
                {
                    try { if (File.Exists(tempSnap)) File.Delete(tempSnap); } catch { }
                }
                throw;
            }
        }

        public static SyncSummary SyncToCommentsJson(string deckPath, bool includeSpeakerNotes = true, string overrideArchivePath = null)
        {
            var sw = System.Diagnostics.Stopwatch.StartNew();
            string resolvedDeck = Path.GetFullPath(deckPath);
            if (!File.Exists(resolvedDeck) && string.IsNullOrEmpty(overrideArchivePath))
            {
                throw new FileNotFoundException("找不到 PPTX 文件: " + resolvedDeck, resolvedDeck);
            }

            byte[] zipBytes = ReadDeckBytesNonLocking(resolvedDeck, overrideArchivePath);

            double slideWEmu = 12192000.0; // default 16:9 (13.333in)
            double slideHEmu = 6858000.0;
            int slideCount = 0;
            var extracted = new List<ExtractedItem>();
            int commentCount = 0;
            int noteCount = 0;

            using (var ms = new MemoryStream(zipBytes))
            using (var zip = new ZipArchive(ms, ZipArchiveMode.Read))
            {
                var presDoc = ReadXml(zip, "ppt/presentation.xml");
                if (presDoc == null || presDoc.Root == null)
                {
                    throw new InvalidDataException("无效的 PPTX 文件（缺少 ppt/presentation.xml）");
                }

                var sldSz = presDoc.Root.Element(NsP + "sldSz");
                if (sldSz != null)
                {
                    double cx, cy;
                    if (double.TryParse((string)sldSz.Attribute("cx"), NumberStyles.Any, CultureInfo.InvariantCulture, out cx) && cx > 0)
                        slideWEmu = cx;
                    if (double.TryParse((string)sldSz.Attribute("cy"), NumberStyles.Any, CultureInfo.InvariantCulture, out cy) && cy > 0)
                        slideHEmu = cy;
                }

                var presRels = ReadRelationships(zip, "ppt/presentation.xml");
                var authors = ReadAuthors(zip);

                var sldIdLst = presDoc.Root.Element(NsP + "sldIdLst");
                var slidePaths = new List<string>();
                if (sldIdLst != null)
                {
                    foreach (var sldId in sldIdLst.Elements(NsP + "sldId"))
                    {
                        string rId = (string)sldId.Attribute(NsR + "id");
                        Tuple<string, string> rel;
                        if (!string.IsNullOrEmpty(rId) && presRels.TryGetValue(rId, out rel))
                        {
                            slidePaths.Add(rel.Item2);
                        }
                    }
                }

                slideCount = slidePaths.Count;

                for (int i = 0; i < slidePaths.Count; i++)
                {
                    int slideIdx = i + 1;
                    string slidePath = slidePaths[i];
                    var slideDoc = ReadXml(zip, slidePath);
                    var shapes = new List<ShapeBox>();
                    if (slideDoc != null && slideDoc.Root != null)
                    {
                        var spTree = slideDoc.Root.Descendants(NsP + "spTree").FirstOrDefault();
                        CollectShapesRecursive(spTree, slideWEmu, slideHEmu, shapes);
                    }

                    var slideRels = ReadRelationships(zip, slidePath);
                    bool sawModern = false;

                    // 1. Modern M365 / Office 2021 Comments (preferred over legacy fallback copy)
                    foreach (var kv in slideRels.Values)
                    {
                        string relType = kv.Item1 ?? "";
                        string targetPath = kv.Item2 ?? "";
                        if (relType.IndexOf("modernComment", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            relType.IndexOf("threadedComment", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            (relType.EndsWith("/comments", StringComparison.OrdinalIgnoreCase) &&
                             Path.GetFileName(targetPath).IndexOf("modern", StringComparison.OrdinalIgnoreCase) >= 0))
                        {
                            var cmDoc = ReadXml(zip, targetPath);
                            int before = extracted.Count;
                            ParseModernComments(cmDoc, slideIdx, slideWEmu, slideHEmu, shapes, authors, extracted);
                            if (extracted.Count > before) sawModern = true;
                        }
                    }

                    // 2. Classic Comments (when not duplicated by Modern Comments)
                    if (!sawModern)
                    {
                        foreach (var kv in slideRels.Values)
                        {
                            string relType = kv.Item1 ?? "";
                            string targetPath = kv.Item2 ?? "";
                            if (relType.EndsWith("/comments", StringComparison.OrdinalIgnoreCase) &&
                                Path.GetFileName(targetPath).IndexOf("modern", StringComparison.OrdinalIgnoreCase) < 0)
                            {
                                var cmDoc = ReadXml(zip, targetPath);
                                ParseClassicComments(cmDoc, slideIdx, slideWEmu, slideHEmu, shapes, authors, extracted);
                            }
                        }
                    }

                    // 3. Speaker Notes (演讲者备注)
                    if (includeSpeakerNotes)
                    {
                        foreach (var kv in slideRels.Values)
                        {
                            string relType = kv.Item1 ?? "";
                            string targetPath = kv.Item2 ?? "";
                            if (relType.EndsWith("/notesSlide", StringComparison.OrdinalIgnoreCase))
                            {
                                var notesDoc = ReadXml(zip, targetPath);
                                string noteText = ExtractSpeakerNotes(notesDoc);
                                if (!string.IsNullOrWhiteSpace(noteText))
                                {
                                    extracted.Add(new ExtractedItem
                                    {
                                        ExternalId = "ppt-note-" + slideIdx,
                                        Slide = slideIdx,
                                        Kind = "slide",
                                        Category = InferCategory(noteText),
                                        Text = noteText,
                                        Source = "powerpoint-note",
                                        Status = "open",
                                        CreatedAt = DateTime.UtcNow.ToString("o")
                                    });
                                }
                            }
                        }
                    }
                }
            }

            commentCount = extracted.Count(e => e.Source == "powerpoint-comment");
            noteCount = extracted.Count(e => e.Source == "powerpoint-note");

            // Compute slideSize matching ppt-review schema
            double designWPt = Math.Round((slideWEmu / 12700.0) * 10.0) / 10.0;
            double designHPt = Math.Round((slideHEmu / 12700.0) * 10.0) / 10.0;
            int pxW = (int)Math.Round(designWPt * 4.0 / 3.0);
            int pxH = (int)Math.Round(designHPt * 4.0 / 3.0);
            double ratio = pxH > 0 ? (double)pxW / pxH : 16.0 / 9.0;
            string aspect = Math.Abs(ratio - 16.0 / 9.0) < 0.04 ? "16:9"
                          : Math.Abs(ratio - 4.0 / 3.0) < 0.04 ? "4:3"
                          : Math.Abs(ratio - 16.0 / 10.0) < 0.04 ? "16:10"
                          : Math.Round(ratio, 2).ToString(CultureInfo.InvariantCulture) + ":1";

            string commentsPath = GetCommentsJsonPath(resolvedDeck);
            var serializer = new JavaScriptSerializer { MaxJsonLength = 64 * 1024 * 1024 };

            var existingComments = new List<Dictionary<string, object>>();
            var existingNotes = new List<Dictionary<string, object>>();
            if (File.Exists(commentsPath))
            {
                try
                {
                    string rawJson = File.ReadAllText(commentsPath, Encoding.UTF8).TrimStart('\uFEFF');
                    var parsed = serializer.Deserialize<Dictionary<string, object>>(rawJson);
                    object rawListObj;
                    if (parsed != null && parsed.TryGetValue("comments", out rawListObj))
                    {
                        var arr = rawListObj as System.Collections.IEnumerable;
                        if (arr != null)
                        {
                            foreach (var item in arr)
                            {
                                var dict = item as Dictionary<string, object>;
                                if (dict != null) existingComments.Add(dict);
                            }
                        }
                    }
                    object rawNotesObj;
                    if (parsed != null && parsed.TryGetValue("notes", out rawNotesObj))
                    {
                        var arr = rawNotesObj as System.Collections.IEnumerable;
                        if (arr != null)
                        {
                            foreach (var item in arr)
                            {
                                var dict = item as Dictionary<string, object>;
                                if (dict != null) existingNotes.Add(dict);
                            }
                        }
                    }
                }
                catch
                {
                    existingComments.Clear();
                    existingNotes.Clear();
                }
            }

            // Separate comments[] (manual + powerpoint-comment) vs notes[] (powerpoint-note),
            // migrating any legacy powerpoint-note entries cleanly out of comments[]!
            var keptManualComments = new List<Dictionary<string, object>>();
            var prevCommentByExt = new Dictionary<string, Dictionary<string, object>>(StringComparer.Ordinal);
            var prevNoteByExt = new Dictionary<string, Dictionary<string, object>>(StringComparer.Ordinal);
            var keptManualNotes = new List<Dictionary<string, object>>();
            int maxCommentIdNum = 0;
            int maxNoteIdNum = 0;

            foreach (var n in existingNotes)
            {
                string idStr = n.ContainsKey("id") ? Convert.ToString(n["id"]) : "";
                var m = Regex.Match(idStr ?? "", @"^n-(\d+)$");
                if (m.Success)
                {
                    int num = int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
                    if (num > maxNoteIdNum) maxNoteIdNum = num;
                }
                string extId = n.ContainsKey("externalId") ? Convert.ToString(n["externalId"]) : "";
                string src = n.ContainsKey("source") ? Convert.ToString(n["source"]) : "powerpoint-note";
                if (src == "powerpoint-note" && !string.IsNullOrEmpty(extId))
                {
                    prevNoteByExt[extId] = n;
                }
                else
                {
                    keptManualNotes.Add(n);
                }
            }

            foreach (var c in existingComments)
            {
                string src = GetStr(c, "source", "");
                string extId = GetStr(c, "externalId", "");
                if (src == "powerpoint-note")
                {
                    // Migrate legacy note out of comments[] (fallback to ppt-note-<slide> if externalId missing)
                    string noteKey = !string.IsNullOrEmpty(extId) ? extId : ("ppt-note-" + GetInt(c, "slide", 0));
                    if (!prevNoteByExt.ContainsKey(noteKey))
                    {
                        prevNoteByExt[noteKey] = c;
                    }
                    continue;
                }

                string idStr = c.ContainsKey("id") ? Convert.ToString(c["id"]) : "";
                var m = Regex.Match(idStr ?? "", @"^c-(\d+)$");
                if (m.Success)
                {
                    int num = int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
                    if (num > maxCommentIdNum) maxCommentIdNum = num;
                }

                if (src == "powerpoint-comment" && !string.IsNullOrEmpty(extId))
                {
                    prevCommentByExt[extId] = c;
                }
                else
                {
                    keptManualComments.Add(c);
                }
            }

            string nowIso = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ss.fffZ", CultureInfo.InvariantCulture);
            var mergedComments = new List<Dictionary<string, object>>(keptManualComments);
            var mergedNotes = new List<Dictionary<string, object>>(keptManualNotes);

            foreach (var item in extracted)
            {
                if (item.Source == "powerpoint-note")
                {
                    Dictionary<string, object> prev;
                    prevNoteByExt.TryGetValue(item.ExternalId, out prev);

                    string id;
                    string createdAt;
                    string status;
                    if (prev != null)
                    {
                        string prevId = prev.ContainsKey("id") ? Convert.ToString(prev["id"]) : "";
                        if (Regex.IsMatch(prevId ?? "", @"^n-\d+$"))
                        {
                            id = prevId;
                        }
                        else
                        {
                            maxNoteIdNum++;
                            id = "n-" + maxNoteIdNum.ToString("D3", CultureInfo.InvariantCulture);
                        }
                        createdAt = prev.ContainsKey("createdAt") ? Convert.ToString(prev["createdAt"]) : item.CreatedAt;
                        string prevText = prev.ContainsKey("text") ? Convert.ToString(prev["text"]) : "";
                        string prevStatus = prev.ContainsKey("status") ? Convert.ToString(prev["status"]) : "open";
                        status = prevText != item.Text ? "open" : prevStatus;
                    }
                    else
                    {
                        maxNoteIdNum++;
                        id = "n-" + maxNoteIdNum.ToString("D3", CultureInfo.InvariantCulture);
                        createdAt = string.IsNullOrEmpty(item.CreatedAt) ? nowIso : item.CreatedAt;
                        status = "open";
                    }

                    mergedNotes.Add(new Dictionary<string, object>
                    {
                        { "id", id },
                        { "slide", item.Slide },
                        { "text", item.Text },
                        { "source", "powerpoint-note" },
                        { "externalId", item.ExternalId },
                        { "status", status },
                        { "createdAt", createdAt },
                        { "updatedAt", nowIso }
                    });
                    continue;
                }

                // Review comment (powerpoint-comment)
                Dictionary<string, object> prevCm;
                prevCommentByExt.TryGetValue(item.ExternalId, out prevCm);

                string cid;
                string cCreated;
                string cStatus;
                if (prevCm != null)
                {
                    cid = Convert.ToString(prevCm["id"]);
                    cCreated = prevCm.ContainsKey("createdAt") ? Convert.ToString(prevCm["createdAt"]) : item.CreatedAt;
                    string prevText = prevCm.ContainsKey("text") ? Convert.ToString(prevCm["text"]) : "";
                    string prevStatus = prevCm.ContainsKey("status") ? Convert.ToString(prevCm["status"]) : "open";
                    if (item.Status == "resolved") cStatus = "resolved";
                    else if (prevText != item.Text) cStatus = "open";
                    else cStatus = prevStatus;
                }
                else
                {
                    maxCommentIdNum++;
                    cid = "c-" + maxCommentIdNum.ToString("D3", CultureInfo.InvariantCulture);
                    cCreated = string.IsNullOrEmpty(item.CreatedAt) ? nowIso : item.CreatedAt;
                    cStatus = item.Status ?? "open";
                }

                var entry = new Dictionary<string, object>
                {
                    { "id", cid },
                    { "slide", item.Slide },
                    { "kind", item.Kind }
                };
                if (item.Kind != "slide" && item.X.HasValue && item.Y.HasValue)
                {
                    entry["x"] = item.X.Value;
                    entry["y"] = item.Y.Value;
                }
                if (item.Kind == "box" && item.W.HasValue && item.H.HasValue)
                {
                    entry["w"] = item.W.Value;
                    entry["h"] = item.H.Value;
                }
                entry["category"] = item.Category ?? "其他";
                entry["text"] = item.Text;
                if (item.Target != null) entry["target"] = item.Target;
                entry["source"] = item.Source;
                if (!string.IsNullOrEmpty(item.Author)) entry["author"] = item.Author;
                entry["externalId"] = item.ExternalId;
                entry["status"] = cStatus;
                entry["createdAt"] = cCreated;
                entry["updatedAt"] = nowIso;

                mergedComments.Add(entry);
            }

            Comparison<Dictionary<string, object>> bySlideThenId = (a, b) =>
            {
                int sa = GetInt(a, "slide", 0);
                int sb = GetInt(b, "slide", 0);
                if (sa != sb) return sa.CompareTo(sb);
                return string.CompareOrdinal(GetStr(a, "id", ""), GetStr(b, "id", ""));
            };
            mergedComments.Sort(bySlideThenId);
            mergedNotes.Sort(bySlideThenId);

            int openComments = mergedComments.Count(c => GetStr(c, "status", "open") != "resolved");
            int resolvedComments = mergedComments.Count - openComments;
            int openNotes = mergedNotes.Count(n => GetStr(n, "status", "open") != "resolved");
            int resolvedNotes = mergedNotes.Count - openNotes;

            var docObj = new Dictionary<string, object>
            {
                { "schemaVersion", 1 },
                { "deckPath", resolvedDeck },
                { "deckName", Path.GetFileName(resolvedDeck) },
                { "commentsPath", commentsPath },
                { "slideCount", slideCount },
                { "slideSize", new Dictionary<string, object>
                    {
                        { "width", pxW },
                        { "height", pxH },
                        { "aspectRatio", aspect },
                        { "designWidthPt", designWPt },
                        { "designHeightPt", designHPt }
                    }
                },
                { "updatedAt", nowIso },
                { "summary", new Dictionary<string, object>
                    {
                        { "total", mergedComments.Count },
                        { "open", openComments },
                        { "resolved", resolvedComments }
                    }
                },
                { "notesSummary", new Dictionary<string, object>
                    {
                        { "total", mergedNotes.Count },
                        { "open", openNotes },
                        { "resolved", resolvedNotes }
                    }
                },
                { "comments", mergedComments },
                { "notes", mergedNotes }
            };

            // Write clean pretty UTF-8 JSON atomically (unescaping JavaScriptSerializer's HTML escapes like \u0026 -> &)
            string rawSerialized = UnescapeHtmlJson(serializer.Serialize(docObj));
            string jsonOut = FormatPrettyJson(rawSerialized) + "\n";
            string tmpPath = commentsPath + ".tmp-" + System.Diagnostics.Process.GetCurrentProcess().Id + "-" + Environment.TickCount;
            File.WriteAllText(tmpPath, jsonOut, new UTF8Encoding(false));
            try
            {
                if (File.Exists(commentsPath))
                {
                    File.Replace(tmpPath, commentsPath, null);
                }
                else
                {
                    File.Move(tmpPath, commentsPath);
                }
            }
            catch
            {
                File.WriteAllText(commentsPath, jsonOut, new UTF8Encoding(false));
                try { if (File.Exists(tmpPath)) File.Delete(tmpPath); } catch { }
            }

            string promptComments = BuildAiPrompt(resolvedDeck, commentsPath, mergedComments, mergedNotes, "comments");
            string promptNotes = BuildAiPrompt(resolvedDeck, commentsPath, mergedComments, mergedNotes, "notes");
            string promptAll = BuildAiPrompt(resolvedDeck, commentsPath, mergedComments, mergedNotes, "all");
            sw.Stop();

            return new SyncSummary
            {
                DeckPath = resolvedDeck,
                CommentsPath = commentsPath,
                SlideCount = slideCount,
                CommentCount = commentCount,
                NoteCount = noteCount,
                TotalComments = mergedComments.Count,
                OpenComments = openComments,
                ResolvedComments = resolvedComments,
                TotalNotes = mergedNotes.Count,
                OpenNotes = openNotes,
                ResolvedNotes = resolvedNotes,
                ElapsedMs = sw.ElapsedMilliseconds,
                AiPrompt = promptComments,
                PromptCommentsOnly = promptComments,
                PromptNotesOnly = promptNotes,
                PromptAll = promptAll
            };
        }

        private static string GetStr(Dictionary<string, object> dict, string key, string fallback = "")
        {
            object val;
            if (dict != null && dict.TryGetValue(key, out val) && val != null)
            {
                return Convert.ToString(val, CultureInfo.InvariantCulture) ?? fallback;
            }
            return fallback;
        }

        private static int GetInt(Dictionary<string, object> dict, string key, int fallback = 0)
        {
            object val;
            if (dict != null && dict.TryGetValue(key, out val) && val != null)
            {
                try { return Convert.ToInt32(val, CultureInfo.InvariantCulture); } catch { }
            }
            return fallback;
        }

        private static string UnescapeHtmlJson(string s)
        {
            if (string.IsNullOrEmpty(s)) return s;
            return s
                .Replace("\\u0026", "&")
                .Replace("\\u003c", "<")
                .Replace("\\u003e", ">")
                .Replace("\\u0027", "'");
        }

        public static string BuildAiPrompt(
            string deckPath,
            string commentsPath,
            List<Dictionary<string, object>> comments,
            List<Dictionary<string, object>> notes,
            string scope = "comments")
        {
            string normScope = (scope == "notes" || scope == "all") ? scope : "comments";
            var pendingComments = normScope == "notes"
                ? new List<Dictionary<string, object>>()
                : comments.Where(c => GetStr(c, "status", "open") != "resolved").ToList();
            var pendingNotes = normScope == "comments"
                ? new List<Dictionary<string, object>>()
                : notes.Where(n => GetStr(n, "status", "open") != "resolved").ToList();

            int totalSelected = pendingComments.Count + pendingNotes.Count;
            string scopeLabel = normScope == "notes"
                ? "演讲者备注"
                : normScope == "all"
                    ? "审阅批注与演讲者备注"
                    : "审阅批注（仅改批注，保留各页演讲者备注不动）";

            var sb = new StringBuilder();
            sb.AppendLine("请根据以下 PPT " + scopeLabel + "修改幻灯片：");
            sb.AppendLine("- PPT 文件：" + deckPath);
            sb.AppendLine("- 批注 JSON：" + commentsPath);
            sb.AppendLine("- 范围：" + scopeLabel + " · 共 " + totalSelected + " 条待处理");
            sb.AppendLine();

            if (totalSelected == 0)
            {
                sb.AppendLine("（当前筛选范围内没有待处理条目）");
            }
            else
            {
                if (pendingComments.Count > 0)
                {
                    if (normScope == "all") sb.AppendLine("### 审阅批注（" + pendingComments.Count + " 条）");
                    foreach (var c in pendingComments)
                    {
                        string id = GetStr(c, "id", "c-000");
                        int slide = GetInt(c, "slide", 1);
                        string cat = GetStr(c, "category", "其他");
                        string kind = GetStr(c, "kind", GetStr(c, "type", "slide"));
                        string src = GetStr(c, "source", "");
                        string srcTag = src == "powerpoint-comment" ? " [PPT批注]" : "";

                        string loc = "整页";
                        if (kind == "box" && c.ContainsKey("x") && c.ContainsKey("y"))
                        {
                            loc = string.Format(CultureInfo.InvariantCulture, "区域 ({0}%, {1}%, 宽 {2}%, 高 {3}%)",
                                c["x"], c["y"], c.ContainsKey("w") ? c["w"] : 0, c.ContainsKey("h") ? c["h"] : 0);
                        }
                        else if ((kind == "pin" || kind == "point") && c.ContainsKey("x") && c.ContainsKey("y"))
                        {
                            loc = string.Format(CultureInfo.InvariantCulture, "坐标 ({0}%, {1}%)", c["x"], c["y"]);
                        }

                        string targetInfo = "";
                        if (c.ContainsKey("target"))
                        {
                            var t = c["target"] as Dictionary<string, object>;
                            if (t != null)
                            {
                                string sName = GetStr(t, "shapeName", "");
                                string snip = GetStr(t, "textSnippet", "");
                                if (!string.IsNullOrEmpty(sName))
                                {
                                    targetInfo = " | 命中元素: " + sName + (string.IsNullOrEmpty(snip) ? "" : "「" + snip + "」");
                                }
                            }
                        }

                        string text = GetStr(c, "text", "");
                        sb.AppendFormat("- [{0}] 第 {1} 页 [{2}]{3} {4}{5}：{6}\n", id, slide, cat, srcTag, loc, targetInfo, text);
                    }
                }

                if (pendingNotes.Count > 0)
                {
                    if (pendingComments.Count > 0) sb.AppendLine();
                    if (normScope == "all") sb.AppendLine("### 演讲者备注（" + pendingNotes.Count + " 条）");
                    foreach (var n in pendingNotes)
                    {
                        string id = GetStr(n, "id", "n-000");
                        int slide = GetInt(n, "slide", 1);
                        string text = GetStr(n, "text", "");
                        sb.AppendFormat("- [{0}] 第 {1} 页 [演讲者备注]：{2}\n", id, slide, text);
                    }
                }
            }

            sb.AppendLine();
            if (normScope == "comments")
            {
                sb.AppendLine("注意：本次仅处理以上「审阅批注」，请勿改动各页原有的演讲者备注（Notes）。");
            }
            sb.Append("修改完成后，请保存 PPT，并将对应条目在 JSON 中标记为 `\"status\": \"resolved\"`（或调用 MCP 工具 `ppt_review_resolve`）。");
            return sb.ToString();
        }

        // Minimal lightweight JSON pretty-printer so output stays clean & human-readable
        private static string FormatPrettyJson(string json)
        {
            var sb = new StringBuilder(json.Length * 2);
            bool inString = false;
            bool escaped = false;
            int indent = 0;

            for (int i = 0; i < json.Length; i++)
            {
                char ch = json[i];
                if (inString)
                {
                    sb.Append(ch);
                    if (escaped) escaped = false;
                    else if (ch == '\\') escaped = true;
                    else if (ch == '"') inString = false;
                    continue;
                }

                switch (ch)
                {
                    case '"':
                        inString = true;
                        sb.Append(ch);
                        break;
                    case '{':
                    case '[':
                        sb.Append(ch);
                        if (i + 1 < json.Length && json[i + 1] != '}' && json[i + 1] != ']')
                        {
                            indent++;
                            sb.Append('\n').Append(' ', indent * 2);
                        }
                        break;
                    case '}':
                    case ']':
                        if (i > 0 && json[i - 1] != '{' && json[i - 1] != '[')
                        {
                            indent = Math.Max(0, indent - 1);
                            sb.Append('\n').Append(' ', indent * 2);
                        }
                        sb.Append(ch);
                        break;
                    case ',':
                        sb.Append(ch).Append('\n').Append(' ', indent * 2);
                        break;
                    case ':':
                        sb.Append(": ");
                        break;
                    default:
                        if (!char.IsWhiteSpace(ch)) sb.Append(ch);
                        break;
                }
            }
            return sb.ToString();
        }
    }
}
