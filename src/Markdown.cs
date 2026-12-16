using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace OneNoteMarkdown
{
    public class Heading
    {
        public int Level;
        public string Text;
        public string Slug;
    }

    public class RenderResult
    {
        public string Title;
        public List<XElement> Rows = new List<XElement>();
        public List<Heading> Headings = new List<Heading>();
    }

    // One OneNote page of a file: the file's own page, or the subpage of an H1 / H2 heading.
    public class Part
    {
        public int PageLevel = 1;
        public int HeadingLevel;   // 0 for the file's own page
        public string Slug;
        public string TitleHtml;
        public List<XElement> Rows = new List<XElement>();
    }

    // Markdown subset -> OneNote outline rows (one:OE).
    public partial class Markdown
    {
        public static readonly XNamespace One = "http://schemas.microsoft.com/office/onenote/2013/onenote";
        public const string AnchorHost = "https://anchor.invalid/";
        // Links to other Markdown files, resolved after the pages exist.
        public const string FileHost = "https://file.invalid/";
        public const double PageWidth = 620;

        static readonly Regex Fence = new Regex(@"^\s*(```+|~~~+)\s*([\w+#.-]*)");
        static readonly Regex HeadingLine = new Regex(@"^(#{1,6})\s+(.*?)\s*#*\s*$");
        static readonly Regex ListLine = new Regex(@"^(\s*)([-*+]|\d+[.)])\s+(.*)$");
        static readonly Regex Rule = new Regex(@"^\s*((-\s*){3,}|(\*\s*){3,}|(_\s*){3,})$");
        static readonly Regex TableSeparator = new Regex(@"^\s*\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)*\|?\s*$");
        static readonly Regex ImageRef = new Regex(@"!\[([^\]]*)\]\(\s*<?([^)>]+?)>?(\s+""[^""]*"")?\s*\)(\{[^}]*\})?");

        readonly string baseDir;
        readonly RenderResult result = new RenderResult();
        readonly Dictionary<string, int> slugs = new Dictionary<string, int>();

        Markdown(string baseDir) { this.baseDir = baseDir; }

        public static RenderResult Render(string text, string baseDir, string fallbackTitle)
        {
            List<string> lines = new List<string>(text.Replace("\r\n", "\n").Replace("\t", "    ").Split('\n'));
            // Front matter is site configuration, not content.
            if (lines.Count > 1 && lines[0].Trim() == "---")
            {
                int end = lines.FindIndex(1, delegate(string l) { return l.Trim() == "---"; });
                if (end > 0) lines.RemoveRange(0, end + 1);
            }
            IncludeSnippets(lines, baseDir, 0);
            StripComments(lines);
            List<string> footnotes = Footnotes(lines);
            NormalizeImages(lines);
            Markdown md = new Markdown(baseDir);
            md.result.Title = fallbackTitle;
            int first = lines.FindIndex(delegate(string l) { return l.Trim().Length > 0; });
            if (first >= 0)
            {
                Match h = HeadingLine.Match(lines[first]);
                if (h.Success && h.Groups[1].Length == 1)
                {
                    md.result.Title = Plain(Regex.Replace(h.Groups[2].Value, @"\s*\{[:#.][^}]*\}\s*$", ""));
                    lines.RemoveAt(first);
                }
            }
            md.Blocks(lines, md.result.Rows, true);
            if (footnotes.Count > 0)
            {
                md.result.Rows.Add(Row("<span style='color:#BFBFBF'>" + new string('─', 40) + "</span>"));
                md.Blocks(footnotes, md.result.Rows, true);
            }
            return md.result;
        }

        // Every H1 / H2 starts a subpage; deeper headings stay inside it. OneNote has three page levels,
        // so H2 is one level below H1 when the file has H1s of its own besides its title.
        public static List<Part> Split(RenderResult doc)
        {
            List<Part> parts = new List<Part> { new Part { TitleHtml = Escape(doc.Title) } };
            bool underH1 = false;
            int heading = 0;
            foreach (XElement row in doc.Rows)
            {
                int level = (int?)row.Attribute("quickStyleIndex") ?? 0;
                if (level == 0 || level > 2)
                {
                    if (level > 0) heading++;
                    parts[parts.Count - 1].Rows.Add(row);
                    continue;
                }
                if (level == 1) underH1 = true;
                Part part = new Part
                {
                    PageLevel = level == 2 && underH1 ? 3 : 2, HeadingLevel = level,
                    Slug = doc.Headings[heading++].Slug, TitleHtml = row.Element(One + "T").Value
                };
                // A list right under the heading is nested in its row.
                XElement nested = row.Element(One + "OEChildren");
                if (nested != null)
                {
                    XElement holder = Row("");
                    holder.Add(nested);
                    part.Rows.Add(holder);
                }
                parts.Add(part);
            }
            foreach (Part part in parts)
            {
                while (part.Rows.Count > 0 && IsSpacer(part.Rows[part.Rows.Count - 1])) part.Rows.RemoveAt(part.Rows.Count - 1);
                while (part.Rows.Count > 0 && IsSpacer(part.Rows[0])) part.Rows.RemoveAt(0);
            }
            return parts;
        }

        static void StripComments(List<string> lines)
        {
            bool code = false, comment = false;
            for (int i = 0; i < lines.Count; i++)
            {
                if (!comment && Fence.IsMatch(lines[i])) code = !code;
                if (code) continue;
                string line = lines[i];
                if (comment)
                {
                    int end = line.IndexOf("-->", StringComparison.Ordinal);
                    if (end < 0) { lines[i] = ""; continue; }
                    line = line.Substring(end + 3);
                    comment = false;
                }
                line = Regex.Replace(line, "<!--.*?-->", "");
                int start = line.IndexOf("<!--", StringComparison.Ordinal);
                if (start >= 0 && line.IndexOf('`') < 0) { line = line.Substring(0, start); comment = true; }
                lines[i] = line;
            }
        }

        static void NormalizeImages(List<string> lines)
        {
            Dictionary<string, string> refs = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (string line in lines)
            {
                Match d = Regex.Match(line, @"^\s{0,3}\[([^\]]+)\]:\s+<?([^>\s]+)>?");
                if (d.Success) refs[d.Groups[1].Value] = d.Groups[2].Value;
            }
            bool code = false;
            for (int i = 0; i < lines.Count; i++)
            {
                if (Fence.IsMatch(lines[i])) code = !code;
                if (code) continue;
                if (Regex.IsMatch(lines[i], @"^\s{0,3}\[[^\]]+\]:\s")) { lines[i] = ""; continue; }
                lines[i] = Regex.Replace(lines[i], @"(!?)\[([^\]]*)\]\[([^\]]*)\]", delegate(Match r)
                {
                    string url, key = r.Groups[3].Value.Length > 0 ? r.Groups[3].Value : r.Groups[2].Value;
                    return refs.TryGetValue(key, out url) ? r.Groups[1].Value + "[" + r.Groups[2].Value + "](" + url + ")" : r.Value;
                });
                lines[i] = Regex.Replace(lines[i], @"<img\b[^>]*?\bsrc\s*=\s*[""']([^""']+)[""'][^>]*>", "![]($1)", RegexOptions.IgnoreCase);
            }
        }

        void Blocks(List<string> lines, List<XElement> rows, bool topLevel)
        {
            int i = 0;
            while (i < lines.Count)
            {
                string line = lines[i];
                if (line.Trim().Length == 0) { i++; continue; }

                if (Extension(lines, ref i, rows)) continue;

                Match fence = Fence.Match(line);
                if (fence.Success)
                {
                    List<string> code = new List<string>();
                    string mark = fence.Groups[1].Value;
                    int indent = line.Length - line.TrimStart().Length;
                    for (i++; i < lines.Count && !lines[i].TrimStart().StartsWith(mark); i++)
                        code.Add(Unindent(lines[i], indent));
                    i++;
                    string info = line.Substring(fence.Groups[2].Index + fence.Groups[2].Length);
                    Match title = Regex.Match(info, "title=\"([^\"]*)\"");
                    if (title.Success) rows.Add(Row("<b>" + CodeTitleMark + Escape(title.Groups[1].Value) + "</b>"));
                    rows.Add(CodeBlock(string.Join("\n", code.ToArray()), fence.Groups[2].Value, info));
                    rows.Add(Row(""));
                    continue;
                }

                Match heading = HeadingLine.Match(line);
                if (heading.Success)
                {
                    int level = heading.Groups[1].Length;
                    string content = Regex.Replace(heading.Groups[2].Value, @"\s*\{[:#.][^}]*\}\s*$", "");
                    string html = Inline(content);
                    if (topLevel)
                    {
                        if (rows.Count > 0 && !IsSpacer(rows[rows.Count - 1])) rows.Add(Row(""));
                        XElement row = Row(html);
                        row.SetAttributeValue("quickStyleIndex", level);
                        rows.Add(row);
                        string plain = Plain(content);
                        result.Headings.Add(new Heading { Level = level, Text = plain, Slug = UniqueSlug(slugs, plain) });
                    }
                    else rows.Add(Row("<b>" + html + "</b>"));
                    i++;
                    continue;
                }

                if (Rule.IsMatch(line))
                {
                    rows.Add(Row("<span style='color:#BFBFBF'>" + new string('─', 40) + "</span>"));
                    i++;
                    continue;
                }

                if (line.Contains("|") && i + 1 < lines.Count && lines[i + 1].Contains("-") && TableSeparator.IsMatch(lines[i + 1]))
                {
                    List<string[]> cells = new List<string[]>();
                    cells.Add(SplitRow(line));
                    for (i += 2; i < lines.Count && lines[i].Contains("|"); i++) cells.Add(SplitRow(lines[i]));
                    rows.Add(DataTable(cells, Alignments(lines, i, cells.Count)));
                    rows.Add(Row(""));
                    continue;
                }

                if (line.TrimStart().StartsWith(">"))
                {
                    List<string> quoted = new List<string>();
                    for (; i < lines.Count && lines[i].TrimStart().StartsWith(">"); i++)
                    {
                        string q = lines[i].TrimStart().Substring(1);
                        quoted.Add(q.StartsWith(" ") ? q.Substring(1) : q);
                    }
                    List<XElement> inner = new List<XElement>();
                    Blocks(quoted, inner, false);
                    if (inner.Count == 0) inner.Add(Row(""));
                    rows.Add(Box(inner, "#FFF4D6", false));
                    rows.Add(Row(""));
                    continue;
                }

                if (ListLine.IsMatch(line))
                {
                    // OneNote draws list markers left of their paragraph, so the list is nested
                    // under the line above to keep the markers inside the text margin.
                    List<XElement> items = new List<XElement>();
                    i = List(lines, i, items);
                    if (rows.Count == 0 || rows[rows.Count - 1].Element(One + "T") == null) rows.Add(Row(""));
                    Children(rows[rows.Count - 1]).Add(items.ToArray());
                    rows.Add(Row(""));
                    continue;
                }

                if (line.StartsWith("    "))
                {
                    List<string> code = new List<string>();
                    for (; i < lines.Count && (lines[i].StartsWith("    ") || lines[i].Trim().Length == 0); i++)
                        code.Add(Unindent(lines[i], 4));
                    while (code.Count > 0 && code[code.Count - 1].Trim().Length == 0) code.RemoveAt(code.Count - 1);
                    rows.Add(CodeBlock(string.Join("\n", code.ToArray()), ""));
                    rows.Add(Row(""));
                    continue;
                }

                StringBuilder paragraph = new StringBuilder(line.Trim());
                bool hardBreak = line.EndsWith("  ");
                for (i++; i < lines.Count && !StartsBlock(lines, i); i++)
                {
                    paragraph.Append(hardBreak ? "\n" : " ").Append(lines[i].Trim());
                    hardBreak = lines[i].EndsWith("  ");
                }
                Paragraph(paragraph.ToString(), rows);
            }
        }

        static bool IsSpacer(XElement row)
        {
            XElement t = row.Element(One + "T");
            return t != null && t.Value.Length == 0 && row.Element(One + "OEChildren") == null;
        }

        static bool StartsBlock(List<string> lines, int i)
        {
            string l = lines[i];
            return l.Trim().Length == 0 || StartsExtension(lines, i) || Fence.IsMatch(l) || HeadingLine.IsMatch(l) || Rule.IsMatch(l)
                || ListLine.IsMatch(l) || l.TrimStart().StartsWith(">") || l.TrimStart().StartsWith("|");
        }

        static string Unindent(string line, int indent)
        {
            int n = 0;
            while (n < indent && n < line.Length && line[n] == ' ') n++;
            return line.Substring(n);
        }

        // Nested lists become nested one:OEChildren.
        int List(List<string> lines, int i, List<XElement> rows)
        {
            List<KeyValuePair<int, XElement>> stack = new List<KeyValuePair<int, XElement>>();
            while (i < lines.Count)
            {
                Match m = ListLine.Match(lines[i]);
                if (!m.Success)
                {
                    if (lines[i].Trim().Length == 0)
                    {
                        if (i + 1 < lines.Count && (ListLine.IsMatch(lines[i + 1]) || lines[i + 1].StartsWith("  "))) { i++; continue; }
                        break;
                    }
                    if (!lines[i].StartsWith(" ") && StartsBlock(lines, i)) break;
                    XElement owner = stack[stack.Count - 1].Value;
                    if (Fence.IsMatch(lines[i]) || lines[i].TrimStart().StartsWith(">"))
                    {
                        // A block that belongs to the item: collect it and render as a child.
                        int indent = lines[i].Length - lines[i].TrimStart().Length;
                        List<string> block = new List<string>();
                        Match f = Fence.Match(lines[i]);
                        do { block.Add(Unindent(lines[i], indent)); i++; }
                        while (i < lines.Count && (f.Success
                            ? !lines[i].TrimStart().StartsWith(f.Groups[1].Value)
                            : lines[i].TrimStart().StartsWith(">")));
                        if (f.Success && i < lines.Count) { block.Add(lines[i].TrimStart()); i++; }
                        List<XElement> inner = new List<XElement>();
                        Blocks(block, inner, false);
                        Children(owner).Add(inner.ToArray());
                        continue;
                    }
                    XElement text = owner.Element(One + "T");
                    XCData data = (XCData)text.FirstNode;
                    data.Value += " " + Inline(lines[i].Trim());
                    i++;
                    continue;
                }

                int depth = m.Groups[1].Length;
                string marker = m.Groups[2].Value;
                string body = m.Groups[3].Value;
                if (body.StartsWith("[ ] ")) body = "☐ " + body.Substring(4);
                else if (body.StartsWith("[x] ") || body.StartsWith("[X] ")) body = "☑ " + body.Substring(4);

                XElement kind = char.IsDigit(marker[0])
                    ? new XElement(One + "Number", new XAttribute("numberSequence", 0), new XAttribute("numberFormat", "##."))
                    : new XElement(One + "Bullet", new XAttribute("bullet", 2));
                List<XElement> images = new List<XElement>();
                body = ImageRef.Replace(body, delegate(Match im)
                {
                    images.Add(Image(im.Groups[1].Value, im.Groups[2].Value, PageWidth - 60, Width(im.Groups[4].Value)));
                    return "";
                });
                XElement item = new XElement(One + "OE", new XElement(One + "List", kind),
                    new XElement(One + "T", new XCData(Inline(body.Trim()))));
                if (images.Count > 0) Children(item).Add(images.ToArray());

                while (stack.Count > 0 && stack[stack.Count - 1].Key >= depth) stack.RemoveAt(stack.Count - 1);
                if (stack.Count == 0) rows.Add(item);
                else Children(stack[stack.Count - 1].Value).Add(item);
                stack.Add(new KeyValuePair<int, XElement>(depth, item));
                i++;
            }
            return i;
        }

        static XElement Children(XElement oe)
        {
            XElement c = oe.Element(One + "OEChildren");
            if (c == null) { c = new XElement(One + "OEChildren"); oe.Add(c); }
            return c;
        }

        void Paragraph(string text, List<XElement> rows, double maxWidth = PageWidth)
        {
            int at = 0;
            foreach (Match m in ImageRef.Matches(text))
            {
                string before = text.Substring(at, m.Index - at).Trim();
                if (before.Length > 0) rows.Add(Row(Inline(before)));
                rows.Add(Image(m.Groups[1].Value, m.Groups[2].Value, maxWidth, Width(m.Groups[4].Value)));
                at = m.Index + m.Length;
            }
            string rest = text.Substring(at).Trim();
            if (rest.Length > 0) rows.Add(Row(Inline(rest)));
        }

        XElement Image(string alt, string path, double maxWidth, double wanted)
        {
            if (path.StartsWith("http://") || path.StartsWith("https://"))
                return Row("<a href=\"" + Escape(path) + "\">" + Escape(alt.Length > 0 ? alt : path) + "</a>");
            string full = Locate(baseDir, Uri.UnescapeDataString(path));
            if (File.Exists(full))
            {
                byte[] bytes = File.ReadAllBytes(full);
                int w, h;
                string format;
                if (ImageInfo.Read(bytes, out format, out w, out h))
                {
                    double width = wanted > 0 ? wanted : w * 0.75, height = width * h / w;
                    if (width > maxWidth) { height = height * maxWidth / width; width = maxWidth; }
                    return new XElement(One + "OE", new XElement(One + "Image", new XAttribute("format", format),
                        new XElement(One + "Size", new XAttribute("width", width), new XAttribute("height", height),
                            new XAttribute("isSetByUser", "true")),
                        new XElement(One + "Data", Convert.ToBase64String(bytes))));
                }
            }
            return Row("<span style='color:#C00000'>[Không chèn được ảnh: " + Escape(path) + "]</span>");
        }

        // "/images/a.png" means from the documentation root: the nearest parent that has it.
        public static string Locate(string baseDir, string path)
        {
            if (!path.StartsWith("/")) return Path.Combine(baseDir, path);
            string relative = path.TrimStart('/');
            for (string dir = baseDir; !string.IsNullOrEmpty(dir); dir = Path.GetDirectoryName(dir))
                if (File.Exists(Path.Combine(dir, relative))) return Path.Combine(dir, relative);
            return Path.Combine(baseDir, relative);
        }

        static string[] SplitRow(string line)
        {
            string s = line.Trim();
            if (s.StartsWith("|")) s = s.Substring(1);
            if (s.EndsWith("|") && !s.EndsWith("\\|")) s = s.Substring(0, s.Length - 1);
            string[] parts = Regex.Split(s, @"(?<!\\)\|");
            for (int i = 0; i < parts.Length; i++) parts[i] = parts[i].Trim().Replace("\\|", "|");
            return parts;
        }

        // The separator row sits right above the data rows that were just consumed.
        static string[] Alignments(List<string> lines, int end, int count)
        {
            return SplitRow(lines[end - count]).Select(c => c.StartsWith(":") && c.EndsWith(":") ? "center" : c.EndsWith(":") ? "right" : null).ToArray();
        }

        XElement DataTable(List<string[]> cells, string[] alignments)
        {
            int columns = cells[0].Length;
            double[] weight = new double[columns];
            double total = 0;
            for (int c = 0; c < columns; c++)
            {
                foreach (string[] row in cells)
                    if (c < row.Length) weight[c] = Math.Max(weight[c], Math.Min(row[c].Length, 60));
                weight[c] = Math.Max(weight[c], 8);
                total += weight[c];
            }
            XElement cols = new XElement(One + "Columns");
            for (int c = 0; c < columns; c++)
                cols.Add(new XElement(One + "Column", new XAttribute("index", c),
                    new XAttribute("width", Math.Max(40, Math.Round(PageWidth * weight[c] / total))),
                    new XAttribute("isLocked", "true")));
            XElement table = new XElement(One + "Table", new XAttribute("bordersVisible", "true"),
                new XAttribute("hasHeaderRow", "true"), cols);
            for (int r = 0; r < cells.Count; r++)
            {
                XElement row = new XElement(One + "Row");
                for (int c = 0; c < columns; c++)
                {
                    List<XElement> content = new List<XElement>();
                    double width = (double)cols.Elements().ElementAt(c).Attribute("width");
                    if (c < cells[r].Length) Paragraph(cells[r][c], content, width - 10);
                    if (content.Count == 0) content.Add(Row(""));
                    if (r == 0)
                        foreach (XElement oe in content)
                        {
                            XElement t = oe.Element(One + "T");
                            if (t != null) t.ReplaceNodes(new XCData("<b>" + t.Value + "</b>"));
                        }
                    if (c < alignments.Length && alignments[c] != null)
                        foreach (XElement oe in content) oe.SetAttributeValue("alignment", alignments[c]);
                    XElement cell = new XElement(One + "Cell", new XElement(One + "OEChildren", content.ToArray()));
                    if (r == 0) cell.SetAttributeValue("shadingColor", "#DCE9F5");
                    row.Add(cell);
                }
                table.Add(row);
            }
            return new XElement(One + "OE", table);
        }

        static XElement CodeBlock(string code, string language, string options = "")
        {
            int number = 0;
            Match start = Regex.Match(options, "linenums=\"(\\d+)");
            if (start.Success) number = int.Parse(start.Groups[1].Value);
            HashSet<int> marked = new HashSet<int>();
            Match highlight = Regex.Match(options, "hl_lines=\"([\\d\\s-]+)\"");
            if (highlight.Success)
                foreach (Match range in Regex.Matches(highlight.Groups[1].Value, @"(\d+)(?:-(\d+))?"))
                    for (int n = int.Parse(range.Groups[1].Value); n <= int.Parse(range.Groups[2].Success ? range.Groups[2].Value : range.Groups[1].Value); n++)
                        marked.Add(n);

            List<XElement> rows = new List<XElement>();
            List<string> lines = Highlighter.Lines(code, language);
            int width = (number + lines.Count - 1).ToString().Length;
            for (int i = 0; i < lines.Count; i++)
            {
                string line = lines[i];
                if (marked.Contains(i + 1)) line = "<span style='background:#FFF3A3'>" + (line.Length > 0 ? line : "&nbsp;") + "</span>";
                if (number > 0)
                    line = "<span style='color:" + LineNumberColor + "'>" + (number + i).ToString().PadLeft(width).Replace(" ", "&nbsp;")
                        + "&nbsp;&nbsp;</span>" + line;
                XElement row = Row(line);
                row.SetAttributeValue("style", "font-family:Consolas;font-size:10.0pt");
                row.SetAttributeValue("lang", "yo");
                rows.Add(row);
            }
            return Box(rows, "#F5F5F5", false);
        }

        // A one-cell table is the only way to get a shaded block in OneNote.
        public static XElement Box(List<XElement> rows, string color, bool borders)
        {
            return new XElement(One + "OE", new XElement(One + "Table",
                new XAttribute("bordersVisible", borders ? "true" : "false"),
                new XElement(One + "Columns", new XElement(One + "Column", new XAttribute("index", 0),
                    new XAttribute("width", PageWidth), new XAttribute("isLocked", "true"))),
                new XElement(One + "Row", new XElement(One + "Cell", new XAttribute("shadingColor", color),
                    new XElement(One + "OEChildren", rows.ToArray())))));
        }

        public static XElement Row(string html)
        {
            return new XElement(One + "OE", new XElement(One + "T", new XCData(html)));
        }

        public static string Escape(string s)
        {
            return s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
        }

        public static string Inline(string text)
        {
            List<string> kept = new List<string>();
            Func<string, string> keep = delegate(string html) { kept.Add(html); return "\u0001" + (kept.Count - 1) + "\u0001"; };

            text = Regex.Replace(text, @"(`+)(.+?)\1", delegate(Match m)
            {
                return keep("<span style='font-family:Consolas;background:#EEEEEE'>" + Escape(m.Groups[2].Value.Trim()) + "</span>");
            });
            text = Regex.Replace(text, @"\\([\\`*_{}\[\]()#+\-.!|~<>])", delegate(Match m) { return keep(Escape(m.Groups[1].Value)); });
            text = Regex.Replace(text, @"!?\[((?:[^\[\]]|\[[^\]]*\])*)\]\(\s*<?([^)>\s]*)>?(?:\s+""[^""]*"")?\s*\)", delegate(Match m)
            {
                string label = Emphasis(Escape(m.Groups[1].Value));
                string url = m.Groups[2].Value;
                if (url.StartsWith("#")) url = AnchorHost + Uri.EscapeDataString(Uri.UnescapeDataString(url.Substring(1)).ToLowerInvariant());
                else if (Regex.IsMatch(url, @"^[^:]*\.(md|markdown)(#.*)?$", RegexOptions.IgnoreCase)) url = FileHost + Uri.EscapeDataString(Uri.UnescapeDataString(url));
                else if (!Regex.IsMatch(url, @"^(https?|mailto|onenote|file):", RegexOptions.IgnoreCase)) return keep(label);
                return keep("<a href=\"" + Escape(url) + "\">" + label + "</a>");
            });
            text = Regex.Replace(text, @"<?\bhttps?://[^\s<>)""']+[^\s<>)""'.,;:]>?", delegate(Match m)
            {
                string url = m.Value.Trim('<', '>');
                return keep("<a href=\"" + Escape(url) + "\">" + Escape(url) + "</a>");
            });
            text = Emphasis(Escape(text)).Replace("\n", "<br>");
            // Kept pieces may contain other placeholders (code inside a link label).
            for (int i = 0; i < 3 && text.IndexOf('\u0001') >= 0; i++)
                text = Regex.Replace(text, "\u0001(\\d+)\u0001", delegate(Match m) { return kept[int.Parse(m.Groups[1].Value)]; });
            return text;
        }

        static string Emphasis(string s)
        {
            s = Regex.Replace(s, @"\*\*(?=\S)(.+?)(?<=\S)\*\*", "<b>$1</b>");
            s = Regex.Replace(s, @"(?<!\w)__(?=\S)(.+?)(?<=\S)__(?!\w)", "<b>$1</b>");
            s = Regex.Replace(s, @"\*(?=[^\s*])(.+?)(?<=[^\s*])\*", "<i>$1</i>");
            s = Regex.Replace(s, @"(?<!\w)_(?=\S)(.+?)(?<=\S)_(?!\w)", "<i>$1</i>");
            s = Regex.Replace(s, @"~~(?=\S)(.+?)(?<=\S)~~", "<del>$1</del>");
            s = Regex.Replace(s, @"==(?=\S)(.+?)(?<=\S)==", "<span style='background:#FFF3A3'>$1</span>");
            s = Regex.Replace(s, @"\^\^(?=\S)(.+?)(?<=\S)\^\^", "<span style='text-decoration:underline'>$1</span>");
            s = Regex.Replace(s, @"\+\+([a-zA-Z0-9]+(?:\+[a-zA-Z0-9-]+)*)\+\+", delegate(Match k)
            {
                return string.Join("+", k.Groups[1].Value.Split('+').Select(key =>
                    "<span style='font-family:Consolas;background:#E4E4E4'>&nbsp;" + char.ToUpperInvariant(key[0]) + key.Substring(1) + "&nbsp;</span>").ToArray());
            });
            s = Regex.Replace(s, @"\^([^\s^]+)\^", "<span style='vertical-align:super'>$1</span>");
            return Regex.Replace(s, @"(?<!~)~([^\s~]+)~(?!~)", "<span style='vertical-align:sub'>$1</span>");
        }

        public static string Plain(string markdown)
        {
            string s = Regex.Replace(markdown, @"!?\[([^\]]*)\]\([^)]*\)", "$1");
            s = Regex.Replace(s, @"(\*\*|~~|`)", "");
            s = Regex.Replace(s, @"(?<!\w)[*_]|[*_](?!\w)", "");
            return s.Trim();
        }

        public static string UniqueSlug(Dictionary<string, int> slugs, string text)
        {
            string slug = Regex.Replace(text.ToLowerInvariant(), @"[^\p{L}\p{M}\p{N}\s_-]", "").Trim().Replace(' ', '-');
            int n;
            if (!slugs.TryGetValue(slug, out n)) { slugs[slug] = 1; return slug; }
            slugs[slug] = n + 1;
            return slug + "-" + n;
        }
    }

    static class ImageInfo
    {
        public static bool Read(byte[] b, out string format, out int width, out int height)
        {
            format = null;
            width = height = 0;
            if (b.Length > 24 && b[0] == 0x89 && b[1] == 'P')
            {
                format = "png";
                width = Big(b, 16, 4);
                height = Big(b, 20, 4);
            }
            else if (b.Length > 10 && b[0] == 'G' && b[1] == 'I')
            {
                format = "gif";
                width = b[6] | b[7] << 8;
                height = b[8] | b[9] << 8;
            }
            else if (b.Length > 4 && b[0] == 0xFF && b[1] == 0xD8)
            {
                int i = 2;
                while (i + 9 < b.Length && b[i] == 0xFF)
                {
                    int marker = b[i + 1];
                    if (marker >= 0xC0 && marker <= 0xCF && marker != 0xC4 && marker != 0xC8 && marker != 0xCC)
                    {
                        format = "jpg";
                        height = Big(b, i + 5, 2);
                        width = Big(b, i + 7, 2);
                        break;
                    }
                    i += 2 + Big(b, i + 2, 2);
                }
            }
            return format != null && width > 0 && height > 0;
        }

        static int Big(byte[] b, int at, int count)
        {
            int v = 0;
            for (int i = 0; i < count; i++) v = v << 8 | b[at + i];
            return v;
        }
    }
}
