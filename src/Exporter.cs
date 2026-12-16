using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace OneNoteMarkdown
{
    // OneNote page -> Markdown file, images saved next to it in <name>.assets.
    public class Exporter
    {
        static readonly XNamespace One = Markdown.One;
        readonly Dictionary<string, string> styles = new Dictionary<string, string>();
        readonly StringBuilder md = new StringBuilder();
        string assetDir, assetName;
        int images;

        // The first page is the file's own; each following one is the subpage of a heading.
        public static void Save(IList<XDocument> pages, string markdownFile)
        {
            Exporter e = new Exporter();
            string full = Path.GetFullPath(markdownFile);
            Directory.CreateDirectory(Path.GetDirectoryName(full));
            e.assetName = Path.GetFileNameWithoutExtension(full) + ".assets";
            e.assetDir = Path.Combine(Path.GetDirectoryName(full), e.assetName);
            foreach (XDocument page in pages) e.Append(page);
            File.WriteAllText(full, Regex.Replace(e.md.ToString(), "\n{3,}", "\n\n").Trim() + "\n", new UTF8Encoding(false));
        }

        void Append(XDocument page)
        {
            styles.Clear();
            foreach (XElement def in page.Root.Elements(One + "QuickStyleDef"))
                styles[(string)def.Attribute("index")] = (string)def.Attribute("name");

            int level = 1;
            foreach (XElement meta in page.Root.Elements(One + "Meta"))
                if ((string)meta.Attribute("name") == "onm-heading") level = (int)meta.Attribute("content");
            XElement title = page.Root.Element(One + "Title");
            if (title != null) Block(new string('#', level) + " " + Regex.Replace(Text(title.Value), @"\*\*", ""));
            foreach (XElement outline in page.Root.Elements(One + "Outline"))
                Rows(outline.Element(One + "OEChildren"), "");
            foreach (XElement image in page.Root.Elements(One + "Image")) Block(Picture(image));
        }

        void Block(string text) { md.Append("\n").Append(text).Append("\n"); }

        void Rows(XElement children, string indent)
        {
            if (children == null) return;
            bool inList = false;
            string codeTitle = null;
            foreach (XElement oe in children.Elements(One + "OE"))
            {
                XElement list = oe.Element(One + "List");
                XElement t = oe.Element(One + "T");
                XElement table = oe.Element(One + "Table");
                XElement image = oe.Element(One + "Image");
                string text = t == null ? "" : Content(oe);

                // A code block's title is a paragraph of its own on the page.
                string bare = text.Trim('*');
                if (bare.StartsWith(Markdown.CodeTitleMark)) { codeTitle = bare.Substring(Markdown.CodeTitleMark.Length); continue; }

                XElement nested = oe.Element(One + "OEChildren");
                if (list == null && t != null && nested != null)
                {
                    string head = Fold(oe, text);
                    if (head != null)
                    {
                        // A definition starts on the ":" line itself.
                        string body = Nested(nested).Replace("\n", "\n    ");
                        Block(head.EndsWith("\n:") ? head + "   " + body : head + "\n    " + body);
                        inList = false;
                        continue;
                    }
                }

                string style;
                styles.TryGetValue((string)oe.Attribute("quickStyleIndex") ?? "", out style);
                Match heading = Regex.Match(style ?? "", "^h([1-6])$");

                if (list != null)
                {
                    if (!inList && indent.Length == 0) md.Append("\n");
                    inList = true;
                    string mark = list.Element(One + "Number") != null ? "1. " : "- ";
                    if (text.StartsWith("☐ ")) text = "[ ] " + text.Substring(2);
                    else if (text.StartsWith("☑ ")) text = "[x] " + text.Substring(2);
                    md.Append(indent).Append(mark).Append(text).Append("\n");
                }
                else
                {
                    inList = false;
                    if (heading.Success && t != null) Block(new string('#', int.Parse(heading.Groups[1].Value)) + " " + Regex.Replace(text, @"\*\*", ""));
                    else if (t != null && text.Length > 0) Block(Regex.IsMatch(text, "^─+$") ? "---" : text);
                    else if (t != null) md.Append("\n");
                }
                if (table != null)
                {
                    string block = Table(table);
                    if (codeTitle != null && block.StartsWith("```")) block = "``` title=\"" + codeTitle + "\"" + block.Substring(3);
                    codeTitle = null;
                    Block(block);
                }
                if (image != null) Block(indent + (indent.Length > 0 ? "  " : "") + Picture(image));
                Rows(oe.Element(One + "OEChildren"), list != null ? indent + "   " : indent);
            }
        }

        // The MkDocs line for a paragraph that owns an indented block, or null for ordinary text.
        static string Fold(XElement oe, string text)
        {
            if (!text.StartsWith("**") || !text.EndsWith("**") || text.Length < 5) return null;
            string bare = text.Substring(2, text.Length - 4);
            if (bare.StartsWith(Markdown.TabMark)) return "=== \"" + bare.Substring(Markdown.TabMark.Length) + "\"";
            foreach (string[] kind in Markdown.Admonitions)
                if (bare.StartsWith(kind[1] + " "))
                    return ((string)oe.Attribute("collapsed") == "1" ? "??? " : "???+ ") + kind[0] + " \"" + bare.Substring(kind[1].Length + 1) + "\"";
            return bare.Contains("**") ? null : bare + "\n:";
        }

        // The Markdown of a block inside another one.
        string Nested(XElement children)
        {
            Exporter inner = new Exporter { assetDir = assetDir, assetName = assetName, images = images };
            foreach (KeyValuePair<string, string> s in styles) inner.styles[s.Key] = s.Value;
            inner.Rows(children, "");
            images = inner.images;
            return Regex.Replace(inner.md.ToString(), "\n{3,}", "\n\n").Trim();
        }

        // Formatting that covers a whole paragraph is moved by OneNote to the paragraph's own style.
        static string Content(XElement oe)
        {
            string html = string.Concat(oe.Elements(One + "T").Select(x => x.Value).ToArray());
            string text = Text(html);
            string style = (string)oe.Attribute("style") ?? "";
            return text.Length > 0 && style.Contains("Consolas") && !text.Contains("`") ? "`" + text + "`" : text;
        }

        static bool IsCode(XElement oe)
        {
            string style = (string)oe.Attribute("style") ?? "";
            XElement t = oe.Element(One + "T");
            return t != null && (style.Contains("Consolas") || Regex.IsMatch(t.Value, @"^\s*<span[^>]*font-family:\s*Consolas"));
        }

        string Table(XElement table)
        {
            List<XElement> rows = table.Elements(One + "Row").ToList();
            if (rows.Count == 1 && rows[0].Elements(One + "Cell").Count() == 1)
            {
                XElement inner = rows[0].Element(One + "Cell").Element(One + "OEChildren");
                List<XElement> lines = inner.Elements(One + "OE").ToList();
                if (lines.All(IsCode))
                {
                    // Line numbers are decoration, not code.
                    string code = string.Join("\n", lines.Select(l => Raw(Regex.Replace(l.Element(One + "T").Value,
                        @"<span[^>]*color:\s*" + Markdown.LineNumberColor + @"[^>]*>.*?</span>", "", RegexOptions.IgnoreCase | RegexOptions.Singleline))).ToArray());
                    return "```\n" + code + "\n```";
                }
                string body = Nested(inner);
                foreach (string[] kind in Markdown.Admonitions)
                {
                    Match head = Regex.Match(body, @"^\*\*" + Regex.Escape(kind[1]) + @"\s+(.*?)\*\*[ \t]*\n?");
                    if (!head.Success) continue;
                    string rest = body.Substring(head.Length).Trim();
                    return "!!! " + kind[0] + " \"" + head.Groups[1].Value + "\"\n    " + rest.Replace("\n", "\n    ");
                }
                return "> " + body.Replace("\n", "\n> ");
            }

            StringBuilder result = new StringBuilder();
            for (int r = 0; r < rows.Count; r++)
            {
                List<string> cells = new List<string>();
                foreach (XElement cell in rows[r].Elements(One + "Cell"))
                {
                    List<string> parts = new List<string>();
                    foreach (XElement oe in cell.Descendants(One + "OE"))
                    {
                        if (oe.Element(One + "T") != null) parts.Add(Content(oe));
                        foreach (XElement image in oe.Elements(One + "Image")) parts.Add(Picture(image));
                    }
                    string value = string.Join(" ", parts.ToArray()).Replace("\n", " ").Replace("|", "\\|");
                    if (r == 0) value = Regex.Replace(value, @"^\*\*(.*)\*\*$", "$1");
                    cells.Add(value);
                }
                result.Append("| ").Append(string.Join(" | ", cells.ToArray())).Append(" |\n");
                if (r == 0) result.Append("|").Append(string.Concat(Enumerable.Range(0, cells.Count).Select(c => Separator(rows, c)).ToArray())).Append("\n");
            }
            return result.ToString().TrimEnd();
        }

        static string Separator(List<XElement> rows, int column)
        {
            XElement cell = rows[rows.Count - 1].Elements(One + "Cell").ElementAtOrDefault(column);
            XElement oe = cell == null ? null : cell.Descendants(One + "OE").FirstOrDefault();
            string alignment = oe == null ? null : (string)oe.Attribute("alignment");
            return alignment == "center" ? ":-:|" : alignment == "right" ? "--:|" : "---|";
        }

        string Picture(XElement image)
        {
            XElement data = image.Element(One + "Data");
            if (data == null) return "";
            string format = (string)image.Attribute("format") ?? "png";
            string name = "image" + (++images) + "." + Regex.Replace(format, "[^A-Za-z0-9]", "");
            Directory.CreateDirectory(assetDir);
            File.WriteAllBytes(Path.Combine(assetDir, name), Convert.FromBase64String(data.Value));
            return "![](" + Uri.EscapeUriString(assetName) + "/" + name + ")";
        }

        static string Raw(string html)
        {
            string s = Regex.Replace(html, @"<br\s*/?>\n?", "\n", RegexOptions.IgnoreCase);
            return WebUtility.HtmlDecode(Regex.Replace(s, "<[^>]+>", "")).Replace(' ', ' ');
        }

        // OneNote hands formatting back as styled spans; accept those and the plain tags.
        public static string Text(string html)
        {
            Stack<string[]> open = new Stack<string[]>();
            StringBuilder result = new StringBuilder();
            string closed = null;
            int closedAt = -1;
            foreach (Match m in Regex.Matches(html.Replace("\r", ""), @"<(/?)([a-zA-Z]+)([^>]*)>|[^<]+"))
            {
                if (!m.Groups[2].Success)
                {
                    result.Append(Decode(m.Value.Replace("\n", " ")));
                    continue;
                }
                string tag = m.Groups[2].Value.ToLowerInvariant();
                if (tag == "br") { result.Append("\n"); continue; }
                if (m.Groups[1].Value == "/")
                {
                    if (open.Count == 0) continue;
                    string[] mark = open.Pop();
                    result.Append(mark[1]);
                    closed = mark[1];
                    closedAt = result.Length;
                    continue;
                }
                string attributes = m.Groups[3].Value, before = "", after = "";
                if (tag == "a")
                {
                    Match href = Regex.Match(attributes, @"href\s*=\s*[""']([^""']*)[""']");
                    if (href.Success) { before = "["; after = "](" + Decode(href.Groups[1].Value) + ")"; }
                }
                else if (Regex.IsMatch(attributes, @"background:\s*#E4E4E4")) { before = after = "++"; }
                else if (Regex.IsMatch(attributes, @"font-family:\s*Consolas")) { before = after = "`"; }
                else
                {
                    if (tag == "b" || Regex.IsMatch(attributes, @"font-weight:\s*bold")) before += "**";
                    if (tag == "i" || Regex.IsMatch(attributes, @"font-style:\s*italic")) before += "*";
                    if (tag == "del" || attributes.Contains("line-through")) before += "~~";
                    if (Regex.IsMatch(attributes, @"background:\s*#FFF3A3")) before += "==";
                    if (Regex.IsMatch(attributes, @"vertical-align:\s*super")) before += "^";
                    if (Regex.IsMatch(attributes, @"vertical-align:\s*sub")) before += "~";
                    char[] reversed = before.ToCharArray();
                    Array.Reverse(reversed);
                    after = new string(reversed);
                }
                // OneNote cuts one run into several spans: join them again.
                if (before.Length > 0 && before != "[" && closed == before && closedAt == result.Length) result.Length -= closed.Length;
                else result.Append(before);
                closedAt = -1;
                open.Push(new string[] { before, after });
            }
            // Keys: "++ Ctrl ++" + "+" + "++ P ++" -> ++ctrl+p++
            string text = Regex.Replace(result.ToString(), @"\+\+\s*([A-Za-z0-9-]+)\s*\+\+", k => "++" + k.Groups[1].Value.ToLowerInvariant() + "++");
            return text.Replace("+++++", "+").Trim();
        }

        // Also characters outside the basic plane (emoji), which OneNote writes as numbers.
        static string Decode(string text)
        {
            text = Regex.Replace(text, @"&#(\d+);", m => char.ConvertFromUtf32(int.Parse(m.Groups[1].Value)));
            return WebUtility.HtmlDecode(text).Replace('\u00A0', ' ');
        }
    }
}
