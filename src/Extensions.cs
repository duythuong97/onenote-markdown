using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace OneNoteMarkdown
{
    // The parts of MkDocs / Material / PyMdown that matter for writing documentation.
    public partial class Markdown
    {
        public const string CodeTitleMark = "📄 ";
        public const string TabMark = "▸ ";
        public const string LineNumberColor = "#A0A0A0";

        // type, icon, default title, background
        public static readonly string[][] Admonitions =
        {
            new[] { "note", "📝", "Note", "#E8F1FD" }, new[] { "abstract", "📋", "Abstract", "#E3F6FC" },
            new[] { "info", "ℹ️", "Info", "#E0F7FA" }, new[] { "tip", "💡", "Tip", "#E0F5F1" },
            new[] { "success", "✅", "Success", "#E5F7E9" }, new[] { "question", "❓", "Question", "#EEF8E4" },
            new[] { "warning", "⚠️", "Warning", "#FFF4D6" }, new[] { "failure", "❌", "Failure", "#FDEBEB" },
            new[] { "danger", "⚡", "Danger", "#FDE7EA" }, new[] { "bug", "🐞", "Bug", "#FCE4EC" },
            new[] { "example", "🧪", "Example", "#EFEAFB" }, new[] { "quote", "❝", "Quote", "#F2F2F2" }
        };

        static readonly Regex Admonition = new Regex(@"^(!!!|\?\?\?\+?)\s+([\w-]+)(?:\s+[\w-]+)*?(?:\s+""(.*)"")?\s*$");
        static readonly Regex Tab = new Regex(@"^===!?\+?\s+""(.*)""\s*$");
        static readonly Regex Definition = new Regex(@"^:\s{1,4}(.*)$");
        static readonly Regex Snippet = new Regex(@"^(\s*)-{1,}8<-{1,}\s+[""'](.+?)[""']\s*$");
        static readonly Regex FootnoteDefinition = new Regex(@"^\[\^([^\]]+)\]:\s*(.*)$");

        static bool StartsExtension(List<string> lines, int i)
        {
            string l = lines[i];
            return Admonition.IsMatch(l) || Tab.IsMatch(l) || Definition.IsMatch(l)
                || (i + 1 < lines.Count && Definition.IsMatch(lines[i + 1]));
        }

        // Indented body of an admonition, tab or footnote; i is left after it.
        static List<string> Body(List<string> lines, ref int i)
        {
            List<string> body = new List<string>();
            for (; i < lines.Count && (lines[i].StartsWith("    ") || lines[i].Trim().Length == 0); i++)
                body.Add(Unindent(lines[i], 4));
            while (body.Count > 0 && body[body.Count - 1].Trim().Length == 0) body.RemoveAt(body.Count - 1);
            return body;
        }

        bool Extension(List<string> lines, ref int i, List<XElement> rows)
        {
            Match m = Admonition.Match(lines[i]);
            if (m.Success)
            {
                string[] kind = Admonitions.FirstOrDefault(a => a[0] == m.Groups[2].Value.ToLowerInvariant()) ?? Admonitions[0];
                string title = m.Groups[3].Success ? m.Groups[3].Value
                    : m.Groups[2].Value.Length > 0 ? char.ToUpperInvariant(m.Groups[2].Value[0]) + m.Groups[2].Value.Substring(1) : kind[2];
                i++;
                List<XElement> inner = new List<XElement>();
                Blocks(Body(lines, ref i), inner, false);
                XElement head = Row("<b>" + kind[1] + " " + Inline(title) + "</b>");
                if (m.Groups[1].Value.StartsWith("?"))
                {
                    // OneNote folds child paragraphs natively.
                    if (inner.Count > 0) head.Add(new XElement(One + "OEChildren", inner.ToArray()));
                    if (m.Groups[1].Value == "???") head.SetAttributeValue("collapsed", "1");
                    rows.Add(head);
                }
                else
                {
                    inner.Insert(0, head);
                    XElement before = rows.LastOrDefault();
                    if (before != null && before.Element(One + "T") != null && before.Element(One + "T").Value.Length > 0) rows.Add(Row(""));
                    rows.Add(Box(inner, kind[3], false));
                }
                rows.Add(Row(""));
                return true;
            }

            m = Tab.Match(lines[i]);
            if (m.Success)
            {
                // No tabs in OneNote: every tab is shown, one below the other.
                i++;
                List<XElement> inner = new List<XElement>();
                Blocks(Body(lines, ref i), inner, false);
                XElement head = Row("<span style='color:#771AAA'><b>" + TabMark + Inline(m.Groups[1].Value) + "</b></span>");
                if (inner.Count > 0) head.Add(new XElement(One + "OEChildren", inner.ToArray()));
                rows.Add(head);
                rows.Add(Row(""));
                return true;
            }

            if (i + 1 < lines.Count && Definition.IsMatch(lines[i + 1]) && lines[i].Trim().Length > 0 && !lines[i].StartsWith(" "))
            {
                XElement term = Row("<b>" + Inline(lines[i].Trim()) + "</b>");
                List<XElement> meanings = new List<XElement>();
                for (i++; i < lines.Count; )
                {
                    Match d = Definition.Match(lines[i]);
                    if (d.Success)
                    {
                        List<string> block = new List<string> { d.Groups[1].Value };
                        i++;
                        block.AddRange(Body(lines, ref i));
                        Blocks(block, meanings, false);
                    }
                    else if (lines[i].Trim().Length == 0 && i + 1 < lines.Count && Definition.IsMatch(lines[i + 1])) i++;
                    else break;
                }
                term.Add(new XElement(One + "OEChildren", meanings.ToArray()));
                rows.Add(term);
                rows.Add(Row(""));
                return true;
            }
            return false;
        }

        // --8<-- "file" includes a file. Only files inside the project are read: the result is shared.
        static void IncludeSnippets(List<string> lines, string baseDir, int depth)
        {
            for (int i = 0; i < lines.Count; i++)
            {
                Match m = Snippet.Match(lines[i]);
                if (!m.Success) continue;
                string project = baseDir;
                for (string dir = baseDir; !string.IsNullOrEmpty(dir); dir = Path.GetDirectoryName(dir))
                    if (File.Exists(Path.Combine(dir, "mkdocs.yml"))) { project = dir; break; }
                string found = null;
                for (string dir = baseDir; dir != null && found == null; dir = dir == project ? null : Path.GetDirectoryName(dir))
                {
                    string candidate = Path.GetFullPath(Path.Combine(dir, m.Groups[2].Value));
                    if (candidate.StartsWith(Path.GetFullPath(project) + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) && File.Exists(candidate))
                        found = candidate;
                }
                List<string> content = found == null || depth > 3
                    ? new List<string> { "[Không chèn được snippet: " + m.Groups[2].Value + "]" }
                    : File.ReadAllText(found).Replace("\r\n", "\n").Replace("\t", "    ").TrimEnd('\n').Split('\n').ToList();
                if (found != null && depth <= 3) IncludeSnippets(content, baseDir, depth + 1);
                lines.RemoveAt(i);
                lines.InsertRange(i, content.Select(l => m.Groups[1].Value + l));
                i += content.Count - 1;
            }
        }

        // [^id] becomes a superscript number; the texts are listed at the end of the page.
        static List<string> Footnotes(List<string> lines)
        {
            Dictionary<string, string> texts = new Dictionary<string, string>();
            bool code = false;
            for (int i = 0; i < lines.Count; i++)
            {
                if (Fence.IsMatch(lines[i])) code = !code;
                Match m = FootnoteDefinition.Match(lines[i]);
                if (code || !m.Success) continue;
                lines.RemoveAt(i);
                int next = i;
                List<string> more = Body(lines, ref next);
                lines.RemoveRange(i, next - i);
                texts[m.Groups[1].Value] = (m.Groups[2].Value + " " + string.Join(" ", more.Select(l => l.Trim()).ToArray())).Trim();
                i--;
            }
            if (texts.Count == 0) return new List<string>();

            List<string> order = new List<string>();
            code = false;
            for (int i = 0; i < lines.Count; i++)
            {
                if (Fence.IsMatch(lines[i])) code = !code;
                if (code) continue;
                lines[i] = Regex.Replace(lines[i], @"\[\^([^\]]+)\]", delegate(Match m)
                {
                    string id = m.Groups[1].Value;
                    if (!texts.ContainsKey(id)) return m.Value;
                    if (!order.Contains(id)) order.Add(id);
                    return "^[" + (order.IndexOf(id) + 1) + "]^";
                });
            }
            return order.Select((id, n) => (n + 1) + ". " + texts[id]).ToList();
        }

        // Width in pixels from "{ width=300 }" after an image; 0 keeps the file's size.
        static double Width(string attributes)
        {
            Match m = Regex.Match(attributes ?? "", @"width\s*=\s*""?(\d+)");
            return m.Success ? double.Parse(m.Groups[1].Value) * 0.75 : 0;
        }
    }
}
