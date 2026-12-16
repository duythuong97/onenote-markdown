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
    // The OneNote calls the publisher needs; XML in and out.
    public interface IOneNote
    {
        string Hierarchy(string startId);
        string PageContent(string pageId, bool withImages);
        string CreatePage(string sectionId);
        void Update(string pageXml);
        void Delete(string pageId, string objectId);
        void Navigate(string pageId, string objectId);
        // Opens a section group or a section under a parent, creating it when missing.
        string Open(string parentId, string name, bool section);
        void UpdateHierarchy(string xml);
        void DeletePage(string pageId);
        string Link(string pageId, string objectId);
    }

    public class NavItem
    {
        public int Level;
        public string Text;
        public string PageId;
        public string ObjectId;

        public override string ToString() { return new string(' ', (Level - 1) * 4) + Text; }
    }

    public class Publisher
    {
        const string SourceMeta = "onm-source";
        const string TitleMeta = "onm-title";
        const string SetMeta = "onm-doc";
        const string PathMeta = "onm-path";
        static readonly XNamespace One = Markdown.One;
        readonly IOneNote app;

        public Publisher(IOneNote app) { this.app = app; }

        XDocument Page(string pageId) { return XDocument.Parse(app.PageContent(pageId, false)); }

        // OneNote marks what is on screen in its hierarchy.
        string Viewed(string element)
        {
            foreach (XElement e in XDocument.Parse(app.Hierarchy("")).Descendants(One + element))
                if ((string)e.Attribute("isCurrentlyViewed") == "true") return (string)e.Attribute("ID");
            return null;
        }

        string CurrentPage()
        {
            string id = Viewed("Page");
            if (id == null) throw new InvalidOperationException("Hãy mở một trang trong OneNote.");
            return id;
        }

        public string PublishFile(string path)
        {
            string full = Path.GetFullPath(path);
            XDocument all = XDocument.Parse(app.Hierarchy(""));
            XElement section = ViewedIn(all, "Section");
            // The file keeps its page wherever it is in the notebook.
            XElement scope = section.Ancestors(One + "Notebook").FirstOrDefault() ?? section;
            DocSet set = SetOf(full, scope);
            Dictionary<string, string> sources = Sources(scope, set);
            string pageId;
            if (sources.TryGetValue(full, out pageId)) Write(full, pageId, set);
            else pageId = NewPage((string)section.Attribute("ID"), full, set);
            sources[full] = pageId;
            ResolveFileLinks(full, pageId, sources);
            return pageId;
        }

        // The folder becomes a section group, its subfolders sections, deeper folders subpages;
        // a mkdocs.yml decides order, titles and sections instead.
        // Returns one message per problem; the other files are still published.
        public List<string> PublishFolder(string folder, out int published)
        {
            XElement notebook = ViewedIn(XDocument.Parse(app.Hierarchy("")), "Section").Ancestors(One + "Notebook").FirstOrDefault();
            if (notebook == null) throw new InvalidOperationException("Hãy chọn một section nằm trong notebook (không phải Open Sections).");
            Plan plan = MkDocs.Read(folder);
            if (plan.Pages.Count == 0) throw new InvalidOperationException("Thư mục không có file .md nào.");

            string root = plan.Root;
            string groupId = app.Open((string)notebook.Attribute("ID"), plan.Group, false);
            DocSet set = new DocSet { Root = root, Group = plan.Group };
            Dictionary<string, string> sources = Sources(XDocument.Parse(app.Hierarchy(groupId)).Root, set);
            Dictionary<string, List<KeyValuePair<string, int>>> sections = new Dictionary<string, List<KeyValuePair<string, int>>>();
            Dictionary<string, string> written = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            List<string> errors = new List<string>(plan.Problems);

            foreach (PlannedPage planned in plan.Pages)
            {
                string file = planned.File;
                try
                {
                    string sectionId = app.Open(groupId, planned.Section + ".one", true);
                    string pageId;
                    if (sources.TryGetValue(file, out pageId)) Write(file, pageId, set, planned.Title);
                    else pageId = NewPage(sectionId, file, set, planned.Title);
                    sources[file] = pageId;
                    written[file] = pageId;
                    if (!sections.ContainsKey(sectionId)) sections[sectionId] = new List<KeyValuePair<string, int>>();
                    sections[sectionId].Add(new KeyValuePair<string, int>(pageId, planned.Level));
                }
                catch (Exception e) { errors.Add(file.Substring(root.Length + 1) + ": " + e.Message); }
            }
            published = written.Count;

            foreach (KeyValuePair<string, List<KeyValuePair<string, int>>> section in sections)
            {
                try { Arrange(section.Key, section.Value); }
                catch (Exception e) { errors.Add("Sắp xếp trang: " + e.Message); }
            }
            // Every page exists now, so links between files can point at them.
            foreach (KeyValuePair<string, string> page in written)
            {
                try
                {
                    foreach (string missing in ResolveFileLinks(page.Key, page.Value, sources))
                        errors.Add(page.Key.Substring(root.Length + 1) + ": không tìm thấy trang cho link " + missing);
                }
                catch (Exception e) { errors.Add(page.Key.Substring(root.Length + 1) + ": " + e.Message); }
            }
            return errors;
        }

        // A page that could not be filled is removed again, not left empty.
        string NewPage(string sectionId, string file, DocSet set, string title = null)
        {
            string pageId = app.CreatePage(sectionId);
            try { Write(file, pageId, set, title); }
            catch
            {
                try { app.DeletePage(pageId); }
                catch (Exception) { }
                throw;
            }
            return pageId;
        }

        // Published pages in file order with their levels; pages added by hand keep their place after them.
        void Arrange(string sectionId, List<KeyValuePair<string, int>> order)
        {
            XElement section = XDocument.Parse(app.Hierarchy(sectionId)).Root;
            Dictionary<string, XElement> pages = section.Elements(One + "Page").ToDictionary(e => (string)e.Attribute("ID"));
            XElement arranged = new XElement(One + "Section", new XAttribute(XNamespace.Xmlns + "one", One.NamespaceName),
                new XAttribute("ID", sectionId));
            foreach (KeyValuePair<string, int> entry in order)
            {
                XElement page;
                if (!pages.TryGetValue(entry.Key, out page)) continue;
                pages.Remove(entry.Key);
                XElement copy = new XElement(page);
                copy.SetAttributeValue("pageLevel", entry.Value);
                arranged.Add(copy);
            }
            foreach (XElement page in pages.Values) arranged.Add(new XElement(page));
            app.UpdateHierarchy(arranged.ToString(SaveOptions.DisableFormatting));
        }

        // Returns the links that had no published page; they become plain text.
        List<string> ResolveFileLinks(string source, string pageId, Dictionary<string, string> sources)
        {
            List<string> missing = new List<string>();
            XDocument page = Page(pageId);
            bool changed = false;
            foreach (XElement text in page.Descendants(One + "T"))
            {
                if (text.Value.IndexOf(Markdown.FileHost, StringComparison.Ordinal) < 0) continue;
                string html = Regex.Replace(text.Value, @"<a\s+href\s*=\s*([""'])" + Regex.Escape(Markdown.FileHost) + @"(.*?)\1[^>]*>(.*?)</a>", delegate(Match m)
                {
                    string target = Uri.UnescapeDataString(m.Groups[2].Value);
                    int hash = target.IndexOf('#');
                    string anchor = hash < 0 ? "" : target.Substring(hash + 1).ToLowerInvariant();
                    if (hash >= 0) target = target.Substring(0, hash);
                    string full = Path.GetFullPath(Markdown.Locate(Path.GetDirectoryName(source), target));
                    string targetId;
                    if (!sources.TryGetValue(full, out targetId)) { missing.Add(target); return m.Groups[3].Value; }
                    string objectId = "";
                    if (anchor.Length > 0)
                        foreach (KeyValuePair<string, string> heading in Anchors(Page(targetId)))
                            if (heading.Value == anchor) objectId = heading.Key;
                    return "<a href=\"" + Markdown.Escape(app.Link(targetId, objectId)) + "\">" + m.Groups[3].Value + "</a>";
                }, RegexOptions.Singleline);
                text.ReplaceNodes(new XCData(html));
                changed = true;
            }
            if (changed) app.Update(page.ToString(SaveOptions.DisableFormatting));
            return missing;
        }

        // Heading object id -> anchor slug.
        static List<KeyValuePair<string, string>> Anchors(XDocument page)
        {
            Dictionary<string, int> slugs = new Dictionary<string, int>();
            List<KeyValuePair<string, string>> anchors = new List<KeyValuePair<string, string>>();
            foreach (XElement oe in Headings(page, true))
            {
                XElement text = oe.Element(One + "T");
                string plain = text == null ? "" : WebUtility.HtmlDecode(Regex.Replace(text.Value, "<[^>]+>", "")).Trim();
                anchors.Add(new KeyValuePair<string, string>((string)oe.Attribute("objectID"), Markdown.UniqueSlug(slugs, plain)));
            }
            return anchors;
        }

        public string UpdateCurrent()
        {
            string pageId = CurrentPage();
            string source = SourceOf(Page(pageId).Root);
            if (source == null) throw new InvalidOperationException("Trang này không được tạo từ file Markdown.");
            if (!File.Exists(source))
                throw new InvalidOperationException("File nguồn không có trên máy này: " + source + "\nDùng Publish và chọn file đó trong bộ tài liệu của bạn.");
            XElement notebook = NotebookOf(pageId);
            DocSet set = SetOf(source, notebook);
            Write(source, pageId, set);
            ResolveFileLinks(source, pageId, Sources(notebook, set));
            return pageId;
        }

        // The notebook holding a page, or its section when it is in no notebook.
        XElement NotebookOf(string pageId)
        {
            XElement page = XDocument.Parse(app.Hierarchy("")).Descendants(One + "Page").First(e => (string)e.Attribute("ID") == pageId);
            return page.Ancestors(One + "Notebook").FirstOrDefault() ?? page.Parent;
        }

        public string CurrentPageTitle()
        {
            XElement title = Page(CurrentPage()).Root.Element(One + "Title");
            string html = title == null ? "" : title.Value;
            string text = WebUtility.HtmlDecode(Regex.Replace(html, "<[^>]+>", "")).Trim();
            return text.Length > 0 ? text : "page";
        }

        public void ExportCurrent(string markdownFile)
        {
            string pageId = CurrentPage();
            XDocument page = XDocument.Parse(app.PageContent(pageId, true));
            RestoreLinks(pageId, page);
            Exporter.Save(page, markdownFile);
        }

        static string ObjectKey(string link)
        {
            Match m = Regex.Match(link, @"object-id=\{[^}]+\}&\w+");
            return m.Success ? m.Value : null;
        }

        // Links to headings go back to #anchors, links to other published pages to relative paths.
        void RestoreLinks(string pageId, XDocument page)
        {
            List<XElement> texts = page.Descendants(One + "T").Where(t => t.Value.Contains("onenote:")).ToList();
            if (texts.Count == 0) return;
            XElement current = page.Root;
            string source = SourceOf(current);
            // Keys read from links: OneNote rewrites hrefs, the ids in them stay.
            Dictionary<string, string> anchors = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (KeyValuePair<string, string> heading in Anchors(page))
            {
                string key = ObjectKey(app.Link(pageId, heading.Key));
                if (key != null) anchors[key] = "#" + heading.Value;
            }
            Dictionary<string, XElement> others = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);
            if (source != null)
                foreach (XElement other in Published(NotebookOf(pageId)))
                {
                    if ((string)other.Attribute("ID") == pageId) continue;
                    string key = PageKey(app.Link((string)other.Attribute("ID"), ""));
                    if (key != null) others[key] = other;
                }

            foreach (XElement t in texts)
                t.ReplaceNodes(new XCData(Regex.Replace(t.Value, @"href\s*=\s*([""'])(onenote:.*?)\1", delegate(Match m)
                {
                    string link = WebUtility.HtmlDecode(m.Groups[2].Value);
                    string objectKey = ObjectKey(link), pageKey = PageKey(link), target;
                    if (objectKey != null && anchors.TryGetValue(objectKey, out target)) return "href=\"" + target + "\"";
                    XElement other;
                    if (pageKey == null || !others.TryGetValue(pageKey, out other)) return m.Value;
                    target = RelativeLink(current, other);
                    string otherId = (string)other.Attribute("ID");
                    if (objectKey != null)
                        foreach (KeyValuePair<string, string> heading in Anchors(Page(otherId)))
                            if (ObjectKey(app.Link(otherId, heading.Key)) == objectKey) target += "#" + heading.Value;
                    return "href=\"" + target + "\"";
                }, RegexOptions.Singleline)));
        }

        static string PageKey(string link)
        {
            Match m = Regex.Match(link, @"page-id=\{[^}]+\}");
            return m.Success ? m.Value : null;
        }

        static XElement ViewedIn(XDocument all, string element)
        {
            XElement found = all.Descendants(One + element).FirstOrDefault(e => (string)e.Attribute("isCurrentlyViewed") == "true");
            if (found == null) throw new InvalidOperationException("Hãy chọn một section trong OneNote.");
            return found;
        }

        static IEnumerable<XElement> Published(XElement scope)
        {
            return scope.DescendantsAndSelf(One + "Page").Where(page => SourceOf(page) != null
                && !page.AncestorsAndSelf().Any(e => (string)e.Attribute("isInRecycleBin") == "true"));
        }

        // Local file -> page. Pages of the set are found by relative path, whoever published them;
        // other pages by the full path they were published from.
        static Dictionary<string, string> Sources(XElement scope, DocSet set)
        {
            Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, string> byPath = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (XElement page in Published(scope))
            {
                string id = (string)page.Attribute("ID"), relative = Meta(page, PathMeta);
                if (set != null && relative != null && string.Equals(Meta(page, SetMeta), set.Group, StringComparison.OrdinalIgnoreCase))
                    byPath[set.Local(relative)] = id;
                else map[SourceOf(page)] = id;
            }
            foreach (KeyValuePair<string, string> entry in byPath) map[entry.Key] = entry.Value;
            return map;
        }

        // The set a single file belongs to: its mkdocs project, or a published set with the folder's name.
        static DocSet SetOf(string file, XElement scope)
        {
            List<XElement> pages = Published(scope).Where(p => Meta(p, PathMeta) != null).ToList();
            DocSet nearest = null;
            for (string dir = Path.GetDirectoryName(file); !string.IsNullOrEmpty(dir); dir = Path.GetDirectoryName(dir))
            {
                DocSet project = MkDocs.ProjectAt(dir);
                if (project != null) return project;
                DocSet set = new DocSet { Root = dir, Group = MkDocs.Name(Path.GetFileName(dir)) };
                List<XElement> same = pages.Where(p => string.Equals(Meta(p, SetMeta), set.Group, StringComparison.OrdinalIgnoreCase)).ToList();
                if (same.Any(p => string.Equals(Meta(p, PathMeta), set.Relative(file), StringComparison.OrdinalIgnoreCase))) return set;
                if (nearest == null && same.Count > 0) nearest = set;
            }
            return nearest;
        }

        static string RelativeLink(XElement from, XElement to)
        {
            string here = Meta(from, PathMeta), there = Meta(to, PathMeta);
            bool sameSet = here != null && there != null && Meta(from, SetMeta) == Meta(to, SetMeta);
            Uri source = sameSet ? InSet(here) : new Uri(SourceOf(from));
            Uri target = sameSet ? InSet(there) : new Uri(SourceOf(to));
            return Uri.UnescapeDataString(source.MakeRelativeUri(target).ToString()).Replace(" ", "%20");
        }

        static Uri InSet(string relative)
        {
            return new Uri("file:///set/" + string.Join("/", relative.Split('/').Select(Uri.EscapeDataString).ToArray()));
        }

        // Page metadata is listed both in the hierarchy and in the page content.
        static string SourceOf(XElement page) { return Meta(page, SourceMeta); }

        static string Meta(XElement page, string name)
        {
            foreach (XElement meta in page.Elements(One + "Meta"))
                if ((string)meta.Attribute("name") == name) return (string)meta.Attribute("content");
            return null;
        }

        // Replaces the content of a page with the file.
        void Write(string full, string pageId, DocSet set, string title = null)
        {
            RenderResult doc = Markdown.Render(File.ReadAllText(full, Encoding.UTF8), Path.GetDirectoryName(full),
                Path.GetFileNameWithoutExtension(full));

            XElement current = Page(pageId).Root;
            // A title given by mkdocs.yml stays when the page is updated on its own.
            title = title ?? Meta(current, TitleMeta);
            if (title != null) doc.Title = title;
            string relative = set == null ? null : set.Relative(full);
            string setName = relative == null ? null : set.Group;
            if (relative == null && SourceOf(current) == full)
            {
                relative = Meta(current, PathMeta);
                setName = Meta(current, SetMeta);
            }

            List<string> old = new List<string>();
            foreach (XElement outline in current.Elements(One + "Outline"))
                old.Add((string)outline.Attribute("objectID"));

            // Write the new content before removing the old, so a failure never leaves the page empty.
            XDocument built = Build(pageId, full, doc);
            if (title != null)
                built.Root.Element(One + "Title").AddBeforeSelf(new XElement(One + "Meta", new XAttribute("name", TitleMeta), new XAttribute("content", title)));
            if (relative != null)
                built.Root.Element(One + "Title").AddBeforeSelf(
                    new XElement(One + "Meta", new XAttribute("name", SetMeta), new XAttribute("content", setName)),
                    new XElement(One + "Meta", new XAttribute("name", PathMeta), new XAttribute("content", relative)));
            app.Update(built.ToString(SaveOptions.DisableFormatting));
            foreach (string objectId in old) app.Delete(pageId, objectId);
            if (doc.Headings.Count > 0) LinkHeadings(pageId, doc);
        }

        static XElement Style(int index, string name, string size, string color)
        {
            XElement style = new XElement(One + "QuickStyleDef", new XAttribute("index", index), new XAttribute("name", name),
                new XAttribute("font", name.StartsWith("h") ? "Segoe UI Semibold" : "Segoe UI"), new XAttribute("fontSize", size));
            if (color != null) style.SetAttributeValue("fontColor", color);
            return style;
        }

        static XDocument Build(string pageId, string source, RenderResult doc)
        {
            XElement page = new XElement(One + "Page", new XAttribute(XNamespace.Xmlns + "one", One.NamespaceName),
                new XAttribute("ID", pageId), new XAttribute("lang", "vi"), Style(0, "PageTitle", "20.0", null));
            string[] sizes = { "18.0", "15.0", "12.5", "11.0", "10.5", "10.5" };
            for (int level = 1; level <= 6; level++) page.Add(Style(level, "h" + level, sizes[level - 1], "#1F4E79"));
            page.Add(Style(7, "p", "10.5", null));
            page.Add(new XElement(One + "Meta", new XAttribute("name", SourceMeta), new XAttribute("content", source)));
            XElement title = Markdown.Row(Markdown.Escape(doc.Title));
            title.SetAttributeValue("quickStyleIndex", 0);
            page.Add(new XElement(One + "Title", title));

            XElement rows = new XElement(One + "OEChildren");
            if (doc.Headings.Count > 1)
            {
                List<XElement> toc = new List<XElement>();
                foreach (Heading h in doc.Headings) toc.Add(Markdown.Row(TocText(h, null)));
                XElement box = Markdown.Box(toc, "#EEF4FB", false);
                box.AddAnnotation("toc");
                rows.Add(Markdown.Row("<b>Mục lục</b>"), box, Markdown.Row(""));
            }
            foreach (XElement row in doc.Rows) rows.Add(row);
            if (!rows.HasElements) rows.Add(Markdown.Row(""));
            foreach (XElement oe in rows.Descendants(One + "OE"))
                if (oe.Attribute("quickStyleIndex") == null && oe.Element(One + "T") != null) oe.SetAttributeValue("quickStyleIndex", 7);

            page.Add(new XElement(One + "Outline",
                new XElement(One + "Position", new XAttribute("x", "36.0"), new XAttribute("y", "86.0")),
                new XElement(One + "Size", new XAttribute("width", Markdown.PageWidth + 30), new XAttribute("height", 20),
                    new XAttribute("isSetByUser", "true")),
                rows));
            return new XDocument(page);
        }

        static string TocText(Heading h, string link)
        {
            string indent = "";
            for (int i = 1; i < h.Level; i++) indent += "&nbsp;&nbsp;&nbsp;&nbsp;";
            string text = Markdown.Escape(h.Text);
            return indent + (link == null ? text : "<a href=\"" + Markdown.Escape(link) + "\">" + text + "</a>");
        }

        // Object ids exist only after the first write, so links are added in a second pass.
        void LinkHeadings(string pageId, RenderResult doc)
        {
            XDocument page = Page(pageId);
            List<XElement> targets = Headings(page, true);
            if (targets.Count != doc.Headings.Count) return;

            Dictionary<string, string> links = new Dictionary<string, string>();
            List<string> ordered = new List<string>();
            for (int i = 0; i < targets.Count; i++)
            {
                string link = app.Link(pageId, (string)targets[i].Attribute("objectID"));
                ordered.Add(link);
                links[doc.Headings[i].Slug] = link;
            }

            if (doc.Headings.Count > 1)
                foreach (XElement table in page.Descendants(One + "Table"))
                {
                    List<XElement> entries = new List<XElement>(table.Element(One + "Row").Element(One + "Cell")
                        .Element(One + "OEChildren").Elements(One + "OE"));
                    if (entries.Count == ordered.Count)
                        for (int i = 0; i < entries.Count; i++)
                            entries[i].Element(One + "T").ReplaceNodes(new XCData(TocText(doc.Headings[i], ordered[i])));
                    break;
                }

            foreach (XElement text in page.Descendants(One + "T"))
            {
                if (text.Value.IndexOf(Markdown.AnchorHost, StringComparison.Ordinal) < 0) continue;
                string html = Regex.Replace(text.Value, Regex.Escape(Markdown.AnchorHost) + @"([^""'<>\s]*)", delegate(Match m)
                {
                    string link;
                    return links.TryGetValue(Uri.UnescapeDataString(m.Groups[1].Value), out link) ? Markdown.Escape(link) : m.Value;
                });
                text.ReplaceNodes(new XCData(html));
            }
            app.Update(page.ToString(SaveOptions.DisableFormatting));
        }

        static List<XElement> Headings(XDocument page, bool topLevelOnly)
        {
            Dictionary<string, int> levels = new Dictionary<string, int>();
            foreach (XElement def in page.Root.Elements(One + "QuickStyleDef"))
            {
                Match m = Regex.Match((string)def.Attribute("name") ?? "", "^h([1-6])$");
                if (m.Success) levels[(string)def.Attribute("index")] = int.Parse(m.Groups[1].Value);
            }
            List<XElement> found = new List<XElement>();
            foreach (XElement oe in page.Descendants(One + "OE"))
            {
                string index = (string)oe.Attribute("quickStyleIndex");
                if (index == null || !levels.ContainsKey(index)) continue;
                if (topLevelOnly && oe.Parent.Parent.Name != One + "Outline") continue;
                oe.AddAnnotation((object)levels[index]);
                found.Add(oe);
            }
            return found;
        }

        // Headings of the page on screen, whether it came from Markdown or not.
        public List<NavItem> Navigation()
        {
            string pageId = CurrentPage();
            List<NavItem> items = new List<NavItem>();
            foreach (XElement oe in Headings(Page(pageId), false))
            {
                StringBuilder text = new StringBuilder();
                foreach (XElement t in oe.Elements(One + "T")) text.Append(t.Value);
                string plain = WebUtility.HtmlDecode(Regex.Replace(text.ToString(), "<[^>]+>", "")).Replace(' ', ' ').Trim();
                if (plain.Length > 0)
                    items.Add(new NavItem { Level = (int)oe.Annotation<object>(), Text = plain, PageId = pageId, ObjectId = (string)oe.Attribute("objectID") });
            }
            return items;
        }

        public void GoTo(NavItem item) { app.Navigate(item.PageId, item.ObjectId); }
    }
}
