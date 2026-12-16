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

    // A notebook or a section that files can be imported into.
    public class Place
    {
        public string Id;
        public string Name;
        public bool Current;       // on screen in OneNote
        public bool IsNotebook = true;
        public List<Place> Sections = new List<Place>();

        public override string ToString() { return Name; }
    }

    public class Publisher
    {
        const string SourceMeta = "onm-source";
        const string TitleMeta = "onm-title";
        const string SetMeta = "onm-doc";
        const string PathMeta = "onm-path";
        // Only on the subpages of a file: the anchor and the level of the heading each one starts with.
        const string PartMeta = "onm-part";
        const string HeadingMeta = "onm-heading";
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

        // Open notebooks with their sections, then the sections opened on their own.
        public List<Place> Places()
        {
            XElement root = XDocument.Parse(app.Hierarchy("")).Root;
            List<Place> places = new List<Place>();
            foreach (XElement notebook in root.Elements(One + "Notebook"))
                places.Add(PlaceOf(notebook, (string)notebook.Attribute("nickname") ?? (string)notebook.Attribute("name"), true));
            foreach (XElement open in root.Elements(One + "OpenSections"))
            {
                Place loose = PlaceOf(open, "Open Sections", false);
                if (loose.Sections.Count > 0) places.Add(loose);
            }
            return places;
        }

        static Place PlaceOf(XElement element, string name, bool notebook)
        {
            Place place = new Place { Id = (string)element.Attribute("ID"), Name = name, IsNotebook = notebook };
            foreach (XElement section in element.Descendants(One + "Section"))
            {
                // Deleted, password-locked and read-only sections cannot take pages.
                if (section.AncestorsAndSelf().Any(e => IsSet(e, "isRecycleBin") || IsSet(e, "isInRecycleBin"))
                    || IsSet(section, "locked") || IsSet(section, "readOnly")) continue;
                string path = string.Join(" / ", section.AncestorsAndSelf().TakeWhile(e => e != element).Reverse()
                    .Select(e => (string)e.Attribute("name")).ToArray());
                place.Sections.Add(new Place { Id = (string)section.Attribute("ID"), Name = path, Current = IsSet(section, "isCurrentlyViewed") });
            }
            place.Current = IsSet(element, "isCurrentlyViewed") || place.Sections.Any(s => s.Current);
            return place;
        }

        static bool IsSet(XElement element, string attribute) { return (string)element.Attribute(attribute) == "true"; }

        // "Notebook / Section" of a page, to tell where it ended up.
        public string Location(string pageId)
        {
            XElement page = PageNode(XDocument.Parse(app.Hierarchy("")).Root, pageId);
            return string.Join(" / ", page.Ancestors().Where(e => e.Attribute("name") != null).Reverse()
                .Select(e => (string)e.Attribute("nickname") ?? (string)e.Attribute("name")).ToArray());
        }

        // Without a section id the file goes to the section on screen.
        public string PublishFile(string path, string sectionId = null)
        {
            string full = Path.GetFullPath(path);
            XDocument all = XDocument.Parse(app.Hierarchy(""));
            XElement section = sectionId == null ? ViewedIn(all, "Section")
                : all.Descendants(One + "Section").First(e => (string)e.Attribute("ID") == sectionId);
            // The file keeps its page wherever it is in the notebook.
            XElement scope = section.Ancestors(One + "Notebook").FirstOrDefault() ?? section;
            DocSet set = SetOf(full, scope);
            Dictionary<string, string> sources = Sources(scope, set);
            string pageId;
            if (sources.TryGetValue(full, out pageId)) Write(full, pageId, set);
            else
            {
                List<KeyValuePair<string, int>> pages;
                pageId = NewPage((string)section.Attribute("ID"), full, set, null, out pages);
            }
            sources[full] = pageId;
            ResolveFileLinks(full, pageId, sources);
            return pageId;
        }

        // Each folder becomes a section (in a section group when there are subfolders), each file a page,
        // each H1 / H2 a subpage; a mkdocs.yml decides order and titles.
        // Returns one message per problem; the other files are still published.
        // Without a notebook id the folder goes to the notebook on screen.
        public List<string> PublishFolder(string folder, out int published, string notebookId = null)
        {
            XDocument all = XDocument.Parse(app.Hierarchy(""));
            XElement notebook = notebookId == null
                ? ViewedIn(all, "Section").Ancestors(One + "Notebook").FirstOrDefault()
                : all.Descendants(One + "Notebook").First(e => (string)e.Attribute("ID") == notebookId);
            if (notebook == null) throw new InvalidOperationException("Hãy chọn một section nằm trong notebook (không phải Open Sections).");
            Plan plan = MkDocs.Read(folder);
            if (plan.Pages.Count == 0) throw new InvalidOperationException("Thư mục không có file .md nào.");

            string root = plan.Root;
            string parentId = (string)notebook.Attribute("ID");
            if (plan.Nested) parentId = app.Open(parentId, plan.Group, false);
            DocSet set = new DocSet { Root = root, Group = plan.Group };
            Dictionary<string, string> sources = Sources(notebook, set);
            Dictionary<string, List<KeyValuePair<string, int>>> sections = new Dictionary<string, List<KeyValuePair<string, int>>>();
            Dictionary<string, string> written = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            List<string> errors = new List<string>(plan.Problems);

            foreach (PlannedPage planned in plan.Pages)
            {
                string file = planned.File;
                try
                {
                    string pageId, sectionId = null;
                    List<KeyValuePair<string, int>> pages;
                    if (sources.TryGetValue(file, out pageId)) pages = Write(file, pageId, set, planned.Title);
                    else
                    {
                        sectionId = app.Open(parentId, planned.Section + ".one", true);
                        pageId = NewPage(sectionId, file, set, planned.Title, out pages);
                    }
                    sources[file] = pageId;
                    written[file] = pageId;
                    // A page that was moved by hand is ordered where it is now.
                    sectionId = sectionId ?? (string)PageNode(NotebookOf(pageId), pageId).Parent.Attribute("ID");
                    if (!sections.ContainsKey(sectionId)) sections[sectionId] = new List<KeyValuePair<string, int>>();
                    sections[sectionId].AddRange(pages);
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
        string NewPage(string sectionId, string file, DocSet set, string title, out List<KeyValuePair<string, int>> pages)
        {
            string pageId = app.CreatePage(sectionId);
            try { pages = Write(file, pageId, set, title); }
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
            List<XElement> arranged = new List<XElement>();
            foreach (KeyValuePair<string, int> entry in order)
            {
                XElement page;
                if (!pages.TryGetValue(entry.Key, out page)) continue;
                pages.Remove(entry.Key);
                arranged.Add(Leveled(page, entry.Value));
            }
            arranged.AddRange(pages.Values.Select(p => new XElement(p)));
            Reorder(sectionId, arranged);
        }

        // The pages of one file stay together, where its own page already is.
        void Place(string sectionId, List<KeyValuePair<string, int>> block)
        {
            XElement section = XDocument.Parse(app.Hierarchy(sectionId)).Root;
            Dictionary<string, XElement> pages = section.Elements(One + "Page").ToDictionary(e => (string)e.Attribute("ID"));
            HashSet<string> moving = new HashSet<string>(block.Select(b => b.Key));
            List<XElement> arranged = new List<XElement>();
            foreach (XElement page in section.Elements(One + "Page"))
            {
                string id = (string)page.Attribute("ID");
                if (id == block[0].Key)
                {
                    foreach (KeyValuePair<string, int> entry in block)
                        if (pages.ContainsKey(entry.Key)) arranged.Add(Leveled(pages[entry.Key], entry.Value));
                }
                else if (!moving.Contains(id)) arranged.Add(new XElement(page));
            }
            Reorder(sectionId, arranged);
        }

        static XElement Leveled(XElement page, int level)
        {
            XElement copy = new XElement(page);
            copy.SetAttributeValue("pageLevel", level);
            return copy;
        }

        void Reorder(string sectionId, List<XElement> pages)
        {
            app.UpdateHierarchy(new XElement(One + "Section", new XAttribute(XNamespace.Xmlns + "one", One.NamespaceName),
                new XAttribute("ID", sectionId), pages).ToString(SaveOptions.DisableFormatting));
        }

        // Returns the links that had no published page; they become plain text.
        List<string> ResolveFileLinks(string source, string mainId, Dictionary<string, string> sources)
        {
            List<string> missing = new List<string>();
            foreach (string pageId in FilePages(mainId))
            {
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
                        {
                            Anchor found = Anchors(FilePages(targetId)).FirstOrDefault(a => a.Slug == anchor);
                            if (found != null) { targetId = found.PageId; objectId = found.ObjectId; }
                        }
                        return "<a href=\"" + Markdown.Escape(app.Link(targetId, objectId)) + "\">" + m.Groups[3].Value + "</a>";
                    }, RegexOptions.Singleline);
                    text.ReplaceNodes(new XCData(html));
                    changed = true;
                }
                if (changed) app.Update(page.ToString(SaveOptions.DisableFormatting));
            }
            return missing;
        }

        class Anchor
        {
            public string PageId;
            public string ObjectId;
            public string Slug;
        }

        // The anchors of one file, numbered across its pages the way they are in the file.
        List<Anchor> Anchors(List<string> filePages)
        {
            Dictionary<string, int> slugs = new Dictionary<string, int>();
            List<Anchor> anchors = new List<Anchor>();
            foreach (string pageId in filePages)
            {
                XDocument page = Page(pageId);
                // A subpage's title is a heading of the file.
                if (Meta(page.Root, PartMeta) != null)
                    anchors.Add(new Anchor { PageId = pageId, ObjectId = "", Slug = Markdown.UniqueSlug(slugs, Plain(page.Root.Element(One + "Title"))) });
                foreach (XElement oe in Headings(page))
                    anchors.Add(new Anchor { PageId = pageId, ObjectId = (string)oe.Attribute("objectID"), Slug = Markdown.UniqueSlug(slugs, Plain(oe.Element(One + "T"))) });
            }
            return anchors;
        }

        static string Plain(XElement element)
        {
            return element == null ? "" : WebUtility.HtmlDecode(Regex.Replace(element.Value, "<[^>]+>", "")).Trim();
        }

        // What makes pages belong to the same file: the set and relative path, otherwise the source path.
        static string Key(string set, string relative, string source)
        {
            string key = relative != null ? set + "|" + relative : source;
            return key == null ? null : key.ToLowerInvariant();
        }

        static string Key(XElement page) { return Key(Meta(page, SetMeta), Meta(page, PathMeta), SourceOf(page)); }

        static XElement PageNode(XElement scope, string pageId)
        {
            return scope.DescendantsAndSelf(One + "Page").First(e => (string)e.Attribute("ID") == pageId);
        }

        // A file's own page followed by its subpages.
        List<string> FilePages(string mainId)
        {
            XElement notebook = NotebookOf(mainId);
            string key = Key(PageNode(notebook, mainId));
            List<string> pages = new List<string> { mainId };
            if (key != null)
                pages.AddRange(Published(notebook).Where(p => Meta(p, PartMeta) != null && Key(p) == key).Select(p => (string)p.Attribute("ID")));
            return pages;
        }

        // The file's own page, for a page that may be one of its subpages; null when that page is gone.
        string MainPage(string pageId)
        {
            XElement notebook = NotebookOf(pageId);
            XElement page = PageNode(notebook, pageId);
            if (Meta(page, PartMeta) == null) return pageId;
            XElement main = Published(notebook).FirstOrDefault(p => Meta(p, PartMeta) == null && Key(p) == Key(page));
            return main == null ? null : (string)main.Attribute("ID");
        }

        public string UpdateCurrent()
        {
            string pageId = CurrentPage();
            string source = SourceOf(Page(pageId).Root);
            if (source == null) throw new InvalidOperationException("Trang này không được tạo từ file Markdown.");
            if (!File.Exists(source))
                throw new InvalidOperationException("File nguồn không có trên máy này: " + source + "\nDùng Import file và chọn file đó trong thư mục tài liệu của bạn.");
            string mainId = MainPage(pageId);
            if (mainId == null) throw new InvalidOperationException("Không thấy trang chính của file này. Dùng Import file và chọn lại file đó.");
            XElement notebook = NotebookOf(mainId);
            DocSet set = SetOf(source, notebook);
            Write(source, mainId, set);
            ResolveFileLinks(source, mainId, Sources(NotebookOf(mainId), set));
            return mainId;
        }

        // The notebook holding a page, or its section when it is in no notebook.
        XElement NotebookOf(string pageId)
        {
            XElement page = PageNode(XDocument.Parse(app.Hierarchy("")).Root, pageId);
            return page.Ancestors(One + "Notebook").FirstOrDefault() ?? page.Parent;
        }

        public string CurrentPageTitle()
        {
            string pageId = CurrentPage();
            string text = Plain(Page(MainPage(pageId) ?? pageId).Root.Element(One + "Title"));
            return text.Length > 0 ? text : "page";
        }

        // The whole file, whichever of its pages is on screen.
        public void ExportCurrent(string markdownFile)
        {
            string pageId = CurrentPage();
            string mainId = MainPage(pageId);
            List<string> ids = mainId == null ? new List<string> { pageId } : FilePages(mainId);
            List<XDocument> pages = ids.Select(id => XDocument.Parse(app.PageContent(id, true))).ToList();
            RestoreLinks(ids, pages);
            Exporter.Save(pages, markdownFile);
        }

        static string ObjectKey(string link)
        {
            Match m = Regex.Match(link, @"object-id=\{[^}]+\}&\w+");
            return m.Success ? m.Value : null;
        }

        // Keys read from links: OneNote rewrites hrefs, the ids in them stay.
        Dictionary<string, string> AnchorsByLink(List<string> filePages)
        {
            Dictionary<string, string> found = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (Anchor anchor in Anchors(filePages))
            {
                string link = app.Link(anchor.PageId, anchor.ObjectId);
                found[PageKey(link) + ObjectKey(link)] = anchor.Slug;
            }
            return found;
        }

        // Links to headings go back to #anchors, links to other published files to relative paths.
        void RestoreLinks(List<string> ids, List<XDocument> pages)
        {
            List<XElement> texts = pages.SelectMany(p => p.Descendants(One + "T")).Where(t => t.Value.Contains("onenote:")).ToList();
            if (texts.Count == 0) return;
            XElement current = pages[0].Root;
            Dictionary<string, string> own = AnchorsByLink(ids);
            Dictionary<string, XElement> others = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);
            if (SourceOf(current) != null)
            {
                List<XElement> published = Published(NotebookOf(ids[0])).ToList();
                Dictionary<string, XElement> mains = new Dictionary<string, XElement>();
                foreach (XElement main in published.Where(p => Meta(p, PartMeta) == null)) mains[Key(main)] = main;
                foreach (XElement other in published)
                {
                    XElement main;
                    if (ids.Contains((string)other.Attribute("ID")) || !mains.TryGetValue(Key(other), out main)) continue;
                    string key = PageKey(app.Link((string)other.Attribute("ID"), ""));
                    if (key != null) others[key] = main;
                }
            }

            foreach (XElement t in texts)
                t.ReplaceNodes(new XCData(Regex.Replace(t.Value, @"href\s*=\s*([""'])(onenote:.*?)\1", delegate(Match m)
                {
                    string link = WebUtility.HtmlDecode(m.Groups[2].Value);
                    string objectKey = ObjectKey(link), pageKey = PageKey(link), slug;
                    if (pageKey != null && own.TryGetValue(pageKey + objectKey, out slug)) return "href=\"#" + slug + "\"";
                    XElement other;
                    if (pageKey == null || !others.TryGetValue(pageKey, out other)) return m.Value;
                    string target = RelativeLink(current, other);
                    if (AnchorsByLink(FilePages((string)other.Attribute("ID"))).TryGetValue(pageKey + objectKey, out slug)) target += "#" + slug;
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
            foreach (XElement page in Published(scope).Where(p => Meta(p, PartMeta) == null))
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

        // Replaces the file's page and its subpages with the file.
        // Returns the pages in file order with their levels.
        List<KeyValuePair<string, int>> Write(string full, string mainId, DocSet set, string title = null)
        {
            RenderResult doc = Markdown.Render(File.ReadAllText(full, Encoding.UTF8), Path.GetDirectoryName(full),
                Path.GetFileNameWithoutExtension(full));

            XElement current = Page(mainId).Root;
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
            List<XElement> shared = new List<XElement>();
            if (relative != null)
            {
                shared.Add(new XElement(One + "Meta", new XAttribute("name", SetMeta), new XAttribute("content", setName)));
                shared.Add(new XElement(One + "Meta", new XAttribute("name", PathMeta), new XAttribute("content", relative)));
            }

            XElement notebook = NotebookOf(mainId);
            string sectionId = (string)PageNode(notebook, mainId).Parent.Attribute("ID");
            string before = Key(current), after = Key(setName, relative, full);
            // Subpages written last time, found again by their heading.
            List<XElement> earlier = Published(notebook).Where(p => Meta(p, PartMeta) != null && (Key(p) == before || Key(p) == after)).ToList();
            Dictionary<string, string> bySlug = new Dictionary<string, string>();
            foreach (XElement page in earlier) bySlug[Meta(page, PartMeta)] = (string)page.Attribute("ID");

            List<Part> parts = Markdown.Split(doc);
            List<XElement> metas = new List<XElement>(shared);
            if (title != null) metas.Add(new XElement(One + "Meta", new XAttribute("name", TitleMeta), new XAttribute("content", title)));
            WritePage(mainId, full, parts[0], metas);
            List<KeyValuePair<string, int>> pages = new List<KeyValuePair<string, int>> { new KeyValuePair<string, int>(mainId, 1) };

            foreach (Part part in parts.Skip(1))
            {
                metas = new List<XElement>(shared);
                metas.Add(new XElement(One + "Meta", new XAttribute("name", PartMeta), new XAttribute("content", part.Slug)));
                metas.Add(new XElement(One + "Meta", new XAttribute("name", HeadingMeta), new XAttribute("content", part.HeadingLevel)));
                string pageId;
                bool isNew = !bySlug.TryGetValue(part.Slug, out pageId);
                if (isNew) pageId = app.CreatePage(sectionId);
                try { WritePage(pageId, full, part, metas); }
                catch
                {
                    if (isNew)
                        try { app.DeletePage(pageId); }
                        catch (Exception) { }
                    throw;
                }
                pages.Add(new KeyValuePair<string, int>(pageId, part.PageLevel));
            }

            // Headings that are gone from the file lose their subpage (OneNote keeps it in its recycle bin).
            HashSet<string> slugs = new HashSet<string>(parts.Skip(1).Select(p => p.Slug));
            foreach (XElement page in earlier)
                if (!slugs.Contains(Meta(page, PartMeta))) app.DeletePage((string)page.Attribute("ID"));

            Place(sectionId, pages);
            LinkAnchors(pages.Select(p => p.Key).ToList());
            return pages;
        }

        void WritePage(string pageId, string source, Part part, List<XElement> metas)
        {
            List<string> old = new List<string>();
            foreach (XElement outline in Page(pageId).Root.Elements(One + "Outline"))
                old.Add((string)outline.Attribute("objectID"));

            // Write the new content before removing the old, so a failure never leaves the page empty.
            XDocument built = Build(pageId, source, part);
            built.Root.Element(One + "Title").AddBeforeSelf(metas.ToArray());
            app.Update(built.ToString(SaveOptions.DisableFormatting));
            foreach (string objectId in old) app.Delete(pageId, objectId);
        }

        static XElement Style(int index, string name, string size, string color)
        {
            XElement style = new XElement(One + "QuickStyleDef", new XAttribute("index", index), new XAttribute("name", name),
                new XAttribute("font", name.StartsWith("h") ? "Segoe UI Semibold" : "Segoe UI"), new XAttribute("fontSize", size));
            if (color != null) style.SetAttributeValue("fontColor", color);
            return style;
        }

        static XDocument Build(string pageId, string source, Part part)
        {
            XElement page = new XElement(One + "Page", new XAttribute(XNamespace.Xmlns + "one", One.NamespaceName),
                new XAttribute("ID", pageId), new XAttribute("lang", "vi"), Style(0, "PageTitle", "20.0", null));
            string[] sizes = { "18.0", "15.0", "12.5", "11.0", "10.5", "10.5" };
            for (int level = 1; level <= 6; level++) page.Add(Style(level, "h" + level, sizes[level - 1], "#1F4E79"));
            page.Add(Style(7, "p", "10.5", null));
            page.Add(new XElement(One + "Meta", new XAttribute("name", SourceMeta), new XAttribute("content", source)));
            XElement title = Markdown.Row(part.TitleHtml);
            title.SetAttributeValue("quickStyleIndex", 0);
            page.Add(new XElement(One + "Title", title));

            XElement rows = new XElement(One + "OEChildren", part.Rows.ToArray());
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

        // Object ids exist only after the first write, so links within the file are added in a second pass.
        void LinkAnchors(List<string> filePages)
        {
            Dictionary<string, string> links = null;
            foreach (string pageId in filePages)
            {
                XDocument page = Page(pageId);
                List<XElement> texts = page.Descendants(One + "T").Where(t => t.Value.IndexOf(Markdown.AnchorHost, StringComparison.Ordinal) >= 0).ToList();
                if (texts.Count == 0) continue;
                if (links == null)
                {
                    links = new Dictionary<string, string>();
                    foreach (Anchor anchor in Anchors(filePages)) links[anchor.Slug] = app.Link(anchor.PageId, anchor.ObjectId);
                }
                foreach (XElement text in texts)
                {
                    string html = Regex.Replace(text.Value, Regex.Escape(Markdown.AnchorHost) + @"([^""'<>\s]*)", delegate(Match m)
                    {
                        string link;
                        // An anchor no heading has (the file's title, a typo) goes to the file's page.
                        if (!links.TryGetValue(Uri.UnescapeDataString(m.Groups[1].Value), out link)) link = app.Link(filePages[0], "");
                        return Markdown.Escape(link);
                    });
                    text.ReplaceNodes(new XCData(html));
                }
                app.Update(page.ToString(SaveOptions.DisableFormatting));
            }
        }

        static List<XElement> Headings(XDocument page)
        {
            HashSet<string> headingStyles = new HashSet<string>(page.Root.Elements(One + "QuickStyleDef")
                .Where(d => Regex.IsMatch((string)d.Attribute("name") ?? "", "^h[1-6]$")).Select(d => (string)d.Attribute("index")));
            return page.Descendants(One + "OE")
                .Where(oe => oe.Parent.Parent.Name == One + "Outline" && headingStyles.Contains((string)oe.Attribute("quickStyleIndex") ?? "")).ToList();
        }
    }
}
