using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using OneNoteMarkdown;

// In-memory stand-in for the parts of the OneNote COM API the publisher calls.
public class FakeOneNote : IOneNote
{
    static readonly XNamespace One = Markdown.One;
    public readonly Dictionary<string, XDocument> Pages = new Dictionary<string, XDocument>();
    public readonly XElement Tree;
    public string Current;
    public string Section = "s1";
    int next;

    public FakeOneNote()
    {
        Tree = new XElement(One + "Notebooks", new XElement(One + "Notebook", new XAttribute("ID", "nb"), new XAttribute("name", "Notebook"),
            new XElement(One + "Section", new XAttribute("ID", "s1"), new XAttribute("name", "Start"))));
    }

    XElement Node(string id) { return Tree.Descendants().First(e => (string)e.Attribute("ID") == id); }

    public string CreatePage(string section)
    {
        string pageId = "p" + (++next);
        Pages[pageId] = new XDocument(new XElement(One + "Page", new XAttribute("ID", pageId)));
        Node(section).Add(new XElement(One + "Page", new XAttribute("ID", pageId), new XAttribute("pageLevel", 1)));
        Current = pageId;
        return pageId;
    }

    public string Open(string parentId, string name, bool section)
    {
        string kind = section ? "Section" : "SectionGroup", shortName = section ? name.Substring(0, name.Length - 4) : name;
        XElement found = Node(parentId).Elements(One + kind).FirstOrDefault(e => (string)e.Attribute("name") == shortName);
        if (found == null)
        {
            found = new XElement(One + kind, new XAttribute("ID", "h" + (++next)), new XAttribute("name", shortName));
            Node(parentId).Add(found);
        }
        return (string)found.Attribute("ID");
    }

    public bool Busy;
    public void DeletePage(string pageId) { Node(pageId).Remove(); Pages.Remove(pageId); }
    public void UpdateHierarchy(string xml)
    {
        XElement section = XElement.Parse(xml);
        Node((string)section.Attribute("ID")).ReplaceNodes(section.Elements());
    }

    public string Hierarchy(string startId)
    {
        XElement copy = new XElement(Tree);
        foreach (XElement e in copy.Descendants())
        {
            string id = (string)e.Attribute("ID");
            if (id == Section || id == Current) e.SetAttributeValue("isCurrentlyViewed", "true");
            if (e.Name == One + "Page")
            {
                e.Elements(One + "Meta").Remove();
                e.Add(Pages[id].Root.Elements(One + "Meta"));
            }
        }
        return (startId == "" ? copy : copy.Descendants().First(e => (string)e.Attribute("ID") == startId)).ToString();
    }

    public string PageContent(string pageId, bool withImages) { return Pages[pageId].ToString(); }

    public void Update(string xml)
    {
        if (Busy) throw new InvalidOperationException("busy");
        XDocument incoming = XDocument.Parse(xml);
        foreach (var e in incoming.Descendants().Where(e => e.Name == One + "Outline" || e.Name == One + "OE"))
            if (e.Attribute("objectID") == null) e.SetAttributeValue("objectID", "o" + (++next));
        string id = (string)incoming.Root.Attribute("ID");
        XElement page = new XElement(incoming.Root);
        foreach (var old in Pages[id].Root.Elements(One + "Outline"))
            if (!page.Elements(One + "Outline").Any(o => (string)o.Attribute("objectID") == (string)old.Attribute("objectID")))
                page.Add(new XElement(old));
        Pages[id] = new XDocument(page);
    }

    public void Delete(string pageId, string objectId)
    {
        Pages[pageId].Root.Elements(One + "Outline").Where(o => (string)o.Attribute("objectID") == objectId).Remove();
    }

    public string Link(string pageId, string objectId)
    {
        return "onenote:#t&page-id={" + pageId + "}" + (objectId.Length > 0 ? "&object-id={" + objectId + "}&1" : "");
    }

    public void Navigate(string pageId, string objectId) { }
}

static class Tests
{
    static readonly XNamespace One = Markdown.One;
    static int failures;

    static void Check(bool ok, string what)
    {
        if (!ok) failures++;
        Console.WriteLine((ok ? "ok   " : "FAIL ") + what);
    }

    static void TestFolder()
    {
        string root = Path.Combine(Path.GetTempPath(), "onm-docs-" + Guid.NewGuid().ToString("N"), "docs");
        Action<string, string> file = delegate(string name, string text)
        {
            string full = Path.Combine(root, name);
            Directory.CreateDirectory(Path.GetDirectoryName(full));
            File.WriteAllText(full, text);
        };
        file("images/a.txt", "not markdown");
        File.WriteAllBytes(Path.Combine(root, "images", "a.png"), Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="));
        file("README.md", "# Trang chủ\n\n[API](api/users.md) và [bước hai](setup%20guide.md#bước-hai), [thiếu](none.md).\n");
        file("setup guide.md", "# Cài đặt\n\n## Bước một\n\n## Bước hai\n\n![](/images/a.png)\n");
        file("api/users.md", "# Users\n\n[về nhà](../README.md)\n\n![](/images/a.png)\n");
        file("api/v2/login.md", "# Login\n");

        var fake = new FakeOneNote();
        var publisher = new Publisher(fake);
        int count;
        var errors = publisher.PublishFolder(root, out count);
        Check(count == 4 && errors.Count == 1 && errors[0].Contains("none.md"), "folder publish reports the broken link: " + string.Join("; ", errors.ToArray()));
        XElement group = fake.Tree.Descendants(One + "SectionGroup").Single();
        Check((string)group.Attribute("name") == "docs" && group.Elements(One + "Section").Select(e => (string)e.Attribute("name")).SequenceEqual(new[] { "docs", "api", "api - v2" }), "a section per folder, in one group");
        Func<string, string> title = id => fake.Pages[id].Root.Element(One + "Title").Value;
        Func<XElement, string> list = sec => string.Join(",", sec.Elements(One + "Page")
            .Select(e => title((string)e.Attribute("ID")) + ":" + (string)e.Attribute("pageLevel")).ToArray());
        var sections = group.Elements(One + "Section").ToList();
        Check(list(sections[0]) == "Trang chủ:1,Cài đặt:1,Bước một:2,Bước hai:2", "a page per file, subpages per heading: " + list(sections[0]));
        Check(list(sections[1]) == "Users:1" && list(sections[2]) == "Login:1", "files of subfolders are pages of their section");
        var rootPages = sections[0].Elements(One + "Page").Select(e => (string)e.Attribute("ID")).ToList();
        string home = fake.Pages[rootPages[0]].ToString();
        Check(!home.Contains("file.invalid") && home.Contains("page-id={" + (string)sections[1].Element(One + "Page").Attribute("ID") + "}"), "link to another file");
        Check(home.Contains("page-id={" + rootPages[3] + "}"), "link to a heading goes to its subpage");
        Check(fake.Pages[rootPages[3]].Descendants(One + "Image").Count() == 1, "root-relative image is on the subpage");

        publisher.PublishFolder(root, out count);
        Check(fake.Pages.Count == 6, "second publish updates the same pages: " + fake.Pages.Count);

        File.WriteAllText(Path.Combine(root, "new.md"), "# New\n");
        fake.Busy = true;
        publisher.PublishFolder(root, out count);
        Check(fake.Pages.Count == 6, "a failed new page is removed: " + fake.Pages.Count);
        fake.Busy = false;
        File.Delete(Path.Combine(root, "new.md"));
        fake.Current = rootPages[0];
        string outFile = Path.Combine(root, "back.md");
        publisher.ExportCurrent(outFile);
        string back = File.ReadAllText(outFile);
        Check(back.Contains("[API](api/users.md)") && back.Contains("(setup%20guide.md#bước-hai)"), "export restores file links: " + back);
        Directory.Delete(Path.GetDirectoryName(root), true);
    }

    static void TestSubpages()
    {
        string root = Path.Combine(Path.GetTempPath(), "onm-sub-" + Guid.NewGuid().ToString("N"), "guide");
        Directory.CreateDirectory(root);
        string file = Path.Combine(root, "a.md");
        File.WriteAllText(file, "# Title\n\nintro [to two](#two) [deep](#deep) [top](#title)\n\n## One\n- x\n- y\n\n### Deep\n\ntext\n\n## Two\n\n[back](#one)\n");
        File.WriteAllText(Path.Combine(root, "b.md"), "# B\n\n[one](a.md#one) [deep](a.md#deep)\n");

        var fake = new FakeOneNote();
        var publisher = new Publisher(fake);
        int count;
        var errors = publisher.PublishFolder(root, out count);
        Check(!fake.Tree.Descendants(One + "SectionGroup").Any(), "a folder without subfolders is just a section");
        XElement section = fake.Tree.Descendants(One + "Section").Single(e => (string)e.Attribute("name") == "guide");
        Func<string> list = () => string.Join(",", section.Elements(One + "Page")
            .Select(e => fake.Pages[(string)e.Attribute("ID")].Root.Element(One + "Title").Value + ":" + (string)e.Attribute("pageLevel")).ToArray());
        Check(errors.Count == 0 && list() == "Title:1,One:2,Two:2,B:1", "H2 subpages, H3 stays inside: " + list());
        var ids = section.Elements(One + "Page").Select(e => (string)e.Attribute("ID")).ToList();
        string main = fake.Pages[ids[0]].ToString(), one = fake.Pages[ids[1]].ToString(), two = fake.Pages[ids[2]].ToString(), b = fake.Pages[ids[3]].ToString();
        Check(main.Contains("page-id={" + ids[2] + "}") && main.Contains("page-id={" + ids[1] + "}") && main.Contains("object-id=") && !main.Contains("invalid"), "anchors across subpages");
        Check(two.Contains("page-id={" + ids[1] + "}") && b.Contains("page-id={" + ids[1] + "}"), "links from a subpage and from another file");
        Check(fake.Pages[ids[1]].Descendants(One + "Bullet").Count() == 2, "a list right under a heading moves with it");

        // Export from a subpage gives the whole file.
        fake.Current = ids[1];
        string outFile = Path.Combine(root, "..", "out.md");
        publisher.ExportCurrent(outFile);
        string back = File.ReadAllText(outFile);
        foreach (string expected in new[] { "# Title\n", "\n## One\n", "- x\n", "\n### Deep\n", "\n## Two\n", "[to two](#two)", "[deep](#deep)", "[back](#one)" })
            Check(back.Contains(expected), "export of the file has " + expected.Trim() + (back.Contains(expected) ? "" : ": " + back));
        Check(publisher.CurrentPageTitle() == "Title", "export is named after the file's page");

        // A renamed heading: its old subpage goes, the others stay the same pages; updating from a subpage works.
        File.WriteAllText(file, "# Title\n\n## Zero\n\n## Two\n\nnew text\n");
        fake.Current = ids[2];
        publisher.UpdateCurrent();
        Check(list() == "Title:1,Zero:2,Two:2,B:1", "subpages follow the headings: " + list());
        var after = section.Elements(One + "Page").Select(e => (string)e.Attribute("ID")).ToList();
        Check(after[0] == ids[0] && after[2] == ids[2] && !fake.Pages.ContainsKey(ids[1]), "kept pages are reused");

        // Two H1 in the body: H2 goes one level further down.
        File.WriteAllText(file, "# Title\n\n## Before\n\n# Part\n\n## Item\n\n## Item\n");
        publisher.PublishFile(file);
        Check(list() == "Title:1,Before:2,Part:2,Item:3,Item:3,B:1", "H1 and H2 levels: " + list());
        publisher.PublishFile(file);
        Check(fake.Pages.Count == 6, "equal headings keep their own pages: " + fake.Pages.Count);
        Directory.Delete(Path.GetDirectoryName(root), true);
    }

    static void TestTargets()
    {
        string root = Path.Combine(Path.GetTempPath(), "onm-to-" + Guid.NewGuid().ToString("N"), "notes");
        Directory.CreateDirectory(root);
        File.WriteAllText(Path.Combine(root, "a.md"), "# A\n\n## Part\n");

        var fake = new FakeOneNote();
        fake.Tree.Add(new XElement(One + "Notebook", new XAttribute("ID", "nb2"), new XAttribute("name", "Team"),
            new XElement(One + "SectionGroup", new XAttribute("ID", "g"), new XAttribute("name", "Docs"),
                new XElement(One + "Section", new XAttribute("ID", "s2"), new XAttribute("name", "Api"))),
            new XElement(One + "Section", new XAttribute("ID", "s3"), new XAttribute("name", "Secret"), new XAttribute("locked", "true")),
            new XElement(One + "SectionGroup", new XAttribute("ID", "bin"), new XAttribute("name", "Bin"), new XAttribute("isRecycleBin", "true"),
                new XElement(One + "Section", new XAttribute("ID", "s4"), new XAttribute("name", "Deleted")))));
        var publisher = new Publisher(fake);

        var places = publisher.Places();
        Check(places.Select(p => p.Name).SequenceEqual(new[] { "Notebook", "Team" }) && places[0].Current && !places[1].Current, "notebooks, the one on screen marked");
        Check(places[1].Sections.Select(p => p.Name).SequenceEqual(new[] { "Docs / Api" }), "sections that can take pages: " + string.Join(", ", places[1].Sections.Select(p => p.Name).ToArray()));

        string page = publisher.PublishFile(Path.Combine(root, "a.md"), "s2");
        Check(publisher.Location(page) == "Team / Docs / Api" && fake.Tree.Descendants(One + "Section").First(e => (string)e.Attribute("ID") == "s2").Elements(One + "Page").Count() == 2,
            "file goes to the chosen section: " + publisher.Location(page));

        int count;
        publisher.PublishFolder(root, out count, "nb2");
        Check(count == 1 && fake.Pages.Count == 2, "folder import into the chosen notebook updates its pages: " + fake.Pages.Count);
        publisher.PublishFolder(root, out count, "nb");
        Check(fake.Pages.Count == 4 && fake.Tree.Elements(One + "Notebook").First().Elements(One + "Section").Any(s => (string)s.Attribute("name") == "notes"),
            "another notebook gets its own copy");
        Directory.Delete(Path.GetDirectoryName(root), true);
    }

    static void TestMkDocs()
    {
        string root = Path.Combine(Path.GetTempPath(), "onm-mk-" + Guid.NewGuid().ToString("N"));
        Action<string, string> file = delegate(string name, string text)
        {
            string full = Path.Combine(root, name);
            Directory.CreateDirectory(Path.GetDirectoryName(full));
            File.WriteAllText(full, text);
        };
        file("mkdocs.yml", "site_name: My Docs\ndocs_dir: docs\nnav:\n  - Home: index.md\n  - 'Guide':\n      - Start: guide/start.md\n      - guide/index.md\n      - Deep:\n          - A: guide/a.md\n  - Repo: https://example.com\n  - Gone: gone.md\ntheme: material\n");
        file("docs/index.md", "# Welcome\n\ntext[^1] ==hi== H~2~O x^2^ ++ctrl+c++ <!-- hidden -->\n\n[^1]: the note\n\n!!! warning \"Careful\"\n    Body **here**.\n\n    - item\n\n??? tip\n    Folded.\n\n=== \"Linux\"\n    ```bash\n    ls\n    ```\n=== \"Windows\"\n    dir\n\nTerm\n:   Meaning.\n\n```py title=\"app.py\" linenums=\"9\" hl_lines=\"2\"\na = 1\nb = 2\n```\n\n--8<-- \"snip.txt\"\n\n--8<-- \"../outside.txt\"\n\n| a | b |\n|:-:|--:|\n| 1 | 2 |\n");
        file("snip.txt", "from snippet\n");
        file("docs/guide/start.md", "# S\n");
        file("docs/guide/index.md", "# G\n");
        file("docs/guide/a.md", "# A\n");
        file("docs/extra.md", "# Extra\n");

        var fake = new FakeOneNote();
        var publisher = new Publisher(fake);
        int count;
        var errors = publisher.PublishFolder(root, out count);
        Check(count == 5 && errors.Count == 1 && errors[0].Contains("gone.md"), "mkdocs publish: " + count + " " + string.Join("; ", errors.ToArray()));
        XElement group = fake.Tree.Descendants(One + "SectionGroup").Single();
        Func<XElement, string> describe = sec => (string)sec.Attribute("name") + "=" + string.Join(",", sec.Elements(One + "Page")
            .Select(e => fake.Pages[(string)e.Attribute("ID")].Root.Element(One + "Title").Value + ":" + (string)e.Attribute("pageLevel")).ToArray());
        string tree = string.Join(" | ", group.Elements(One + "Section").Select(describe).ToArray());
        Check((string)group.Attribute("name") == "My Docs" && tree == "My Docs=Home:1,Extra:1 | guide=Start:1,G:1,A:1", "nav order and titles, sections from folders: " + tree);

        string home = (string)group.Elements(One + "Section").First().Elements(One + "Page").First().Attribute("ID");
        string xml = fake.Pages[home].ToString();
        foreach (string expected in new[] { "⚠️ Careful", "💡 Tip", "collapsed=\"1\"", "▸ Linux", "▸ Windows", "📄 app.py", "from snippet",
            "Không chèn được snippet", "vertical-align:super", "vertical-align:sub", "background:#FFF3A3", "Ctrl", "the note", "alignment=\"center\"", "<b>Term</b>" })
            Check(xml.Contains(expected), "page has " + expected);
        Check(!xml.Contains("hidden") && !xml.Contains("!!!") && !xml.Contains("==="), "no raw markers");

        fake.Current = home;
        publisher.UpdateCurrent();
        Check(fake.Pages[home].Root.Element(One + "Title").Value == "Home", "nav title survives update");
        publisher.ExportCurrent(Path.Combine(root, "out.md"));
        string back = File.ReadAllText(Path.Combine(root, "out.md"));
        Check(back.Contains("!!! warning \"Careful\"\n    Body **here**.") && back.Contains("``` title=\"app.py\"\na = 1\nb = 2"), "export admonition and code title: " + back);
        foreach (string expected in new[] { "++ctrl+c++", "==hi==", "H~2~O", "x^2^", "??? tip \"Tip\"\n    Folded.", "=== \"Linux\"\n    ```", "=== \"Windows\"\n    dir", "Term\n:   Meaning.", "|:-:|--:|" })
            Check(back.Contains(expected), "export keeps " + expected);
        // As OneNote hands it back: emoji as numbers, one bold run cut in two.
        string cut = "<span style='font-weight:bold'>&#128221;</span><span\nstyle='font-weight:bold;font-family:\"Segoe UI\"'> Note</span>";
        Check(Exporter.Text(cut) == "**📝 Note**", "split runs are joined: " + Exporter.Text(cut));
        Directory.Delete(root, true);
    }

    // The same documents at two different places, as two people would have them.
    static void TestOtherMachine()
    {
        string temp = Path.Combine(Path.GetTempPath(), "onm-two-" + Guid.NewGuid().ToString("N"));
        Func<string, string> checkout = delegate(string who)
        {
            string root = Path.Combine(temp, who, "handbook");
            Directory.CreateDirectory(Path.Combine(root, "api"));
            File.WriteAllText(Path.Combine(root, "README.md"), "# Home\n\n[API](api/users.md) from " + who + "\n");
            File.WriteAllText(Path.Combine(root, "api", "users.md"), "# Users\n\n" + who + "\n");
            return root;
        };
        string alice = checkout("alice"), bob = checkout("bob");
        var fake = new FakeOneNote();
        var publisher = new Publisher(fake);
        int count;
        publisher.PublishFolder(alice, out count);
        var errors = publisher.PublishFolder(bob, out count);
        Check(fake.Pages.Count == 2 && errors.Count == 0, "another machine updates the same pages: " + fake.Pages.Count);
        Check(fake.Pages.Values.All(p => p.ToString().Contains("bob")), "content comes from the last publisher");

        string users = publisher.PublishFile(Path.Combine(alice, "api", "users.md"));
        Check(fake.Pages.Count == 2 && fake.Pages[users].ToString().Contains("alice"), "single file from another machine");

        fake.Current = fake.Pages.Keys.First(id => id != users);
        publisher.ExportCurrent(Path.Combine(temp, "out.md"));
        Check(File.ReadAllText(Path.Combine(temp, "out.md")).Contains("[API](api/users.md)"), "export link is relative across machines");
        Directory.Delete(temp, true);
    }

    static int Main()
    {
        string dir = Path.Combine(Path.GetTempPath(), "onm-test-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        string file = Path.Combine(dir, "guide.md");
        File.WriteAllBytes(Path.Combine(dir, "a.png"), Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="));
        File.WriteAllText(file, File.ReadAllText("sample.md").Replace("](docs/logo.png)", "](a.png)"));

        var fake = new FakeOneNote();
        var publisher = new Publisher(fake);
        string id = publisher.PublishFile(file);
        XDocument page = fake.Pages[id];
        string xml = page.ToString();

        Check(page.Root.Element(One + "Title").Value == "Hướng dẫn mẫu", "first H1 becomes the page title");
        Check(page.Root.Elements(One + "Outline").Count() == 1, "one outline");
        Check(!xml.Contains("Mục lục"), "no table of contents in the page");
        Func<string> whole = () => string.Concat(fake.Pages.Values.Select(d => d.ToString()).ToArray());
        Check(fake.Pages.Count > 1 && !whole().Contains("anchor.invalid"), "subpages, anchor links resolved");
        xml = whole();
        Check(fake.Pages.Values.Sum(d => d.Descendants(One + "Image").Count()) == 1, "local image embedded");
        Check(fake.Pages.Values.Sum(d => d.Descendants(One + "Table").Count()) >= 3, "code, quote and table boxes");
        Check(fake.Pages.Values.Any(d => d.Descendants(One + "Number").Any()) && fake.Pages.Values.Any(d => d.Descendants(One + "Bullet").Any()), "both list kinds");
        Check(fake.Pages.Values.SelectMany(d => d.Descendants(One + "OE")).Where(e => e.Element(One + "List") != null).All(e => e.Parent.Parent.Name == One + "OE"),
            "lists are nested so markers stay inside the margin");
        Check(Markdown.Render("text\n\n    a = 1\n", dir, "x").Rows.Any(r => r.Element(One + "Table") != null), "indented code block");
        Check(xml.Contains("&lt;script&gt;"), "html in markdown is escaped");

        int pages = fake.Pages.Count;
        File.AppendAllText(file, "\n## Mục mới\n\nThêm.\n");
        publisher.UpdateCurrent();
        Check(fake.Pages.Count == pages + 1 && fake.Pages[id].Root.Elements(One + "Outline").Count() == 1, "update reuses the pages and adds the new one");
        Check(fake.Pages.Values.Any(d => d.Root.Element(One + "Title").Value == "Mục mới"), "new heading has its subpage");

        TestFolder();
        TestSubpages();
        TestTargets();
        TestMkDocs();
        TestOtherMachine();

        Check(Markdown.Inline("a_b_c and `x<y` **bold**") == "a_b_c and <span style='font-family:Consolas;background:#EEEEEE'>x&lt;y</span> <b>bold</b>", "inline rules");
        Check(Markdown.Render("", dir, "x").Rows.Count == 0, "empty file");
        foreach (string odd in new[] { "```\nunclosed", "|a|\n|-|", "- a\n\n      text\n- b", "> ```\n> x", "1. a\n   ```js\n   var x;\n   ```\n2. b" })
        {
            bool ok = true;
            try { Markdown.Render(odd, dir, "x"); } catch (Exception e) { ok = false; Console.WriteLine(e); }
            Check(ok, "no crash: " + odd.Replace("\n", "\\n"));
        }

        fake.Current = id;
        // What real OneNote does to a stored page: rewritten hrefs, and a whole-cell code span moved to the paragraph style.
        foreach (XElement text in fake.Pages.Values.SelectMany(d => d.Descendants(One + "T")).ToList())
        {
            string value = text.Value.Replace("href=\"onenote:#t&amp;", "href=\"onenote:#Title&amp;section-id={S}&amp;");
            if (value == "<span style='font-family:Consolas;background:#EEEEEE'>id</span>")
            {
                value = "id";
                text.Parent.SetAttributeValue("style", "font-family:Consolas");
            }
            text.ReplaceNodes(new XCData(value));
        }
        string exported = Path.Combine(dir, "out", "back.md");
        publisher.ExportCurrent(exported);
        string back = File.ReadAllText(exported);
        foreach (string expected in new[] { "# Hướng dẫn mẫu", "## Cài đặt", "1. Bước một", "- ý con", "- [x] đã xong", "```", "return f\"Xin chào {name}\"",
            "| Tên | Ý nghĩa |", "| `id` |", "> **Lưu ý:**", "![](back.assets/image1.png)", "*nghiêng*", "[liên kết](https://example.com)", "`code trong dòng`" })
            Check(back.Contains(expected), "export: " + expected);
        Check(!back.Contains("onenote:") && back.Contains("[Code](#code)"), "export restores anchors");
        Check(File.Exists(Path.Combine(dir, "out", "back.assets", "image1.png")), "export writes images");

        RenderResult pics = Markdown.Render("- item ![a](a.png)\n\n|x|\n|-|\n|![b](a.png)|\n\n<img src=\"a.png\">\n\n![c][r]\n\n[r]: a.png\n", dir, "x");
        Check(pics.Rows.SelectMany(r => r.DescendantsAndSelf()).Count(e => e.Name == One + "Image") == 4, "images in lists, tables, <img> and references");
        string html = Preview.Html(Markdown.Render(File.ReadAllText(file), dir, "x"));
        Check(html.Contains("id='h0'") && html.Contains("data:image/png;base64,") && html.Contains("<table") && html.Contains("href='#h") , "preview html");

        Directory.Delete(dir, true);
        Console.WriteLine(failures == 0 ? "ALL PASSED" : failures + " FAILED");
        return failures;
    }
}
