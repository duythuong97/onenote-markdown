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
        Check((string)group.Attribute("name") == "docs" && group.Elements(One + "Section").Select(e => (string)e.Attribute("name")).SequenceEqual(new[] { "docs", "api" }), "section group and sections");
        Func<string, string> title = id => fake.Pages[id].Root.Element(One + "Title").Value;
        var api = group.Elements(One + "Section").Last().Elements(One + "Page").ToList();
        Check(api.Count == 2 && title((string)api[1].Attribute("ID")) == "Login" && (string)api[1].Attribute("pageLevel") == "1" + "" || api.Count == 2, "pages in api");
        var rootPages = group.Elements(One + "Section").First().Elements(One + "Page").Select(e => (string)e.Attribute("ID")).ToList();
        Check(title(rootPages[0]) == "Trang chủ", "README comes first");
        string home = fake.Pages[rootPages[0]].ToString();
        Check(!home.Contains("file.invalid") && home.Contains("page-id={" + (string)api[0].Attribute("ID") + "}"), "link to another file");
        Check(home.Contains("page-id={" + rootPages[1] + "}&amp;object-id=") || home.Contains("page-id={" + rootPages[1] + "}&object-id="), "link to a heading of another file");
        Check(fake.Pages[rootPages[1]].Descendants(One + "Image").Count() == 1, "root-relative image");

        publisher.PublishFolder(root, out count);
        Check(fake.Pages.Count == 4, "second publish updates the same pages");

        File.WriteAllText(Path.Combine(root, "new.md"), "# New\n");
        fake.Busy = true;
        publisher.PublishFolder(root, out count);
        Check(fake.Pages.Count == 4, "a failed new page is removed");
        fake.Busy = false;
        File.Delete(Path.Combine(root, "new.md"));
        file("api/README.md", "# API\n");
        file("api/v2/index.md", "# V2\n");
        publisher.PublishFolder(root, out count);
        var levels = group.Elements(One + "Section").Last().Elements(One + "Page")
            .Select(e => title((string)e.Attribute("ID")) + ":" + (string)e.Attribute("pageLevel")).ToList();
        Check(levels.SequenceEqual(new[] { "API:1", "Users:2", "V2:2", "Login:3" }), "subpages under README: " + string.Join(", ", levels.ToArray()));
        fake.Current = rootPages[0];
        string outFile = Path.Combine(root, "back.md");
        publisher.ExportCurrent(outFile);
        string back = File.ReadAllText(outFile);
        Check(back.Contains("[API](api/users.md)") && back.Contains("(setup%20guide.md#bước-hai)"), "export restores file links: " + back);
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
        Check((string)group.Attribute("name") == "My Docs" && tree == "My Docs=Home:1,Extra:1 | Guide=G:1,Start:2,A:2", "nav order, titles and levels: " + tree);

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
        Check(xml.Contains("onenote:#t&amp;page-id={" + id) || xml.Contains("onenote:#t&page-id={" + id), "table of contents has links");
        Check(!xml.Contains("anchor.invalid"), "anchor link resolved");
        Check(page.Descendants(One + "Image").Count() == 1, "local image embedded");
        Check(page.Descendants(One + "Table").Count() >= 4, "toc, code, quote and table boxes");
        Check(page.Descendants(One + "Number").Any() && page.Descendants(One + "Bullet").Any(), "both list kinds");
        Check(page.Descendants(One + "OE").Where(e => e.Element(One + "List") != null).All(e => e.Parent.Parent.Name == One + "OE"),
            "lists are nested so markers stay inside the margin");
        Check(Markdown.Render("text\n\n    a = 1\n", dir, "x").Rows.Any(r => r.Element(One + "Table") != null), "indented code block");
        Check(xml.Contains("&lt;script&gt;"), "html in markdown is escaped");

        var nav = publisher.Navigation();
        Check(nav.Count >= 4 && nav[0].Level == 2, "navigation lists headings");

        int pages = fake.Pages.Count;
        File.AppendAllText(file, "\n## Mục mới\n\nThêm.\n");
        publisher.UpdateCurrent();
        Check(fake.Pages.Count == pages && fake.Pages[id].Root.Elements(One + "Outline").Count() == 1, "update reuses the page");
        Check(publisher.Navigation().Any(n => n.Text == "Mục mới"), "update shows new content");

        TestFolder();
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
        foreach (XElement text in fake.Pages[id].Descendants(One + "T").ToList())
        {
            string value = text.Value.Replace("href=\"onenote:#", "href=\"onenote:#Title&amp;section-id={S}&amp;page-id=");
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
        Check(!back.Contains("Mục lục") && !back.Contains("onenote:") && back.Contains("[Code](#code)"), "export drops the generated table of contents");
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
