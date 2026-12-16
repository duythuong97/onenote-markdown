using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace OneNoteMarkdown
{
    public class PlannedPage
    {
        public string File;
        public string Section;
        public string Title;   // from mkdocs.yml nav; null keeps the file's own title
    }

    public class Plan
    {
        public string Root;    // folder the pages are relative to
        public string Group;
        public bool Nested;    // files in subfolders: the sections go into a section group
        public List<PlannedPage> Pages = new List<PlannedPage>();
        public List<string> Problems = new List<string>();
    }

    // A set of documents: its root folder on this machine and the name it has in OneNote.
    // Pages are recognised by name + relative path, so any machine updates the same pages.
    public class DocSet
    {
        public string Root;
        public string Group;

        public string Relative(string file)
        {
            string prefix = Root.TrimEnd(System.IO.Path.DirectorySeparatorChar) + System.IO.Path.DirectorySeparatorChar;
            return file.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)
                ? file.Substring(prefix.Length).Replace(System.IO.Path.DirectorySeparatorChar, '/') : null;
        }

        public string Local(string relative)
        {
            return System.IO.Path.GetFullPath(System.IO.Path.Combine(Root, relative.Replace('/', System.IO.Path.DirectorySeparatorChar)));
        }
    }

    // Which page goes where: from mkdocs.yml when the folder has one, otherwise from the folders.
    public static class MkDocs
    {
        class Node
        {
            public string Title;
            public string Path;
            public List<Node> Children = new List<Node>();
            public int Indent;
        }

        public static Plan Read(string folder)
        {
            string root = System.IO.Path.GetFullPath(folder).TrimEnd(System.IO.Path.DirectorySeparatorChar, System.IO.Path.AltDirectorySeparatorChar);
            string config = System.IO.Path.Combine(root, "mkdocs.yml");
            if (!File.Exists(config))
            {
                Plan plain = new Plan { Root = root, Group = Name(System.IO.Path.GetFileName(root)) };
                plain.Pages.AddRange(Files(root).Select(f => new PlannedPage { File = f }));
                return Sections(plain);
            }

            string[] lines = File.ReadAllLines(config);
            string docs = System.IO.Path.GetFullPath(System.IO.Path.Combine(root, Value(lines, "docs_dir") ?? "docs"));
            Plan plan = new Plan { Root = docs, Group = Name(Value(lines, "site_name") ?? System.IO.Path.GetFileName(root)) };
            if (!Directory.Exists(docs)) throw new InvalidOperationException("Không thấy thư mục tài liệu: " + docs);
            List<string> files = Files(docs);
            Node nav = Nav(lines);
            Walk(plan, nav.Children);
            // MkDocs builds pages left out of nav too; they follow the listed ones.
            HashSet<string> listed = new HashSet<string>(plan.Pages.Select(p => p.File), StringComparer.OrdinalIgnoreCase);
            plan.Pages.AddRange(files.Where(f => !listed.Contains(f)).Select(f => new PlannedPage { File = f }));
            return Sections(plan);
        }

        // One section per folder, named by its path under the root.
        static Plan Sections(Plan plan)
        {
            DocSet set = new DocSet { Root = plan.Root, Group = plan.Group };
            foreach (PlannedPage page in plan.Pages)
            {
                string[] parts = (set.Relative(page.File) ?? "").Split('/');
                page.Section = parts.Length < 2 ? plan.Group : Name(string.Join(" - ", parts, 0, parts.Length - 1));
                if (parts.Length > 1) plan.Nested = true;
            }
            return plan;
        }

        // The set whose docs_dir is this folder according to a mkdocs.yml above it, or null.
        public static DocSet ProjectAt(string folder)
        {
            for (string dir = folder; !string.IsNullOrEmpty(dir); dir = System.IO.Path.GetDirectoryName(dir))
            {
                string config = System.IO.Path.Combine(dir, "mkdocs.yml");
                if (!File.Exists(config)) continue;
                string[] lines = File.ReadAllLines(config);
                string docs = System.IO.Path.GetFullPath(System.IO.Path.Combine(dir, Value(lines, "docs_dir") ?? "docs"));
                if (!string.Equals(docs.TrimEnd(System.IO.Path.DirectorySeparatorChar), folder, StringComparison.OrdinalIgnoreCase)) return null;
                return new DocSet { Root = folder, Group = Name(Value(lines, "site_name") ?? System.IO.Path.GetFileName(dir)) };
            }
            return null;
        }

        // nav gives the order and the titles.
        static void Walk(Plan plan, List<Node> nodes)
        {
            foreach (Node node in nodes)
            {
                if (node.Path == null) { Walk(plan, node.Children); continue; }
                if (Regex.IsMatch(node.Path, "^[a-z]+://", RegexOptions.IgnoreCase)) continue;
                string file = System.IO.Path.GetFullPath(System.IO.Path.Combine(plan.Root, node.Path));
                if (!File.Exists(file)) { plan.Problems.Add("nav trỏ tới file không có: " + node.Path); continue; }
                if (plan.Pages.All(p => p.File != file)) plan.Pages.Add(new PlannedPage { File = file, Title = node.Title });
            }
        }

        // The subset of YAML that nav uses: a nested list of "Title: file.md", "file.md" or "Title:".
        static Node Nav(string[] lines)
        {
            Node root = new Node { Indent = -1 };
            List<Node> stack = new List<Node> { root };
            int i = Array.FindIndex(lines, l => Regex.IsMatch(l, @"^nav\s*:\s*(#.*)?$"));
            if (i < 0) return root;
            for (i++; i < lines.Length; i++)
            {
                string line = lines[i];
                if (line.Trim().Length == 0 || line.TrimStart().StartsWith("#")) continue;
                Match m = Regex.Match(line, @"^(\s*)-\s+(.*?)\s*$");
                if (!m.Success) break;
                Node node = new Node { Indent = m.Groups[1].Length };
                Match pair = Regex.Match(m.Groups[2].Value, @"^(""[^""]*""|'[^']*'|[^:]+?)\s*:(?:\s+(.*))?$");
                if (pair.Success)
                {
                    node.Title = Unquote(pair.Groups[1].Value);
                    if (pair.Groups[2].Value.Length > 0) node.Path = Unquote(pair.Groups[2].Value);
                }
                else node.Path = Unquote(m.Groups[2].Value);
                while (stack[stack.Count - 1].Indent >= node.Indent) stack.RemoveAt(stack.Count - 1);
                stack[stack.Count - 1].Children.Add(node);
                stack.Add(node);
            }
            return root;
        }

        static string Value(string[] lines, string key)
        {
            foreach (string line in lines)
            {
                Match m = Regex.Match(line, "^" + key + @"\s*:\s+(.+?)\s*$");
                if (m.Success) return Unquote(m.Groups[1].Value);
            }
            return null;
        }

        static string Unquote(string s)
        {
            s = s.Trim();
            if (s.Length > 1 && (s[0] == '"' || s[0] == '\'') && s[s.Length - 1] == s[0]) return s.Substring(1, s.Length - 2);
            int comment = s.IndexOf(" #", StringComparison.Ordinal);
            return comment < 0 ? s : s.Substring(0, comment).TrimEnd();
        }

        // index / README first, then files by name, then subfolders.
        static List<string> Files(string dir)
        {
            List<string> files = Directory.GetFiles(dir, "*.md").ToList();
            files.Sort(delegate(string x, string y)
            {
                int first = IsIndex(y).CompareTo(IsIndex(x));
                return first != 0 ? first : StringComparer.OrdinalIgnoreCase.Compare(x, y);
            });
            foreach (string child in Directory.GetDirectories(dir).OrderBy(d => d, StringComparer.OrdinalIgnoreCase))
            {
                string name = System.IO.Path.GetFileName(child);
                if (!name.StartsWith(".") && name != "node_modules") files.AddRange(Files(child));
            }
            return files;
        }

        static bool IsIndex(string file)
        {
            string name = System.IO.Path.GetFileNameWithoutExtension(file).ToLowerInvariant();
            return name == "index" || name == "readme";
        }

        public static string Name(string folder)
        {
            string name = Regex.Replace(folder, @"[\\/*?""<>|:&#%~]", "-").Trim().Trim('.');
            return name.Length > 0 ? name : "docs";
        }
    }
}
