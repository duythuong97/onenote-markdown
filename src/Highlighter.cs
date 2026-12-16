using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace OneNoteMarkdown
{
    // Small token colouring: comments, strings, numbers, keywords.
    public static class Highlighter
    {
        const string Keywords = "abstract and as async await base begin bool break by case catch class const continue create " +
            "declare def default delete do double elif else elsif end enum except export extends false final finally float for " +
            "foreach from func function group having if implements import in inner insert int interface into is join lambda left " +
            "let long namespace new nil not null on or order override package param private protected public raise readonly return " +
            "select self static string struct super switch table then this throw throws true try type typeof update using values " +
            "var view void when where while with yield None True False";

        static readonly HashSet<string> Words = new HashSet<string>(Keywords.Split(' '), StringComparer.Ordinal);

        public static List<string> Lines(string code, string language)
        {
            string lang = language.ToLowerInvariant();
            bool sql = lang == "sql" || lang == "plsql";
            string comment = null;
            if (Regex.IsMatch(lang, "^(py|python|sh|bash|shell|yaml|yml|toml|ps1|powershell|ruby|rb|dockerfile|ini|conf|r)$"))
                comment = @"#[^\n]*";
            else if (sql) comment = @"--[^\n]*|/\*[\s\S]*?\*/";
            else if (Regex.IsMatch(lang, "^(c|cpp|c\\+\\+|cs|csharp|c#|java|js|javascript|ts|typescript|jsx|tsx|go|rust|rs|php|kotlin|swift|scala|jsonc)$"))
                comment = @"//[^\n]*|/\*[\s\S]*?\*/";

            List<string> lines = new List<string>();
            StringBuilder line = new StringBuilder();
            // Plain text and unknown languages stay uncoloured.
            if (comment == null && lang != "json") Append(lines, line, code, null);
            else
            {
                Regex token = new Regex("(?<c>" + (comment ?? "(?!)") + ")|(?<s>\"(\\\\.|[^\"\\\\\\n])*\"|'(\\\\.|[^'\\\\\\n])*')" +
                    "|(?<n>\\b\\d+(\\.\\d+)?\\b)|(?<w>\\b[A-Za-z_]\\w*\\b)");
                int at = 0;
                foreach (Match m in token.Matches(code))
                {
                    string color = null;
                    if (m.Groups["c"].Success) color = "#6A737D";
                    else if (m.Groups["s"].Success) color = "#0A7B35";
                    else if (m.Groups["n"].Success) color = "#B35C00";
                    else if (Words.Contains(sql ? m.Value.ToLowerInvariant() : m.Value)) color = "#0550AE";
                    if (color == null) continue;
                    Append(lines, line, code.Substring(at, m.Index - at), null);
                    Append(lines, line, m.Value, color);
                    at = m.Index + m.Length;
                }
                Append(lines, line, code.Substring(at), null);
            }
            lines.Add(line.ToString());
            return lines;
        }

        static void Append(List<string> lines, StringBuilder line, string text, string color)
        {
            string[] parts = text.Split('\n');
            for (int i = 0; i < parts.Length; i++)
            {
                if (i > 0) { lines.Add(line.ToString()); line.Length = 0; }
                if (parts[i].Length == 0) continue;
                // OneNote collapses plain spaces the way HTML does.
                string html = Markdown.Escape(parts[i]).Replace(" ", "&nbsp;");
                if (color != null) line.Append("<span style='color:").Append(color).Append("'>").Append(html).Append("</span>");
                else line.Append(html);
            }
        }
    }
}
