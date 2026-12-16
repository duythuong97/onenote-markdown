using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace OneNoteMarkdown
{
    // Draws the rows that will be published as HTML, so the preview shows what the converter produced.
    public static class Preview
    {
        static readonly XNamespace One = Markdown.One;

        public static string Html(RenderResult doc)
        {
            StringBuilder html = new StringBuilder();
            html.Append("<!DOCTYPE html><html><head><meta http-equiv='X-UA-Compatible' content='IE=edge'><meta charset='utf-8'><style>")
                .Append("body{font-family:Segoe UI,sans-serif;font-size:10.5pt;line-height:1.45;width:620pt;margin:20px auto;color:#222}")
                .Append("h1,h2,h3,h4,h5,h6{color:#1F4E79;margin:4px 0}h1{font-size:18pt}h2{font-size:15pt}h3{font-size:13pt}")
                .Append("table{border-collapse:collapse;width:100%}td{vertical-align:top;padding:3px 6px}table.b td{border:1px solid #CCC}")
                .Append(".sp{height:9pt}.li{display:table}.mark{display:table-cell;width:22px}.body{display:table-cell}.kids{margin-left:22px}")
                .Append("img{max-width:100%}</style></head><body>");
            html.Append("<div style='font-size:20pt'>").Append(Markdown.Escape(doc.Title)).Append("</div><div class='sp'></div>");

            Dictionary<string, int> anchors = new Dictionary<string, int>();
            for (int i = 0; i < doc.Headings.Count; i++) anchors[doc.Headings[i].Slug] = i;
            int heading = 0, number = 0;
            foreach (XElement row in doc.Rows) Row(html, row, ref heading, ref number);
            html.Append("</body></html>");
            html.Replace("href=\"" + Markdown.FileHost, "href=\"#");

            return Regex.Replace(html.ToString(), "href=\"" + Regex.Escape(Markdown.AnchorHost) + "([^\"]*)\"", delegate(Match m)
            {
                int index;
                return anchors.TryGetValue(System.Uri.UnescapeDataString(m.Groups[1].Value), out index) ? "href='#h" + index + "'" : "href='#'";
            });
        }

        static void Row(StringBuilder html, XElement oe, ref int heading, ref int number)
        {
            XElement list = oe.Element(One + "List");
            XElement text = oe.Element(One + "T");
            XElement table = oe.Element(One + "Table");
            XElement image = oe.Element(One + "Image");
            int level = (int?)oe.Attribute("quickStyleIndex") ?? 0;

            if (list == null) number = 0;
            if (list != null)
            {
                bool numbered = list.Element(One + "Number") != null;
                string mark = numbered ? (++number) + "." : "•";
                html.Append("<div class='li'><span class='mark'>").Append(mark).Append("</span><span class='body'>")
                    .Append(text == null ? "" : text.Value).Append("</span></div>");
            }
            else if (level >= 1 && level <= 6 && text != null)
                html.Append("<h" + level + " id='h" + heading++ + "'>").Append(text.Value).Append("</h" + level + ">");
            else if (text != null)
            {
                if (text.Value.Length == 0) html.Append("<div class='sp'></div>");
                else html.Append("<div style='").Append((string)oe.Attribute("style")).Append("'>").Append(text.Value).Append("</div>");
            }

            if (table != null)
            {
                html.Append((string)table.Attribute("bordersVisible") == "true" ? "<table class='b'>" : "<table>");
                foreach (XElement tr in table.Elements(One + "Row"))
                {
                    html.Append("<tr>");
                    foreach (XElement td in tr.Elements(One + "Cell"))
                    {
                        html.Append("<td style='background:").Append((string)td.Attribute("shadingColor") ?? "transparent").Append("'>");
                        int inner = 0;
                        foreach (XElement child in td.Element(One + "OEChildren").Elements()) Row(html, child, ref heading, ref inner);
                        html.Append("</td>");
                    }
                    html.Append("</tr>");
                }
                html.Append("</table>");
            }
            if (image != null)
            {
                double width = (double)image.Element(One + "Size").Attribute("width");
                string format = (string)image.Attribute("format");
                html.Append("<div><img style='width:").Append(width.ToString(CultureInfo.InvariantCulture)).Append("pt' src='data:image/")
                    .Append(format == "jpg" ? "jpeg" : format).Append(";base64,").Append(image.Element(One + "Data").Value).Append("'></div>");
            }

            XElement children = oe.Element(One + "OEChildren");
            if (children != null)
            {
                html.Append(list != null ? "<div class='kids'>" : "<div>");
                int nested = 0;
                foreach (XElement child in children.Elements()) Row(html, child, ref heading, ref nested);
                html.Append("</div>");
            }
        }
    }
}
