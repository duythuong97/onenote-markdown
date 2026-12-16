using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace OneNoteMarkdown
{
    // Asks where to import: a notebook, and for a single file also a section.
    public class TargetDialog : Form
    {
        readonly ComboBox notebooks = Choice();
        readonly ComboBox sections = Choice();
        readonly Button ok = new Button();

        public string NotebookId { get { return ((Place)notebooks.SelectedItem).Id; } }
        public string SectionId { get { return ((Place)sections.SelectedItem).Id; } }

        public TargetDialog(List<Place> places, string title, string source, bool chooseSection)
        {
            Text = title;
            Font = new Font("Segoe UI", 10f);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = MinimizeBox = false;
            ShowInTaskbar = false;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;

            TableLayoutPanel table = new TableLayoutPanel { AutoSize = true, ColumnCount = 1, Padding = new Padding(14) };
            table.Controls.Add(Caption(source, Theme.Text));
            table.Controls.Add(Caption("Notebook", Theme.Muted));
            table.Controls.Add(notebooks);
            if (chooseSection)
            {
                table.Controls.Add(Caption("Section", Theme.Muted));
                table.Controls.Add(sections);
            }
            table.Controls.Add(Caption(chooseSection
                ? "File đã import vào notebook này rồi thì trang cũ được cập nhật tại chỗ."
                : "Mỗi thư mục thành section, mỗi file thành trang, mỗi heading H1/H2 thành trang con.", Theme.Muted));

            ok.Text = "Import";
            ok.DialogResult = DialogResult.OK;
            Button cancel = new Button { Text = "Huỷ", DialogResult = DialogResult.Cancel };
            ok.AutoSize = cancel.AutoSize = true;
            FlowLayoutPanel buttons = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Fill };
            buttons.Controls.Add(cancel);
            buttons.Controls.Add(ok);
            table.Controls.Add(buttons);
            Controls.Add(table);
            AcceptButton = ok;
            CancelButton = cancel;

            // A folder needs a real notebook for its sections; a file needs a section to go into.
            foreach (Place place in places.Where(p => chooseSection ? p.Sections.Count > 0 : p.IsNotebook)) notebooks.Items.Add(place);
            notebooks.SelectedIndexChanged += delegate
            {
                sections.Items.Clear();
                Place notebook = (Place)notebooks.SelectedItem;
                foreach (Place section in notebook.Sections) sections.Items.Add(section);
                Select(sections);
            };
            Select(notebooks);
            ok.Enabled = notebooks.Items.Count > 0;
        }

        // The one on screen in OneNote, otherwise the first.
        static void Select(ComboBox box)
        {
            if (box.Items.Count == 0) return;
            Place current = box.Items.Cast<Place>().FirstOrDefault(p => p.Current);
            box.SelectedIndex = current == null ? 0 : box.Items.IndexOf(current);
        }

        static ComboBox Choice() { return new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 420 }; }

        static Label Caption(string text, Color color)
        {
            return new Label { Text = text, AutoSize = true, ForeColor = color, MaximumSize = new Size(420, 0), Margin = new Padding(3, 8, 3, 3) };
        }
    }
}
