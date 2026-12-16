using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace OneNoteMarkdown
{
    // One window: toolbar, heading navigation on the left, live preview of the Markdown file on the right.
    public class ToolForm : Form
    {
        readonly HeadingList fileNav = new HeadingList();
        readonly SplitContainer split = new SplitContainer();
        readonly WebBrowser preview = new WebBrowser();
        readonly ToolStripStatusLabel status = new ToolStripStatusLabel();
        readonly Timer watcher = new Timer();
        Publisher publisher;
        string file;
        DateTime loaded;
        int scroll;

        public ToolForm()
        {
            Text = "Markdown → OneNote";
            Font = new Font("Segoe UI", 10f);
            ClientSize = new Size(1150, 760);
            StartPosition = FormStartPosition.CenterScreen;
            AllowDrop = true;

            BackColor = Color.White;
            ToolStrip bar = new ToolStrip();
            bar.GripStyle = ToolStripGripStyle.Hidden;
            bar.RenderMode = ToolStripRenderMode.System;
            bar.BackColor = Color.White;
            bar.Padding = new Padding(10, 8, 10, 8);
            Command(bar, "Mở file .md", delegate { OpenFile(); });
            ToolStripButton publish = Command(bar, "Import file", PublishFile);
            publish.ForeColor = Theme.Accent;
            publish.Font = new Font(Font, FontStyle.Bold);
            Command(bar, "Import folder", PublishFolder);
            bar.Items.Add(new ToolStripSeparator());
            Command(bar, "Cập nhật từ file", UpdatePage);
            Command(bar, "Export ra file .md", ExportPage);

            fileNav.Dock = DockStyle.Fill;
            fileNav.Chosen += delegate(object id) { ScrollPreview((string)id); };

            preview.Dock = DockStyle.Fill;
            preview.ScriptErrorsSuppressed = true;
            preview.AllowWebBrowserDrop = false;
            preview.Navigating += OnNavigating;
            preview.DocumentCompleted += delegate
            {
                if (preview.Document != null && preview.Document.Window != null) preview.Document.Window.ScrollTo(0, scroll);
            };

            split.Dock = DockStyle.Fill;
            split.FixedPanel = FixedPanel.Panel1;
            split.Panel1.Controls.Add(fileNav);
            split.Panel1.Padding = new Padding(4, 8, 4, 8);
            split.SplitterWidth = 1;
            split.BackColor = Theme.Border;
            split.Panel1.BackColor = Color.White;
            split.Panel2.Controls.Add(preview);

            StatusStrip strip = new StatusStrip();
            strip.Items.Add(status);
            status.Text = "Kéo thả file .md vào cửa sổ để xem trước.";

            Controls.Add(split);
            Controls.Add(strip);
            Controls.Add(bar);
            split.SplitterDistance = 270;

            DragEnter += delegate(object s, DragEventArgs e)
            {
                e.Effect = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
            };
            DragDrop += delegate(object s, DragEventArgs e)
            {
                string[] dropped = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (dropped.Length == 0) return;
                if (Directory.Exists(dropped[0])) PublishFolder(dropped[0]);
                else LoadFile(dropped[0]);
            };

            // Reload the preview when the editor saves the file.
            watcher.Interval = 1000;
            watcher.Tick += delegate
            {
                if (file != null && File.Exists(file) && File.GetLastWriteTimeUtc(file) != loaded) LoadFile(file);
            };
            watcher.Start();
            FormClosed += delegate { watcher.Dispose(); };
        }

        static ToolStripButton Command(ToolStrip bar, string text, Action action)
        {
            ToolStripButton button = new ToolStripButton(text);
            button.DisplayStyle = ToolStripItemDisplayStyle.Text;
            button.Padding = new Padding(8, 3, 8, 3);
            button.Click += delegate { action(); };
            bar.Items.Add(button);
            return button;
        }

        Publisher Publisher
        {
            get
            {
                if (publisher == null) publisher = new Publisher(ComOneNote.Connect());
                return publisher;
            }
        }

        public bool OpenFile()
        {
            using (OpenFileDialog dialog = new OpenFileDialog())
            {
                dialog.Filter = "Markdown (*.md)|*.md|Tất cả file (*.*)|*.*";
                if (dialog.ShowDialog(this) != DialogResult.OK) return false;
                LoadFile(dialog.FileName);
                return true;
            }
        }

        void LoadFile(string path)
        {
            try
            {
                string full = Path.GetFullPath(path);
                DateTime written = File.GetLastWriteTimeUtc(full);
                string text = File.ReadAllText(full, Encoding.UTF8);
                RenderResult doc = Markdown.Render(text, Path.GetDirectoryName(full), Path.GetFileNameWithoutExtension(full));
                scroll = full == file && preview.Document != null && preview.Document.Body != null
                    ? preview.Document.GetElementsByTagName("HTML")[0].ScrollTop : 0;
                file = full;
                loaded = written;
                preview.DocumentText = Preview.Html(doc);
                FillFileNav(doc);
                status.Text = "Xem trước: " + full;
            }
            // The editor may still be writing; the timer tries again.
            catch (Exception e) { status.Text = e.Message; }
        }

        void FillFileNav(RenderResult doc)
        {
            fileNav.BeginUpdate();
            fileNav.Items.Clear();
            for (int i = 0; i < doc.Headings.Count; i++) fileNav.Add(doc.Headings[i].Level, doc.Headings[i].Text, "h" + i);
            fileNav.EndUpdate();
        }

        void ScrollPreview(string id)
        {
            if (preview.Document == null) return;
            HtmlElement target = preview.Document.GetElementById(id);
            if (target != null) target.ScrollIntoView(true);
        }

        // The preview never leaves the document: anchors scroll, web links open in the default browser.
        void OnNavigating(object sender, WebBrowserNavigatingEventArgs e)
        {
            string url = e.Url.ToString();
            if (url == "about:blank") return;
            e.Cancel = true;
            if (e.Url.Fragment.Length > 1) ScrollPreview(e.Url.Fragment.Substring(1));
            else if (e.Url.Scheme == "http" || e.Url.Scheme == "https") Process.Start(url);
        }

        void Run(string busy, Func<string> work)
        {
            status.Text = busy;
            Cursor = Cursors.WaitCursor;
            Enabled = false;
            Update();
            try { status.Text = work(); }
            catch (Exception e)
            {
                status.Text = "Có lỗi.";
                MessageBox.Show(this, e.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                Enabled = true;
                Cursor = Cursors.Default;
            }
        }

        // The chosen section id (or notebook id for a folder), null when cancelled.
        string Ask(string title, string source, bool chooseSection)
        {
            List<Place> places = null;
            Run("Đang đọc danh sách notebook…", delegate
            {
                places = Publisher.Places();
                return "";
            });
            if (places == null) return null;
            using (TargetDialog dialog = new TargetDialog(places, title, source, chooseSection))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return null;
                return chooseSection ? dialog.SectionId : dialog.NotebookId;
            }
        }

        public void PublishFile()
        {
            if (file == null) OpenFile();
            if (file == null) return;
            string section = Ask("Import file", "File: " + Path.GetFileName(file), true);
            if (section == null) return;
            Run("Đang import…", delegate
            {
                string page = Publisher.PublishFile(file, section);
                return "Đã import " + Path.GetFileName(file) + " vào " + Publisher.Location(page) + ".";
            });
        }

        // The ribbon button: pick a file, then choose where it goes.
        public void PickAndImport()
        {
            if (OpenFile()) PublishFile();
        }

        public void PublishFolder()
        {
            using (FolderBrowserDialog dialog = new FolderBrowserDialog())
            {
                dialog.Description = "Chọn thư mục chứa các file .md";
                if (dialog.ShowDialog(this) == DialogResult.OK) PublishFolder(dialog.SelectedPath);
            }
        }

        void PublishFolder(string folder)
        {
            string notebook = Ask("Import folder", "Folder: " + folder, false);
            if (notebook == null) return;
            Run("Đang import folder…", delegate
            {
                int count;
                List<string> errors = Publisher.PublishFolder(folder, out count, notebook);
                if (errors.Count > 0) MessageBox.Show(this, string.Join("\n", errors.ToArray()), "Cần xem lại");
                return "Đã import " + count + " file, lỗi " + errors.Count + ".";
            });
        }

        public void UpdatePage()
        {
            Run("Đang cập nhật…", delegate
            {
                Publisher.UpdateCurrent();
                return "Đã cập nhật trang.";
            });
        }

        public void ExportPage()
        {
            using (SaveFileDialog dialog = new SaveFileDialog())
            {
                dialog.Filter = "Markdown (*.md)|*.md";
                try
                {
                    string name = Publisher.CurrentPageTitle();
                    foreach (char c in Path.GetInvalidFileNameChars()) name = name.Replace(c, '-');
                    dialog.FileName = name + ".md";
                }
                catch (Exception e) { status.Text = e.Message; }
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                Run("Đang export…", delegate
                {
                    Publisher.ExportCurrent(dialog.FileName);
                    return "Đã export: " + dialog.FileName;
                });
            }
        }
    }

    // Entry point for run.ps1, which needs no registration.
    public static class Program
    {
        public static void Run()
        {
            Application.EnableVisualStyles();
            using (ToolForm form = new ToolForm()) Application.Run(form);
        }
    }
}
