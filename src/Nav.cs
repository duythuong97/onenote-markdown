using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;

namespace OneNoteMarkdown
{
    public static class Theme
    {
        public static readonly Color Accent = Color.FromArgb(119, 25, 170);
        public static readonly Color Text = Color.FromArgb(32, 31, 30);
        public static readonly Color Muted = Color.FromArgb(110, 108, 106);
        public static readonly Color Hover = Color.FromArgb(243, 242, 241);
        public static readonly Color Selected = Color.FromArgb(244, 234, 249);
        public static readonly Color Border = Color.FromArgb(225, 223, 221);
    }

    // Flat heading list: indentation shows the level, a bar marks the current entry.
    public class HeadingList : ListBox
    {
        class Entry
        {
            public int Level;
            public string Text;
            public object Value;
            public override string ToString() { return Text; }
        }

        int hover = -1;
        readonly ToolTip tip = new ToolTip();
        public event Action<object> Chosen;

        public HeadingList()
        {
            DrawMode = DrawMode.OwnerDrawFixed;
            BorderStyle = BorderStyle.None;
            IntegralHeight = false;
            ItemHeight = 30;
            BackColor = Color.White;
            DoubleBuffered = true;
        }

        public void Add(int level, string text, object value) { Items.Add(new Entry { Level = level, Text = text, Value = value }); }

        protected override void OnDrawItem(DrawItemEventArgs e)
        {
            if (e.Index < 0) return;
            Entry entry = (Entry)Items[e.Index];
            bool selected = (e.State & DrawItemState.Selected) != 0;
            using (SolidBrush back = new SolidBrush(selected ? Theme.Selected : e.Index == hover ? Theme.Hover : Color.White))
                e.Graphics.FillRectangle(back, e.Bounds);
            if (selected)
                using (SolidBrush bar = new SolidBrush(Theme.Accent))
                    e.Graphics.FillRectangle(bar, e.Bounds.X, e.Bounds.Y + 4, 3, e.Bounds.Height - 8);
            int minimum = int.MaxValue;
            foreach (Entry other in Items) minimum = Math.Min(minimum, other.Level);
            int indent = 14 + (entry.Level - minimum) * 16;
            Rectangle area = new Rectangle(e.Bounds.X + indent, e.Bounds.Y, e.Bounds.Width - indent - 6, e.Bounds.Height);
            using (Font font = new Font(Font, entry.Level == minimum ? FontStyle.Bold : FontStyle.Regular))
                TextRenderer.DrawText(e.Graphics, entry.Text, font, area,
                    selected ? Theme.Accent : entry.Level == minimum ? Theme.Text : Theme.Muted,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int index = IndexFromPoint(e.Location);
            if (index == hover) return;
            hover = index;
            tip.SetToolTip(this, index >= 0 && index < Items.Count ? Items[index].ToString() : "");
            Invalidate();
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            hover = -1;
            Invalidate();
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            int index = IndexFromPoint(e.Location);
            if (index >= 0 && index < Items.Count && Chosen != null) Chosen(((Entry)Items[index]).Value);
        }
    }

    // OneNote has no task panes for add-ins: this window is owned by OneNote and follows its right edge.
    public class NavPanel : Form
    {
        [StructLayout(LayoutKind.Sequential)]
        struct Rect { public int Left, Top, Right, Bottom; }
        [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr window, out Rect rect);
        [DllImport("user32.dll")] static extern bool IsIconic(IntPtr window);
        [DllImport("user32.dll")] static extern bool IsWindow(IntPtr window);
        [DllImport("user32.dll", EntryPoint = "SetWindowLongPtrW")] static extern IntPtr SetOwner64(IntPtr window, int index, IntPtr value);
        [DllImport("user32.dll", EntryPoint = "SetWindowLongW")] static extern IntPtr SetOwner32(IntPtr window, int index, IntPtr value);

        const string SettingsKey = @"Software\OneNoteMarkdown";
        readonly HeadingList list = new HeadingList();
        readonly Label empty = new Label();
        readonly Timer follow = new Timer();
        readonly Timer refresh = new Timer();
        Publisher publisher;
        IntPtr owner;
        string shown = "";

        public NavPanel()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            BackColor = Theme.Border;
            Padding = new Padding(1);
            Font = new Font("Segoe UI", 9.75f);
            Width = 270;

            Panel header = new Panel { Dock = DockStyle.Top, Height = 40, BackColor = Color.White };
            Label title = new Label { Text = "MỤC LỤC", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Padding = new Padding(11, 0, 0, 0),
                ForeColor = Theme.Accent, Font = new Font("Segoe UI Semibold", 9.5f) };
            Label close = new Label { Text = "✕", Dock = DockStyle.Right, Width = 36, TextAlign = ContentAlignment.MiddleCenter,
                ForeColor = Theme.Muted, Cursor = Cursors.Hand };
            close.Click += delegate { Remember(false); Close(); };
            header.Controls.Add(title);
            header.Controls.Add(close);

            list.Dock = DockStyle.Fill;
            list.Chosen += delegate(object value)
            {
                try { publisher.GoTo((NavItem)value); }
                catch (Exception e) { ShowMessage(e.Message); }
            };
            empty.Dock = DockStyle.Fill;
            empty.TextAlign = ContentAlignment.TopLeft;
            empty.Padding = new Padding(14, 8, 14, 8);
            empty.ForeColor = Theme.Muted;
            empty.BackColor = Color.White;

            Controls.Add(list);
            Controls.Add(empty);
            Controls.Add(header);

            follow.Interval = 200;
            follow.Tick += delegate { Follow(); };
            refresh.Interval = 2000;
            refresh.Tick += delegate { Reload(); };
            FormClosed += delegate { follow.Dispose(); refresh.Dispose(); };
        }

        public static bool Wanted
        {
            get
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(SettingsKey))
                    return key == null || !"0".Equals(key.GetValue("ShowNav"));
            }
        }

        public static void Remember(bool visible)
        {
            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(SettingsKey)) key.SetValue("ShowNav", visible ? "1" : "0");
        }

        static IntPtr FindOneNote()
        {
            foreach (Process process in Process.GetProcessesByName("ONENOTE"))
                if (process.MainWindowHandle != IntPtr.Zero) return process.MainWindowHandle;
            return IntPtr.Zero;
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            follow.Start();
            refresh.Start();
            Follow();
            Reload();
        }

        void Follow()
        {
            if (owner == IntPtr.Zero || !IsWindow(owner))
            {
                owner = FindOneNote();
                if (owner != IntPtr.Zero)
                {
                    // GWLP_HWNDPARENT: stay above OneNote only, not above other programs.
                    if (IntPtr.Size == 8) SetOwner64(Handle, -8, owner);
                    else SetOwner32(Handle, -8, owner);
                }
            }
            Rect r;
            if (owner == IntPtr.Zero || IsIconic(owner) || !GetWindowRect(owner, out r)) { Opacity = 0; return; }
            Opacity = 1;
            float scale;
            using (Graphics g = CreateGraphics()) scale = g.DpiY / 96f;
            Rectangle wanted = new Rectangle(r.Right - Width - (int)(24 * scale), r.Top + (int)(170 * scale),
                Width, Math.Max(200, r.Bottom - r.Top - (int)(200 * scale)));
            int fit = 41 + Math.Max(2, list.Items.Count) * list.ItemHeight + 8;
            wanted.Height = Math.Min(wanted.Height, fit);
            if (Bounds != wanted) Bounds = wanted;
        }

        void Reload()
        {
            if (owner == IntPtr.Zero || IsIconic(owner)) return;
            try
            {
                if (publisher == null) publisher = new Publisher(ComOneNote.Connect());
                List<NavItem> items = publisher.Navigation();
                System.Text.StringBuilder signature = new System.Text.StringBuilder("#");
                foreach (NavItem item in items) signature.Append(item.PageId).Append(item.ObjectId).Append(item.Level).Append(item.Text);
                if (signature.ToString() == shown) return;
                shown = signature.ToString();
                list.BeginUpdate();
                list.Items.Clear();
                foreach (NavItem item in items) list.Add(item.Level, item.Text, item);
                list.EndUpdate();
                list.Visible = items.Count > 0;
                empty.Text = "Trang này chưa có heading.";
            }
            catch (Exception e) { ShowMessage(e.Message); }
        }

        void ShowMessage(string message)
        {
            shown = "";
            list.Visible = false;
            empty.Text = message;
        }
    }
}
