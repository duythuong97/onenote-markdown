using System;
using System.Drawing;
using System.Windows.Forms;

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
}
