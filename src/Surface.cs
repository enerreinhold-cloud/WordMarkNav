using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Drawing.Text;
using System.Runtime.InteropServices;
using F = System.Windows.Forms;

// Coordinates from UI Automation are physical desktop pixels. This class owns
// only the decoration and the extra tab; the underlying tree stays in Word.
internal sealed class Surface : IDisposable
{
    static readonly Color[] Swatches = {
        Color.Transparent, Color.Black, Color.Blue, Color.Cyan, Color.Lime, Color.Magenta, Color.Red,
        Color.Yellow, Color.White, Color.Navy, Color.Teal, Color.Green, Color.Purple,
        Color.Maroon, Color.Olive, Color.Gray, Color.Silver
    };
    static readonly string[] Captions = { "标题", "页面", "结果" };
    static readonly Mark[] Empty = new Mark[0];
    static Color Swatch(int index) { return index > 0 && index < Swatches.Length ? Swatches[index] : Color.Gray; }
    public static int Scale(int n, int dpi) { return Geo.Px(n, dpi); }
    public static int RowHeight(int dpi) { return Scale(23, dpi); }
    int Px(int n) { return Scale(n, dpi); }

    // Owned, non-activating windows. Only the tab and list handle clicks.
    sealed class Owner : F.IWin32Window
    {
        public IntPtr Handle { get; private set; }
        internal Owner(IntPtr hwnd) { Handle = hwnd; }
    }
    sealed class Layer : F.Form
    {
        readonly bool pass;
        readonly Owner owner;
        internal Action<Graphics> Draw;
        internal Action<int> Wheel;
        internal Layer(Owner parent, string name, bool transparent = false)
        {
            owner = parent;
            pass = transparent;
            Text = "YellowNav." + name;
            ShowInTaskbar = false;
            AutoScaleMode = F.AutoScaleMode.None;
            FormBorderStyle = F.FormBorderStyle.None;
            StartPosition = F.FormStartPosition.Manual;
            SetStyle(F.ControlStyles.Selectable, false);
            DoubleBuffered = !pass;
            if (!pass) Cursor = F.Cursors.Hand;
        }
        protected override F.CreateParams CreateParams
        {
            get
            {
                var cp = base.CreateParams;
                cp.ExStyle |= 0x08000080; // NOACTIVATE | TOOLWINDOW
                if (pass) cp.ExStyle |= 0x00080020; // LAYERED | TRANSPARENT
                return cp;
            }
        }
        protected override bool ShowWithoutActivation { get { return true; } }
        protected override void WndProc(ref F.Message m)
        {
            if (m.Msg == 0x21) { m.Result = (IntPtr)3; return; } // MA_NOACTIVATE
            if (m.Msg == 0x84 && pass) { m.Result = (IntPtr)(-1); return; }
            if (m.Msg == 0x2E0) { m.Result = IntPtr.Zero; return; } // WM_DPICHANGED: geometry follows Word
            if (m.Msg == 0x20A && Wheel != null)
            {
                Wheel(unchecked((short)(m.WParam.ToInt64() >> 16)));
                m.Result = IntPtr.Zero;
                return;
            }
            base.WndProc(ref m);
        }
        protected override void OnPaint(F.PaintEventArgs e)
        {
            if (!pass && Draw != null) Draw(e.Graphics);
        }
        internal void Place(Rectangle bounds)
        {
            if (bounds.Width <= 0 || bounds.Height <= 0) { Conceal(); return; }
            if (Bounds != bounds) Bounds = bounds;
            if (!Visible) Show(owner);
        }
        internal void Conceal() { if (!IsDisposed && Visible) Hide(); }
        internal bool IsMine(IntPtr h) { return IsHandleCreated && Handle == h; }
    }

    // One click-through window for all highlights. Its bitmap is a persistent
    // top-down 32-bit DIB. Present changes in one call, never per title HWND.
    sealed class Canvas : IDisposable
    {
        [StructLayout(LayoutKind.Sequential)]
        struct Header
        {
            public uint Size;
            public int Width, Height;
            public ushort Planes, Bpp;
            public uint Compression, Bytes;
            public int Xppm, Yppm;
            public uint Used, Important;
        }
        [StructLayout(LayoutKind.Sequential, Pack = 1)]
        struct Blend { public byte Mode, Flags, Opacity, Alpha; }
        [DllImport("user32.dll", SetLastError = true)]
        static extern bool UpdateLayeredWindow(IntPtr hwnd, IntPtr dest, ref Point spot, ref Size size,
            IntPtr src, ref Point origin, uint key, ref Blend blend, uint flags);
        [DllImport("gdi32.dll")] static extern IntPtr CreateCompatibleDC(IntPtr src);
        [DllImport("gdi32.dll")] static extern bool DeleteDC(IntPtr dc);
        [DllImport("gdi32.dll")] static extern bool DeleteObject(IntPtr obj);
        [DllImport("gdi32.dll")] static extern IntPtr SelectObject(IntPtr dc, IntPtr obj);
        [DllImport("gdi32.dll")] static extern IntPtr CreateDIBSection(IntPtr dc, ref Header info, uint usage,
            out IntPtr bits, IntPtr section, uint offset);
        struct Patch
        {
            internal Rectangle Box;
            internal int Pixel;
        }
        readonly List<Patch> shapes = new List<Patch>();
        int count;
        bool changed;
        IntPtr dc, bitmap, old, pixels;
        Size dimensions;
        Rectangle area;
        int[] buffer;

        public void Begin(Rectangle viewport)
        {
            area = viewport;
            count = 0;
            changed = dimensions != area.Size;
        }
        public void Fill(Rectangle r, Color c, int a)
        {
            r.Intersect(area);
            if (r.Width <= 0 || r.Height <= 0) return;
            r.Offset(-area.X, -area.Y);
            int pixel = (a << 24) | (c.R * a / 255 << 16) | (c.G * a / 255 << 8) | (c.B * a / 255);
            if (count == shapes.Count) shapes.Add(new Patch());
            if (shapes[count].Box != r || shapes[count].Pixel != pixel)
            {
                changed = true;
                shapes[count] = new Patch { Box = r, Pixel = pixel };
            }
            count++;
        }
        void Allocate(Size size)
        {
            Dispose();
            dc = CreateCompatibleDC(IntPtr.Zero);
            if (dc == IntPtr.Zero) throw new Win32Exception();
            var header = new Header { Size = 40, Width = size.Width, Height = -size.Height, Planes = 1, Bpp = 32 };
            bitmap = CreateDIBSection(dc, ref header, 0, out pixels, IntPtr.Zero, 0);
            if (bitmap == IntPtr.Zero || pixels == IntPtr.Zero) throw new Win32Exception();
            old = SelectObject(dc, bitmap);
            if (old == IntPtr.Zero || old == (IntPtr)(-1)) throw new Win32Exception();
            buffer = new int[checked(size.Width * size.Height)];
            dimensions = size;
        }
        public void Present(Layer ink)
        {
            if (count < shapes.Count)
            {
                shapes.RemoveRange(count, shapes.Count - count);
                changed = true;
            }
            if (count == 0 || (long)area.Width * area.Height > 16000000)
            {
                ink.Conceal();
                return;
            }
            if (!changed && ink.Visible)
            {
                if (ink.Bounds != area) ink.Place(area);
                return;
            }
            if (dimensions != area.Size) Allocate(area.Size);
            Array.Clear(buffer, 0, buffer.Length);
            foreach (var shape in shapes)
            {
                Rectangle box = shape.Box;
                int origin = box.Top * area.Width + box.Left;
                for (int x = 0; x < box.Width; x++) buffer[origin + x] = shape.Pixel;
                for (int y = 1; y < box.Height; y++)
                    Array.Copy(buffer, origin, buffer, origin + y * area.Width, box.Width);
            }
            Marshal.Copy(buffer, 0, pixels, buffer.Length);
            var pt = area.Location;
            var source = Point.Empty;
            var size = area.Size;
            var alpha = new Blend { Opacity = 255, Alpha = 1 };
            if (!ink.Visible) ink.Place(area);
            if (!UpdateLayeredWindow(ink.Handle, IntPtr.Zero, ref pt, ref size, dc, ref source, 0, ref alpha, 2))
            {
                int code = Marshal.GetLastWin32Error();
                ink.Conceal();
                throw new Win32Exception(code);
            }
        }
        public void Dispose()
        {
            if (old != IntPtr.Zero && old != (IntPtr)(-1)) SelectObject(dc, old);
            if (bitmap != IntPtr.Zero) DeleteObject(bitmap);
            if (dc != IntPtr.Zero) DeleteDC(dc);
            bitmap = old = pixels = dc = IntPtr.Zero;
            buffer = null;
            dimensions = Size.Empty;
        }
    }

    // A list row points at the immutable scan snapshot. Never locate a target
    // by its preview text: two occurrences can have the same color and text.
    struct Entry
    {
        internal readonly Mark Group;
        internal readonly HighlightSpan Span;
        internal Entry(Mark group, HighlightSpan span = null) { Group = group; Span = span; }
        internal string Text { get { return Span == null ? Group.Text : Span.Text; } }
    }
    readonly List<Entry> entries = new List<Entry>();
    readonly HashSet<int> expanded = new HashSet<int>();
    HighlightSpan selected;
    readonly Action<Mark,HighlightSpan> jump;
    readonly Action refresh;
    Action<bool> sectionsChanged;
    bool includeSections;
    const int SectionHover = -2;
    readonly Func<IntPtr> foreground;
    readonly Dictionary<int, Mark> byStart = new Dictionary<int, Mark>();
    readonly Canvas canvas = new Canvas();
    Owner owner;
    Layer tab, list, back, ink;
    View view;
    Mark[] marks = Empty;
    bool disposed, dark, done, dragging;
    string status = "";
    int dpi, row, hover = -1, top, dragDy, wheelDelta;
    Font normal, bold, small;
    F.ToolTip tip;
    Color paper, text, muted, accent, hoverBg, border;
    public bool Opened { get; private set; }
    public Surface(Action<Mark,HighlightSpan> jump, Action refresh) : this(jump, refresh, Desktop.GetForegroundWindow) { }
    internal Surface(Action<Mark,HighlightSpan> jump, Action refresh, Func<IntPtr> foreground)
    {
        this.jump = jump;
        this.refresh = refresh;
        this.foreground = foreground;
    }
    // The controller keeps this setting in sync with Word's ribbon and the tray.
    public void ConfigureSections(bool enabled, Action<bool> changed)
    {
        if (disposed) return;
        includeSections = enabled;
        sectionsChanged = changed;
        if (list != null && !list.IsDisposed)
        {
            if (changed == null && hover == SectionHover) Hover(-1);
            list.Invalidate();
        }
    }
    public bool Owns(IntPtr hwnd)
    {
        return hwnd != IntPtr.Zero && tab != null && (tab.IsMine(hwnd) || list.IsMine(hwnd) ||
               back.IsMine(hwnd) || ink.IsMine(hwnd));
    }
    void CreateWindows(IntPtr word)
    {
        ReleaseWindows();
        owner = new Owner(word);
        tab = new Layer(owner, "Tab");
        list = new Layer(owner, "List");
        back = new Layer(owner, "Back");
        ink = new Layer(owner, "Ink", true);
        tab.AccessibleName = "标注";
        list.AccessibleName = "按章节展开标注，单击高亮摘要定位原文";
        tip = new F.ToolTip { ShowAlways = true, InitialDelay = 380, ReshowDelay = 150, AutoPopDelay = 18000, UseAnimation = false };
        tab.Draw = g => DrawTab(g, tab, "标注", Opened);
        back.Draw = g => DrawTab(g, back, Captions[view.Active], false);
        list.Draw = DrawList;
        tab.MouseClick += (s, e) => {
            if (e.Button == F.MouseButtons.Left) Switch(!Opened);
            else if (e.Button == F.MouseButtons.Right) refresh();
        };
        back.MouseClick += (s, e) => { if (e.Button == F.MouseButtons.Left) Switch(false); };
        list.Wheel = Scroll;
        list.MouseDown += ListDown;
        list.MouseUp += (s, e) => { if (dragging) { dragging = false; list.Capture = false; } };
        list.MouseCaptureChanged += (s, e) => { if (!list.Capture) dragging = false; };
        list.MouseMove += ListMove;
        list.MouseLeave += (s, e) => Hover(-1);
        expanded.Clear();
        entries.Clear();
        selected = null;
        hover = -1;
        top = wheelDelta = 0;
        Opened = dragging = false;
    }
    void Theme(int newDpi, bool isDark)
    {
        if (newDpi != dpi)
        {
            DisposeFonts();
            dpi = newDpi;
            row = RowHeight(dpi);
            normal = new Font("Microsoft YaHei UI", 12f * dpi / 96, FontStyle.Regular, GraphicsUnit.Pixel);
            bold = new Font(normal, FontStyle.Bold);
            small = new Font(normal.FontFamily, 11f * dpi / 96, FontStyle.Regular, GraphicsUnit.Pixel);
        }
        dark = isDark;
        paper = dark ? Color.FromArgb(45,45,45) : Color.FromArgb(251,251,251);
        text = dark ? Color.FromArgb(241,241,241) : Color.FromArgb(68,68,68);
        muted = dark ? Color.FromArgb(196,196,196) : Color.FromArgb(99,99,99);
        border = dark ? Color.FromArgb(77,77,77) : Color.FromArgb(225,225,225);
        hoverBg = dark ? Color.FromArgb(71,71,71) : Color.FromArgb(226,236,248);
        accent = dark ? Color.FromArgb(153,195,251) : Color.FromArgb(25,78,155);
        tab.BackColor = list.BackColor = back.BackColor = paper;
    }
    // Preserve expansion across edits before a heading. Offset alone is not
    // sufficient when two different headings move to the same old position.
    static Dictionary<string,Mark> UniqueHeadings(Mark[] source)
    {
        var unique = new Dictionary<string,Mark>(StringComparer.Ordinal);
        foreach (var item in source)
            if (!string.IsNullOrEmpty(item.Text))
                unique[item.Text] = unique.ContainsKey(item.Text) ? null : item;
        return unique;
    }
    void ReplaceEntries(Mark[] items)
    {
        var anchor = top < entries.Count ? entries[top] : default(Entry);
        int relativeStart = anchor.Span == null ? -1 : anchor.Span.Start - anchor.Group.Start;
        var previous = marks;
        marks = items;
        byStart.Clear();
        foreach (var item in marks) byStart[item.Start] = item;
        if (expanded.Count > 0 || top > 0)
        {
            // Prefer an unchanged position. A unique name also lets us follow
            // a moved chapter without guessing among duplicate titles.
            Dictionary<string,Mark> oldNames = null, newNames = null;
            var keep = new HashSet<int>();
            foreach (var old in previous)
            {
                if (!expanded.Contains(old.Start) && anchor.Group != old) continue;
                Mark current;
                if (!byStart.TryGetValue(old.Start,out current) || current.Text != old.Text)
                {
                    if (oldNames == null)
                    {
                        oldNames = UniqueHeadings(previous);
                        newNames = UniqueHeadings(items);
                    }
                    if (string.IsNullOrEmpty(old.Text) || oldNames[old.Text] == null ||
                        !newNames.TryGetValue(old.Text,out current) || current == null) continue;
                }
                if (expanded.Contains(old.Start)) keep.Add(current.Start);
                if (old == anchor.Group) anchor = new Entry(current,anchor.Span);
            }
            expanded.Clear();
            expanded.UnionWith(keep);
        }
        BuildEntries();
        if (top > 0 && anchor.Group != null)
        {
            int group = entries.FindIndex(x => x.Group == anchor.Group);
            if (group >= 0)
            {
                top = group;
                if (anchor.Span != null)
                    for (int i = group+1; i < entries.Count && entries[i].Group == anchor.Group; i++)
                    {
                        if (entries[i].Span.Start - anchor.Group.Start > relativeStart) break;
                        top = i;
                    }
            }
        }
        Hover(-1);
    }
    void BuildEntries()
    {
        entries.Clear();
        HighlightSpan keep = null;
        foreach (var item in marks)
        {
            entries.Add(new Entry(item));
            if (item.Spans == null || !expanded.Contains(item.Start)) continue;
            foreach (var span in item.Spans)
            {
                entries.Add(new Entry(item,span));
                if (selected != null && span.Start == selected.Start && span.Text == selected.Text) keep = span;
            }
        }
        selected = keep;
    }
    public void Update(View v, Mark[] items, bool complete, string message)
    {
        if (disposed) return;
        if (v == null || v.Word == IntPtr.Zero || v.Tabs == null || v.Tabs.Length < 3 || v.Active < 0 || v.Active > 2)
        {
            Hide();
            return;
        }
        if (foreground() != v.Word || Desktop.IsIconic(v.Word)) { Hide(); return; }
        bool first = owner == null || owner.Handle != v.Word || tab.IsDisposed || back.IsDisposed || list.IsDisposed || ink.IsDisposed;
        if (first) CreateWindows(v.Word);
        int newDpi = v.Dpi >= 72 && v.Dpi <= 768 ? v.Dpi : 96;
        bool style = first || newDpi != dpi || v.Dark != dark;
        if (style) Theme(newDpi, v.Dark);
        bool tabChange = view == null || view.Active != v.Active;
        bool sizeChange = view == null || view.Items.Size != v.Items.Size;
        if (tabChange || v.Tab.Width < 1 || v.Items.Height < row) Opened = false;
        items = items ?? Empty;
        message = message ?? "";
        bool indexChange = !Object.ReferenceEquals(marks, items) || first;
        if (indexChange) ReplaceEntries(items);
        bool redraw = style || indexChange || tabChange || sizeChange || complete != done || message != status;
        view = v;
        done = complete;
        status = message;
        Present(redraw);
    }
    public void OpenList()
    {
        if (!Opened) Switch(true);
    }
    void Switch(bool open)
    {
        if (disposed || view == null || !tab.Visible || foreground() != owner.Handle) return;
        Opened = open && view.Items.Height >= row;
        Hover(-1);
        Present(true);
    }
    void Present(bool redraw)
    {
        tab.Place(view.Tab);
        if (redraw) tab.Invalidate();
        if (Opened)
        {
            ink.Conceal();
            back.Place(view.Tabs[view.Active]);
            list.Place(view.Items);
            top = Math.Min(top, MaxTop);
            if (redraw) { back.Invalidate(); list.Invalidate(); }
        }
        else
        {
            list.Conceal();
            back.Conceal();
            if (view.Active == 0) DrawNativeMarks();
            else ink.Conceal();
        }
    }
    void DrawNativeMarks()
    {
        canvas.Begin(view.Items);
        foreach (var pair in view.Rows)
        {
            Mark mark;
            if (!byStart.TryGetValue(pair.Key, out mark) || mark.Colors == null || mark.Colors.Length == 0) continue;
            var box = pair.Value;
            int pad = Math.Min(Px(1), Math.Max(0, box.Height / 4));
            box.Inflate(0,-pad);
            if (mark.Colors.Length == 1)
            {
                var c = Swatch(mark.Colors[0]);
                canvas.Fill(box, c, dark ? 48 : 58);
                canvas.Fill(new Rectangle(box.X, box.Y, Px(3), box.Height), c, 255);
            }
            else
            {
                int spacing = Px(5), width = Px(4), n = mark.Colors.Length;
                // Stay clear of the native expand triangle and all title text.
                int disclosure = Px(15);
                if (disclosure + spacing * n <= box.Left - view.Items.Left && spacing * n <= Px(12))
                {
                    int inset = Math.Min(Px(2), box.Height / 4);
                    for (int j = 0; j < n; j++)
                        canvas.Fill(new Rectangle(box.X - disclosure - (n-j)*spacing, box.Y+inset, width, box.Height - 2*inset), Swatch(mark.Colors[j]),255);
                }
                else
                {
                    int segment = Math.Max(1, Math.Min(Px(16), box.Width / n));
                    int h = Math.Min(Px(3),box.Height);
                    for (int j = 0; j < n; j++)
                        canvas.Fill(new Rectangle(box.X + segment*j, box.Bottom - h, Math.Max(1,segment-1),h),Swatch(mark.Colors[j]),255);
                }
            }
        }
        canvas.Present(ink);
    }
    static void Label(Graphics g, string value, Font font, Rectangle bounds, Color color)
    {
        if (bounds.Width < 1 || bounds.Height < 1 || string.IsNullOrEmpty(value)) return;
        g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
        using (var fmt = new StringFormat(StringFormat.GenericTypographic))
        using (var brush = new SolidBrush(color))
        {
            fmt.FormatFlags = StringFormatFlags.NoWrap;
            fmt.Trimming = StringTrimming.EllipsisCharacter;
            fmt.LineAlignment = StringAlignment.Center;
            g.DrawString(value, font, brush, bounds, fmt);
        }
    }
    void DrawTab(Graphics g, Layer layer, string caption, bool active)
    {
        int width = Px(26);
        int left = layer == back && view.Active == 0 ? 0 : Math.Max(0, Math.Min(Px(13),layer.Width-width));
        var r = new Rectangle(left,-Px(2),layer.Width-left,layer.Height-Px(1));
        Label(g,caption,active ? bold : normal,r,active ? accent : text);
        if (active)
            using (var brush = new SolidBrush(accent))
                g.FillRectangle(brush,left,layer.Height-Px(2),width,Px(2));
    }
    int Footer { get { return list.Height >= 3*row ? Px(25) : 0; } }
    int Page { get { return Math.Max(1,(list.Height-Footer)/row); } }
    int MaxTop { get { return Math.Max(0, entries.Count-Page); } }
    Rectangle Track
    {
        get { return MaxTop == 0 ? Rectangle.Empty : new Rectangle(list.Width-Px(12), 0, Px(12),list.Height-Footer); }
    }
    Rectangle Thumb
    {
        get
        {
            var t = Track;
            if (t.IsEmpty) return t;
            int height = Math.Min(t.Height, Math.Max(Px(18),(int)((long)t.Height*Page/entries.Count)));
            return new Rectangle(t.X, (int)((long)(t.Height-height)*top/MaxTop), t.Width,height);
        }
    }
    Rectangle RefreshBox { get { return new Rectangle(list.Width-Px(39), list.Height-Footer, Px(39), Footer); } }
    Rectangle SectionBox
    {
        get
        {
            if (sectionsChanged == null || Footer == 0) return Rectangle.Empty;
            return new Rectangle(0,list.Height-Footer,Math.Max(0,Math.Min(Px(106),RefreshBox.X)),Footer);
        }
    }
    void DrawSectionOption(Graphics g, Rectangle area)
    {
        int size = Px(13);
        var box = new Rectangle(area.Left+Px(5),area.Top+(area.Height-size)/2,size,size);
        if (box.Right > area.Right) return;
        bool hot = hover == SectionHover;
        if (includeSections)
        {
            using (var brush = new SolidBrush(accent)) g.FillRectangle(brush,box);
            var state = g.Save();
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            using (var pen = new Pen(paper,1.6f*dpi/96))
            {
                pen.LineJoin = System.Drawing.Drawing2D.LineJoin.Round;
                g.DrawLines(pen,new[] {
                    new PointF(box.X+size*.20f,box.Y+size*.48f),
                    new PointF(box.X+size*.42f,box.Y+size*.70f),
                    new PointF(box.X+size*.80f,box.Y+size*.26f)
                });
            }
            g.Restore(state);
        }
        else
        {
            using (var pen = new Pen(hot ? accent : muted,Px(1)))
                g.DrawRectangle(pen,box.X,box.Y,box.Width-1,box.Height-1);
        }
        int start = box.Right+Px(5);
        Label(g,"包含小节正文",normal,new Rectangle(start,area.Top,area.Right-start,area.Height),hot ? accent : text);
    }
    Color Tint(Color c, int amount)
    {
        return Color.FromArgb((c.R*amount + paper.R*(100-amount))/100,
                              (c.G*amount + paper.G*(100-amount))/100,
                              (c.B*amount + paper.B*(100-amount))/100);
    }
    void Disclosure(Graphics g, int y, bool open, bool hot)
    {
        int left = Px(3), size = Math.Max(Px(6),4), half = size/2;
        var points = open
            ? new[] { new Point(left,y-half+1),new Point(left+size+1,y-half+1),new Point(left+half,y+half) }
            : new[] { new Point(left+1,y-half),new Point(left+1,y+half+1),new Point(left+size,y) };
        using (var fill = new SolidBrush(hot ? accent : muted)) g.FillPolygon(fill,points);
    }
    void DrawRow(Graphics g, int i, int w)
    {
        var entry = entries[i];
        var span = entry.Span;
        bool header = span == null;
        var group = entry.Group;
        var colors = group.Colors;
        int n = !header ? 1 : colors == null ? 0 : colors.Length;
        int gap = Math.Max(1,Math.Min(Px(5),(w/4)/Math.Max(1,n)));
        int left = header ? Px(14)+(n > 1 ? n*gap : 0) : Px(30);
        int y = (i-top)*row;
        var r = new Rectangle(left,y+Px(1),w-left-Px(3),row-Px(2));
        if (r.Width < 1) return;
        bool active = !header && selected == span;
        Color shade = hover == i ? hoverBg : paper;
        if (n == 1)
        {
            Color c = Swatch(header ? colors[0] : span.Color);
            shade = Tint(c, dark ? 23 : 30);
        }
        using (var bg = new SolidBrush(shade)) g.FillRectangle(bg,r);
        for (int j=0; j<n; ++j)
        {
            var b = n == 1 ? new Rectangle(r.X,r.Y,Px(3),r.Height)
                : new Rectangle(r.X-(n-j)*gap,r.Y+Px(2),Math.Max(1,gap-Px(1)),r.Height-Px(4));
            var c = Swatch(header ? colors[j] : span.Color);
            using (var brush = new SolidBrush(c)) g.FillRectangle(brush,b);
        }
        if (active || hover == i)
            using (var pen = new Pen(active ? accent : muted,Math.Max(1,Px(1))))
                g.DrawRectangle(pen,r.Left,r.Top,r.Width-1,r.Height-1);
        r.Inflate(-Px(5),0);
        if (header)
        {
            Disclosure(g,y+row/2,expanded.Contains(group.Start),hover == i);
            string count = "("+(group.Spans == null ? 0 : group.Spans.Length)+")";
            int reserve = (int)Math.Ceiling(g.MeasureString(count,small).Width)+Px(2);
            if (r.Width >= reserve + Px(26))
            {
                var badge = new Rectangle(r.Right-reserve,r.Y,reserve,r.Height);
                Label(g,count,small,badge,text);
                r.Width -= reserve+Px(2);
            }
        }
        Label(g,entry.Text,normal,r,text);
    }
    void DrawList(Graphics g)
    {
        int w = list.Width-Track.Width;
        int h = list.Height-Footer;
        int last = Math.Min(entries.Count,top+Page);
        if (entries.Count == 0)
            Label(g,!string.IsNullOrEmpty(status) ? status :
                  done ? (includeSections ? "没有标注的小节" : "没有标注的标题") : "正在查找标注…",
                  normal,new Rectangle(Px(6),Px(6),w-Px(10),row),muted);
        for (int i=top; i<last; ++i) DrawRow(g,i,w);
        if (MaxTop > 0)
        {
            var thumb = Thumb;
            thumb.Inflate(-Px(3),0);
            using (var brush = new SolidBrush(muted)) g.FillRectangle(brush,thumb);
        }
        if (Footer > 0)
        {
            using (var line = new Pen(border)) g.DrawLine(line,0,h,list.Width,h);
            var control = SectionBox;
            if (!control.IsEmpty) DrawSectionOption(g,control);
            int start = control.Right+Px(5);
            int width = RefreshBox.X-start-Px(2);
            string info = status;
            if (string.IsNullOrEmpty(info))
                info = !done ? "正在查找标注…" : width>=Px(72) ? "点摘要定位" : "";
            Label(g,info,small,new Rectangle(start,h,width,Footer),muted);
            var r = RefreshBox;
            r.Offset(Px(6),0);
            Label(g,"刷新",small,r,accent);
        }
    }
    void GoTo(int value)
    {
        int next = Math.Max(0,Math.Min(MaxTop,value));
        if (top == next) return;
        top = next;
        Hover(-1);
        list.Invalidate();
    }
    void Scroll(int delta)
    {
        wheelDelta += delta;
        int lines = F.SystemInformation.MouseWheelScrollLines;
        int notches = wheelDelta / 120;
        wheelDelta %= 120;
        GoTo(top - notches * (lines<0 ? Page : Math.Min(Page,lines)));
    }
    int IndexAt(Point p)
    {
        if (p.Y < 0 || p.Y >= Page*row || p.X < 0 || p.X >= list.Width-Track.Width) return -1;
        int n = top + p.Y / row;
        return n < entries.Count ? n : -1;
    }
    void Hover(int index)
    {
        if (hover == index) return;
        hover = index;
        tip.SetToolTip(list,index == SectionHover ? "勾选后，正文和表格中的突出显示也会标记所属标题。"
            : index<0 ? null : entries[index].Text);
        list.Invalidate();
    }
    void ListDown(object sender, F.MouseEventArgs e)
    {
        if (!Opened || e.Button != F.MouseButtons.Left || foreground()!=owner.Handle) return;
        if (RefreshBox.Contains(e.Location)) { refresh(); return; }
        if (SectionBox.Contains(e.Location)) { sectionsChanged(!includeSections); return; }
        if (Track.Contains(e.Location))
        {
            if (Thumb.Contains(e.Location)) { dragDy = e.Y-Thumb.Y; dragging = list.Capture = true; }
            else GoTo(top + (e.Y < Thumb.Top ? -Page : Page));
            return;
        }
        int i = IndexAt(e.Location);
        if (i < 0) return;
        var entry = entries[i];
        if (entry.Span == null)
        {
            if (entry.Group.Spans == null || entry.Group.Spans.Length == 0) return;
            int key = entry.Group.Start;
            if (!expanded.Add(key)) expanded.Remove(key);
            BuildEntries();
            // Reveal a detail when the user expands the very last visible row.
            if (expanded.Contains(key) && i == top+Page-1) top++;
            top = Math.Min(top,MaxTop);
            Hover(-1);
            list.Invalidate();
            return;
        }
        selected = entry.Span;
        list.Invalidate();
        jump(entry.Group,entry.Span);
    }
    void ListMove(object sender, F.MouseEventArgs e)
    {
        if (dragging)
        {
            int span = Track.Height-Thumb.Height;
            if (span>0) GoTo((int)Math.Round((e.Y-dragDy)*(double)MaxTop/span));
            return;
        }
        int index = SectionBox.Contains(e.Location) ? SectionHover : IndexAt(e.Location);
        Hover(index);
        list.Cursor = index != -1 || RefreshBox.Contains(e.Location) ? F.Cursors.Hand : F.Cursors.Default;
    }
    public void Hide()
    {
        if (tab==null) return;
        tab.Conceal(); back.Conceal(); list.Conceal(); ink.Conceal();
        dragging = false;
    }
    void ReleaseWindows()
    {
        if (tab == null) return;
        Hide();
        tip.Dispose();
        tab.Dispose(); back.Dispose(); list.Dispose(); ink.Dispose();
        tab = back = list = ink = null;
        owner = null;
    }
    void DisposeFonts()
    {
        if (normal!=null) normal.Dispose();
        if (bold!=null) bold.Dispose();
        if (small!=null) small.Dispose();
    }
    public void Dispose()
    {
        if (disposed) return;
        disposed=true;
        ReleaseWindows();
        DisposeFonts();
        canvas.Dispose();
    }
}
