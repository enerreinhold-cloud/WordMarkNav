using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using F = System.Windows.Forms;

// Standalone STA test entry point. Inject only foreground ownership. Real Forms,
// user32 bounds, the DIB and list paint code run off the virtual desktop.
internal static class ScaleTests
{
    const BindingFlags Private = BindingFlags.Instance | BindingFlags.NonPublic;
    [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr w, int m, IntPtr a, IntPtr b);
    [DllImport("user32.dll")] static extern int GetWindowLong(IntPtr w, int n);
    static readonly StringBuilder log = new StringBuilder();
    static int checks;
    static void Check(bool pass, string what)
    {
        if (!pass) throw new InvalidOperationException(what);
        ++checks;
    }
    static T Field<T>(object instance, string name)
    {
        return (T)instance.GetType().GetField(name, Private).GetValue(instance);
    }
    static void Expect(Surface s, F.Form layer, Rectangle bounds, string name)
    {
        Check(layer.Text == "YellowNav." + name, "Unexpected layer " + layer.Text);
        Check(layer.Visible && Desktop.IsWindowVisible(layer.Handle) && s.Owns(layer.Handle), name+" hidden");
        var measured = Desktop.Bounds(layer.Handle);
        Check(measured == bounds, name+" expected "+bounds+" measured "+measured);
        Check((GetWindowLong(layer.Handle,-20) & 0x08000000) != 0, name+" may activate");
    }
    // Dispatch local WinForms events without moving the user's pointer or sending
    // hardware input. Hardware interaction with Word is covered by the live test.
    static void Mouse(F.Form layer, string action, int x, int y)
    {
        typeof(F.Control).GetMethod("OnMouse"+action,Private).Invoke(layer,
            new object[]{ new F.MouseEventArgs(F.MouseButtons.Left,1,x,y,0) });
    }
    static int Pixel(Surface s, Rectangle area, int x, int y)
    {
        if (!area.Contains(x,y)) throw new ArgumentOutOfRangeException("pixel outside viewport");
        var bits = Field<IntPtr>(Field<object>(s,"canvas"),"pixels");
        return Marshal.ReadInt32(bits, ((y-area.Y)*area.Width+x-area.X)*4);
    }
    static void CheckReader()
    {
        Func<int,int,Tuple<int,int>> span=Tuple.Create;
        Action<int,int,Tuple<int,int>[],Tuple<int,int>[]> ranges=(a,b,tocs,expected)=>{
            var actual=WordReader.SearchRanges(a,b,tocs).ToArray();
            Check(actual.SequenceEqual(expected),"Unexpected main-story search ranges");
        };
        var empty=new Tuple<int,int>[0];
        ranges(0,0,empty,empty);
        ranges(0,50,empty,new[]{span(0,50)});
        ranges(0,148377,new[]{span(138,5975)},new[]{span(0,138),span(5975,148377)});
        ranges(0,50,new[]{span(15,25),span(5,10)},new[]{span(0,5),span(10,15),span(25,50)});
        ranges(0,50,new[]{span(4,17),span(7,9),span(11,21),span(21,45)},new[]{span(0,4),span(45,50)});
        ranges(5,55,new[]{span(0,9),span(30,30),span(33,21),span(45,60)},new[]{span(9,45)});
        ranges(18,21,new[]{span(5,30)},empty);
        ranges(5,55,new[]{span(0,3),span(56,60)},new[]{span(5,55)});
        Check(!WordReader.ValidMatch(2403,148377,2362,2373),"Repeated TOC entry");
        Check(!WordReader.ValidMatch(76042,148377,76041,76042),"Repeated field");
        Check(!WordReader.ValidMatch(50,150,51,51),"Zero-width match");
        Check(!WordReader.ValidMatch(50,150,149,151),"Match past boundary");
        Check(WordReader.ValidMatch(50,150,50,150),"Valid inclusive start/exclusive end");
        var attempts=new WordReader.ScanAttempts();
        for(int n=1;n<=3;n++){
            for(int i=0;i<23;i++)attempts.TickSucceeded(true);
            attempts.Failed();
            Check(attempts.Failures==n && attempts.Paused==(n==3),"Intermediate paragraph reset the retry limit");
        }
        attempts.Reset();
        Check(!attempts.Paused && attempts.Failures==0,"Manual retry");
        attempts.Failed(); attempts.TickSucceeded(false);
        Check(attempts.Failures==0,"Completed scan must reset the retry limit");
        log.AppendLine("PASS WordReader ranges, TOC/field regressions and retry cap");
    }
    static void Run()
    {
        var marks = Enumerable.Range(1,32).Select(n => new Mark {
            Start=n*10, Level=1, Text=n+" 示例标题"+new string('文',70),
            Colors=n==2 ? new[]{6,3} : new[]{7},
            Spans=n==2 ? new[]{
                new HighlightSpan { Start=21,End=23,Text="校核",Color=6 },
                new HighlightSpan { Start=24,End=26,Text="校核",Color=6 },
                new HighlightSpan { Start=27,End=29,Text="设备",Color=3 }
            } : new[]{new HighlightSpan { Start=n*10+1,End=n*10+3,Text="示例",Color=7 }}
        }).ToArray();
        Mark jumped = null;
        HighlightSpan target = null;
        int refreshed = 0;
        var off = new Point(F.SystemInformation.VirtualScreen.Left-3000,100);
        using (var host = new F.Form {ShowInTaskbar=false,StartPosition=F.FormStartPosition.Manual,Location=off})
        {
            var word = host.Handle;
            var foreground = word;
            using (var s = new Surface((m,p) => { jumped=m; target=p; }, () => ++refreshed, () => foreground))
            {
                s.OpenList();
                Check(!s.Opened,"No list before layout");
                int step = 0;
                foreach (var dpi in new[]{96,120,144,168,192,240,96})
                {
                    ++step;
                    log.AppendFormat("{0}. {1} DPI ({2}%) ",step,dpi,dpi*100/96);
                    // Independent, integer half-up reference for positive measurements.
                    Func<int,int> px = n => (n*dpi+48)/96;
                    int row = px(23), stride = px(48), height = px(30);
                    Check(Surface.RowHeight(dpi)==row, "Row height");
                    int x = off.X+step, y = off.Y+step;
                    var strip = new Rectangle(x,y,px(245),height);
                    var tabs = Enumerable.Range(0,3).Select(i=>new Rectangle(x+i*stride,y,stride,height)).ToArray();
                    var v = new View {
                        Word=word, Dpi=dpi, Active=0, Dark=step%2==0,
                        Tabs=tabs, Tab=Geo.TabAfter(tabs,strip,dpi),
                        Items=new Rectangle(x,strip.Bottom+px(4),strip.Width,px(210))
                    };
                    Check(v.Tab==new Rectangle(x+3*stride,y,stride,height), "Fourth tab stride");
                    Check(Geo.TabAfter(tabs,new Rectangle(x,y,3*stride+px(20),height),dpi).IsEmpty, "Narrow pane");
                    var tree = new Rectangle(v.Items.Location,new Size(v.Items.Width,px(1000)));
                    var labels = new Dictionary<int,Rectangle> {
                        {10,new Rectangle(px(24),px(16),px(115),px(20))},
                        {20,new Rectangle(px(36),px(46),px(135),px(20))},
                        {30,new Rectangle(px(41),px(200),px(230),px(20))},
                        {40,new Rectangle(px(41),px(300),px(100),px(20))}
                    };
                    Geo.Project(v,labels,tree);
                    Check(v.Rows.Count==3 && v.Rows[30].Bottom==v.Items.Bottom && v.Rows[30].Right==v.Items.Right,
                          "Project: bottom/right clipping and offscreen exclusion");
                    s.Update(v,marks,true,"");
                    var tab=Field<F.Form>(s,"tab");
                    var list=Field<F.Form>(s,"list");
                    var back=Field<F.Form>(s,"back");
                    var ink=Field<F.Form>(s,"ink");
                    Expect(s,tab,v.Tab,"Tab");
                    if (step>1)
                    {
                        Check(s.Opened && !ink.Visible, "List did not survive DPI change");
                        Expect(s,list,v.Items,"List");
                        Expect(s,back,tabs[0],"Back");
                        Mouse(back,"Click",1,1);
                    }
                    Expect(s,ink,v.Items,"Ink");
                    Check((GetWindowLong(ink.Handle,-20)&0x80020)==0x80020, "Click-through style");
                    Check(SendMessage(ink.Handle,0x84,IntPtr.Zero,IntPtr.Zero)==(IntPtr)(-1),"HTTRANSPARENT");
                    var a=v.Rows[10];
                    var b=v.Rows[20];
                    int yy=a.Y+a.Height/2;
                    Check(Pixel(s,v.Items,a.X,yy)==Color.Yellow.ToArgb(),"Yellow bar");
                    Check(Pixel(s,v.Items,a.X+px(3)-1,yy)==Color.Yellow.ToArgb(),"Bar width");
                    int opacity=v.Dark?48:58;
                    Check(Pixel(s,v.Items,a.X+px(3),yy)==Color.FromArgb(opacity,opacity,opacity,0).ToArgb(),"Premultiplied tint");
                    Check(Pixel(s,v.Items,b.X-px(15)-2*px(5),b.Y+b.Height/2)==Color.Red.ToArgb() &&
                          Pixel(s,v.Items,b.X-px(15)-px(5),b.Y+b.Height/2)==Color.Cyan.ToArgb(),"Two adjacent bars");
                    Check(Pixel(s,v.Items,b.X-px(8),b.Y+b.Height/2)==0,"Disclosure triangle unobstructed");
                    var moved = v.Move(-17,11);
                    tree.Offset(-17,11-px(12));
                    Geo.Project(moved,labels,tree);
                    s.Update(moved,marks,true,"");
                    Expect(s,ink,moved.Items,"Ink");
                    Expect(s,tab,moved.Tab,"Tab");
                    var shifted=moved.Rows[10];
                    Check(shifted.Y==a.Y+11-px(12) && shifted.X==a.X-17,"Shift and scroll");
                    Check(Pixel(s,moved.Items,shifted.X,shifted.Y+px(3))==Color.Yellow.ToArgb() &&
                          Pixel(s,moved.Items,shifted.X,shifted.Bottom+px(3))==0, "Scroll: new and cleared pixels");
                    Mouse(tab,"Click",1,1);
                    Check(s.Opened && !ink.Visible, "Open list");
                    s.OpenList();
                    Check(s.Opened,"Ribbon open is idempotent");
                    Expect(s,list,moved.Items,"List");
                    Expect(s,back,moved.Tabs[0],"Back");
                    using (var bmp = new Bitmap(list.Width,list.Height))
                    {
                        list.DrawToBitmap(bmp,list.ClientRectangle);
                        Check(bmp.GetPixel(px(14)+1,row/2).ToArgb()==Color.Yellow.ToArgb(), "List paint at scaled row");
                    }
                    Mouse(list,"Move",px(20),row+row/2);
                    Check(Field<F.ToolTip>(s,"tip").GetToolTip(list)==marks[1].Text,"Full title tooltip");
                    jumped=null; target=null;
                    Mouse(list,"Down",px(20),row+row/2);
                    var entries=Field<System.Collections.IList>(s,"entries");
                    Check(entries.Count==marks.Length+3 && jumped==null,"Open group only");
                    using (var bmp = new Bitmap(list.Width,list.Height))
                    {
                        list.DrawToBitmap(bmp,list.ClientRectangle);
                        Check(bmp.GetPixel(px(30)+1,row*2+row/2).ToArgb()==Color.Red.ToArgb(),"First red detail");
                        Check(bmp.GetPixel(px(30)+1,row*3+row/2).ToArgb()==Color.Red.ToArgb(),"Repeated red detail");
                        Check(bmp.GetPixel(px(30)+1,row*4+row/2).ToArgb()==Color.Cyan.ToArgb(),"Cyan detail");
                    }
                    Mouse(list,"Move",px(64),row*3+row/2);
                    Check(Field<F.ToolTip>(s,"tip").GetToolTip(list)=="校核","Full detail tooltip");
                    Mouse(list,"Down",px(64),row*3+row/2);
                    Check(jumped==marks[1] && target==marks[1].Spans[1] && target.Start==24,
                          "Second identical highlight should be the jump target");
                    s.Hide();
                    Check(!list.Visible && s.Opened,"Hide preserves open state");
                    s.Update(moved,marks,true,"");
                    Check(list.Visible && s.Opened && entries.Count==marks.Length+3,"Restore expanded state");
                    var shiftedGroups = marks.Select(m=>new Mark {
                        Start=m.Start+1, Level=m.Level, Text=m.Text, Colors=m.Colors,
                        Spans=m.Spans.Select(p=>new HighlightSpan {
                            Start=p.Start+1, End=p.End+1, Text=p.Text, Color=p.Color
                        }).ToArray()
                    }).ToArray();
                    s.Update(moved,shiftedGroups,true,"");
                    Check(entries.Count==marks.Length+3,"Expanded chapter followed moved heading");
                    Mouse(list,"Down",px(64),row*3+row/2);
                    Check(jumped==shiftedGroups[1] && target.Start==25,"Use current snapshot after insert");
                    s.Update(moved,marks,true,"");
                    jumped=null;
                    Mouse(list,"Down",px(5),row+row/2);
                    Check(jumped==null && entries.Count==marks.Length && Field<HighlightSpan>(s,"selected")==null,
                          "Disclosure closes group without jumping");
                    Mouse(list,"Down",px(64),row+row/2);
                    Mouse(list,"Down",px(64),row*4+row/2);
                    Check(target==marks[1].Spans[2],"Clicking last detail uses exact target");
                    int optionX=px(36), optionY=list.Height-px(12), calls=0;
                    bool desired=false;
                    jumped=null;
                    Action<bool> updateSection = enabled => { desired=enabled; ++calls; };
                    Mouse(list,"Move",optionX,optionY);
                    Check(list.Cursor==F.Cursors.Default,"Unconfigured footer should be inert");
                    s.ConfigureSections(false,updateSection);
                    Mouse(list,"Move",optionX,optionY);
                    Check(list.Cursor==F.Cursors.Hand && Field<F.ToolTip>(s,"tip").GetToolTip(list).Contains("正文"),
                        "Section label hover and hint");
                    using (var bmp = new Bitmap(list.Width,list.Height))
                    {
                        int left=px(5), side=px(13), y0=list.Height-px(25)+(px(25)-side)/2;
                        int paper=Field<Color>(s,"paper").ToArgb(),accent=Field<Color>(s,"accent").ToArgb();
                        list.DrawToBitmap(bmp,list.ClientRectangle);
                        Check(bmp.GetPixel(left+side/2,y0+side/2).ToArgb()==paper,"Unchecked box");
                        Mouse(list,"Down",optionX,optionY);
                        Check(calls==1 && desired && !Field<bool>(s,"includeSections"),"Controller owns section choice");
                        s.ConfigureSections(desired,updateSection);
                        list.DrawToBitmap(bmp,list.ClientRectangle);
                        Check(bmp.GetPixel(left+side/4,y0+side/6).ToArgb()==accent, "Scaled check background");
                        Check(bmp.GetPixel(left+(int)(side*.42),y0+(int)(side*.68)).ToArgb()!=accent,"Visible check mark");
                        Mouse(list,"Down",left+side/2,y0+side/2);
                        Check(calls==2 && !desired,"Toggle section mode off by clicking check mark");
                        s.ConfigureSections(desired,updateSection);
                    }
                    Check(jumped==null && Field<HighlightSpan>(s,"selected")==marks[1].Spans[2] && s.Opened && list.Visible,
                        "Changing section mode keeps selected row and open list");
                    Mouse(list,"Down",list.Width-px(13),list.Height-px(8));
                    Check(refreshed==step && calls==2,"Footer refresh independent of section mode");
                    SendMessage(list.Handle,0x20A,(IntPtr)(-120<<16),IntPtr.Zero);
                    if(F.SystemInformation.MouseWheelScrollLines!=0) Check(Field<int>(s,"top")>0,"Wheel");
                    int previousTop=Field<int>(s,"top");
                    s.Hide();
                    s.Update(moved,shiftedGroups,true,"");
                    Check(Field<int>(s,"top")==previousTop && entries.Count==marks.Length+3,
                          "Leading text insertion preserves visible detail and expanded group");
                    s.Update(moved,marks.ToArray(),true,"");
                    Check(Field<int>(s,"top")==previousTop && s.Opened && list.Visible,"Scroll survives restore and refresh");
                    s.Update(moved,new Mark[0],false,"");
                    Check(Field<int>(s,"top")==0 && list.Visible,"Empty state resets scroll");
                    Mouse(list,"Down",optionX,optionY);
                    Check(calls==3 && desired && s.Opened,"Can enable section mode from empty list");
                    s.ConfigureSections(false,null);
                    var pages=moved.Move(0,0);
                    pages.Active=1;
                    Geo.Project(pages,labels,tree);
                    s.Update(pages,marks,true,"");
                    Check(!s.Opened && !list.Visible && !back.Visible && !ink.Visible && pages.Rows.Count==0,
                          "Native page change");
                    foreground=IntPtr.Zero;
                    s.Update(moved,marks,true,"");
                    Check(!tab.Visible && !ink.Visible,"Background hide");
                    foreground=word;
                    s.Update(moved,marks,true,"");
                    s.OpenList();
                    Check(s.Opened,"Reopen before next DPI");
                    F.Application.DoEvents();
                    log.AppendFormat("PASS  theme={0} row={1}px tab={2} viewport={3}{4}",
                        v.Dark?"dark":"light",row,moved.Tab,moved.Items,Environment.NewLine);
                }
            }
        }
    }
    [STAThread]
    public static int Main(string[] args)
    {
        Desktop.Awareness(true);
        F.Application.SetUnhandledExceptionMode(F.UnhandledExceptionMode.ThrowException);
        F.Application.EnableVisualStyles();
        F.Application.SetCompatibleTextRenderingDefault(false);
        log.AppendLine("Synthetic DPI inputs, hidden host, real off-screen Surface HWNDs. No Word or OS DPI changes.");
        log.AppendLine("Checks: Geo.TabAfter / Project, move and scroll, bounds, DIB colors and alpha, list painting,");
        log.AppendLine("collapsed/expanded groups and indented details, same-color duplicate targets, updated offsets, list state restoration,");
        log.AppendLine("local tab/list events, section checkbox and label, tooltips, wheel, refresh, native page change and foreground loss.");
        log.AppendLine("Does not exercise Word UIA, COM, physical monitor switching or hardware input.");
        int code=0;
        try { CheckReader(); Run(); log.AppendLine("PASS checks="+checks); }
        catch (Exception ex) { code=1; log.AppendLine("FAIL checks="+checks+" "+ex); }
        Console.Write(log.ToString());
        if (args.Length>0)
        {
            Directory.CreateDirectory(args[0]);
            File.WriteAllText(Path.Combine(args[0],"ScaleTests.txt"),log.ToString(),Encoding.UTF8);
        }
        return code;
    }
}
