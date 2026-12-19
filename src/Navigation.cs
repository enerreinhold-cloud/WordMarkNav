using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Linq;
using System.Threading;
using System.Windows.Automation;
using A=System.Windows.Automation.AutomationElement;

// UIA objects never leave this MTA. Word COM calls are on a different STA.
internal sealed class Navigation:IDisposable {
    readonly Action<IntPtr,View,Mark[]> post;
    readonly Action<IntPtr,string> state;
    readonly AutoResetEvent signal=new AutoResetEvent(false);
    readonly object gate=new object();
    readonly Stopwatch elapsed=Stopwatch.StartNew();
    volatile bool quit;
    IntPtr desired;
    Mark[] desiredMarks=new Mark[0];
    int stamp;
    readonly Thread worker;

    public Navigation(Action<IntPtr,View,Mark[]> show, Action<IntPtr,string> status){
        post=show;state=status;
        worker=new Thread(Loop){IsBackground=true,Name="Word navigation UIA"};
        worker.SetApartmentState(ApartmentState.MTA);worker.Start();
    }
    public void Request(IntPtr target, Mark[] data, bool force=false){
        lock(gate){
            if(quit)return;
            if(desired==target&&desiredMarks==data&&!force)return;
            desired=target;desiredMarks=data;stamp++;
            signal.Set();
        }
    }
    public void Dispose(){
        lock(gate){quit=true;signal.Set();}
    }
    static Rectangle Box(System.Windows.Rect r) {
        return r.IsEmpty?Rectangle.Empty:Rectangle.Round(new RectangleF((float)r.X,(float)r.Y,(float)r.Width,(float)r.Height));
    }
    static Rectangle Box(A el){return el==null?Rectangle.Empty:Box(el.Current.BoundingRectangle);}
    static A First(A root,string cls,TreeScope scope=TreeScope.Children){
        return root==null?null:root.FindFirst(scope,new PropertyCondition(A.ClassNameProperty,cls));
    }
    IntPtr word,nav;
    A panel,tree;
    A[] headers;
    View shape;
    Rectangle frame,treeBox;
    readonly Dictionary<int,Rectangle> offsets=new Dictionary<int,Rectangle>();
    int previousStamp=-1;
    long lastCheck,lastBuild,lastMove,themeAt;
    bool dark;
    int failures;
    bool displayed;
    void Detach(){
        nav=IntPtr.Zero;panel=tree=null;headers=null;shape=null;
        offsets.Clear();treeBox=frame=Rectangle.Empty;lastBuild=lastCheck=themeAt=0;
    }
    void Clear(){
        if(displayed)post(word,null,null);
        displayed=false;
    }
    bool Attach(){
        var next=Desktop.WorkPane(word);
        if(next==IntPtr.Zero)return false;
        var root=First(A.FromHandle(next),"NetUInetpane",TreeScope.Descendants);
        if(root==null)return false;
        panel=root;nav=next;return true;
    }
    View Measure(Rectangle bounds,int dpi){
        var strip=First(panel,"NetUIPanViewer");
        if(strip==null)return null;
        var request=new CacheRequest();
        request.Add(A.BoundingRectangleProperty);
        request.Add(SelectionItemPattern.IsSelectedProperty);
        request.Add(A.NameProperty);
        using(request.Activate()){
            headers=strip.FindAll(TreeScope.Children,new PropertyCondition(A.ClassNameProperty,"NetUITabHeader")).Cast<A>().ToArray();
        }
        if(headers.Length!=3)return null;
        int active=Array.FindIndex(headers,x=>object.Equals(x.GetCachedPropertyValue(SelectionItemPattern.IsSelectedProperty),true));
        if(active<0)return null;
        var tabs=headers.Select(x=>Box(x.Cached.BoundingRectangle)).ToArray();
        var stripRect=Box(strip);
        var rect=Geo.TabAfter(tabs,stripRect,dpi);
        if(rect.IsEmpty)return null;
        tree=active==0?First(panel,"NetUINavPaneTabGroup"):null;
        var bar=Box(First(panel,"NetUIScrollBar"));
        int left=Math.Max(bounds.Left,tabs[0].Left);
        int right=Math.Min(bounds.Right-Geo.Px(5,dpi),stripRect.Right);
        int top=stripRect.Bottom+Geo.Px(4,dpi);
        int bottom=bounds.Bottom-Geo.Px(5,dpi);
        if(bar.Height>0&&bar.Top>=stripRect.Bottom&&bar.Bottom<=bounds.Bottom){
            top=bar.Top;bottom=bar.Bottom;
        }
        if(right-left<Geo.Px(60,dpi)||bottom-top<Geo.Px(18,dpi))return null;
        return new View{Word=word,Active=active,Dpi=dpi,Tabs=tabs,Tab=rect,
            Items=Rectangle.FromLTRB(left,top,right,bottom),Dark=dark};
    }
    // The tree moves as a whole in Word. Store label origins relative to it, including
    // off-screen rows, then only sample the moving tree rectangle while scrolling.
    bool Rebuild(Mark[] marks,ref Rectangle basis) {
        offsets.Clear();
        if(tree==null||basis.IsEmpty||marks.Length==0)return true;
        var wanted=new Dictionary<string,Mark>(StringComparer.Ordinal);
        foreach(var mark in marks){
            var key=Geo.Key(mark.Text);
            wanted[key]=wanted.ContainsKey(key)?null:mark;
        }
        var data=new CacheRequest();
        data.Add(A.NameProperty);data.Add(A.BoundingRectangleProperty);
        A[] all;
        using(data.Activate()){
            all=tree.FindAll(TreeScope.Children,new PropertyCondition(A.ClassNameProperty,"NetUINavPaneTab")).Cast<A>().ToArray();
        }
        var end=Box(tree);
        if(end!=basis)return false;
        var seen=new HashSet<int>();
        foreach(var row in all){
            string key=Geo.Key(row.Cached.Name);
            Mark mark;if(!wanted.TryGetValue(key,out mark)||mark==null)continue;
            if(!seen.Add(mark.Start)){offsets.Remove(mark.Start);continue;}
            var r=Box(row.Cached.BoundingRectangle);
            if(r.Width<=0||r.Height<=0)continue;
            offsets.Add(mark.Start,Geo.Shift(r,-basis.X,-basis.Y));
        }
        if(offsets.Count==0)return true;
        // One label per indent level suffices for a standard Word tree. Validate native
        // left/right insets on each marked row for small sets. Never rely on fixed DPI offsets.
        var sample=new Dictionary<int,int[]>();
        var pending=new Dictionary<int,Rectangle>();
        foreach(var row in all){
            Mark m;if(!wanted.TryGetValue(Geo.Key(row.Cached.Name),out m)||m==null)continue;
            Rectangle rb;if(!offsets.TryGetValue(m.Start,out rb))continue;
            int[] padding;
            if(offsets.Count<=10 || !sample.TryGetValue(m.Level,out padding)){
                var label=First(row,"NetUILabel");
                var labelBox=Box(label);
                if(labelBox.IsEmpty)continue;
                var visibleRow=Geo.Shift(rb,basis.Left,basis.Top);
                if(!visibleRow.Contains(labelBox))return false;
                padding=new[]{labelBox.Left-visibleRow.Left,labelBox.Top-visibleRow.Top,
                    visibleRow.Right-labelBox.Right,visibleRow.Bottom-labelBox.Bottom};
                sample[m.Level]=padding;
            }
            pending[m.Start]=Rectangle.FromLTRB(rb.Left+padding[0],rb.Top+padding[1],rb.Right-padding[2],rb.Bottom-padding[3]);
        }
        if(Box(tree)!=basis)return false;
        offsets.Clear();foreach(var kv in pending)offsets.Add(kv.Key,kv.Value);
        return true;
    }
    void Loop(){
        Desktop.Awareness(false);
        while(!quit){
            int wait=65;
            lock(gate){
                if(word!=desired){
                    Detach();word=desired;displayed=false;failures=0;previousStamp=-1;
                }
            }
            if(word==IntPtr.Zero){signal.WaitOne(500);continue;}
            try{
                wait=Tick();
            }catch(Exception ex){
                Clear();Detach();failures++;
                if(failures>=3)state(word,"导航暂不可用，正在重连");
                Diagnostic.Note("UIA "+ex.GetType().Name+" "+ex.HResult.ToString("X"));
                wait=failures<3?120:650;
            }
            if(!quit)signal.WaitOne(wait);
        }
        signal.Dispose();
    }
    int Tick(){
        if(Desktop.GetForegroundWindow()!=word || Desktop.IsIconic(word)){
            Clear();return 95;
        }
        if(!Desktop.Belongs(nav,word)){
            Clear();Detach();
            if(!Attach()){state(word,"在 Word 的“视图”中打开“导航窗格”");return 430;}
        }
        var now=elapsed.ElapsedMilliseconds;
        var bounds=Desktop.Bounds(nav);
        var dpi=Desktop.Dpi(word);
        int token;Mark[] marks;
        lock(gate){token=stamp; marks=desiredMarks;if(word!=desired)return 0;}
        bool dirty=previousStamp!=token || !displayed;
        bool resize=shape==null||bounds.Size!=frame.Size||shape.Dpi!=dpi;
        bool moved=bounds.Location!=frame.Location;
        if(bounds.Width<=0||bounds.Height<=0){Clear();return 160;}
        if(now>=themeAt||resize){
            bool sample=Desktop.Dark(nav);
            resize|=dark!=sample;dark=sample;themeAt=now+3200;
        }
        bool tabChange=false;
        if(!resize && now-lastCheck>112){
            tabChange=!object.Equals(headers[shape.Active].GetCurrentPropertyValue(SelectionItemPattern.IsSelectedProperty),true);
            lastCheck=now;
        }
        bool rebuild=resize||dirty||tabChange;
        if(moved)lastMove=now;
        bool idleCheck=now-lastBuild>3200 && now-lastMove>350;
        if(resize||tabChange||idleCheck){
            var measured=Measure(bounds,dpi);
            if(measured==null){Clear();shape=null;state(word,"请展开或加宽 Word 导航窗格");return 300;}
            rebuild=true;shape=measured;lastCheck=now;
        }else if(moved){
            shape=shape.Move(bounds.X-frame.X,bounds.Y-frame.Y);
        }
        frame=bounds;
        var rect=Box(tree);
        if(rect.Size!=treeBox.Size)rebuild=true;
        if(rect!=treeBox)lastMove=now;
        bool publish=rebuild||moved||rect!=treeBox;
        if(rebuild){
            if(!Rebuild(marks,ref rect)){
                previousStamp=-1;Clear();return 12;
            }
            lastBuild=now;
        }
        if(publish){
            var result=shape.Move(0,0);
            Geo.Project(result,offsets,rect);
            if(Desktop.GetForegroundWindow()!=word || Desktop.Bounds(nav)!=bounds){Clear();return 14;}
            previousStamp=token;
            if(!displayed)state(word,"");
            failures=0;displayed=true;
            Diagnostic.Note("view dpi="+dpi+" tab="+result.Active+" rows="+result.Rows.Count+" top="+rect.Top+" rebuild="+rebuild);
            post(word,result,marks);
        }
        treeBox=rect;
        return now-lastMove<380?12:62;
    }
}
