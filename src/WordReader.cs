using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using W = Microsoft.Office.Interop.Word;

// In Word 16 a format-only edit invalidates an accessibility client on a
// hidden _WwG helper in the same process. This is only a hint to check the
// foreground document. Never bind to the helper or manipulate the cursor.
internal sealed class DocumentEvents {
    const uint Destroy=0x8001;
    const int Client=-4;
    delegate void Callback(IntPtr hook,uint ev,IntPtr h,int id,int child,uint tid,uint time);
    [DllImport("user32.dll")] static extern IntPtr SetWinEventHook(uint low,uint high,
        IntPtr module,Callback callback,uint pid,uint thread,uint flags);
    [DllImport("user32.dll")] static extern bool UnhookWinEvent(IntPtr hook);
    readonly Callback callback;
    readonly WordReader reader;
    IntPtr word,handle;
    internal DocumentEvents(WordReader reader){this.reader=reader;callback=OnEvent;}
    internal void Attach(IntPtr window){
        Detach();
        int pid=Desktop.Pid(window);
        if(pid==0)return;
        word=window;
        handle=SetWinEventHook(Destroy,Destroy,IntPtr.Zero,callback,(uint)pid,0,0);
        Diagnostic.Note("editor events="+(handle!=IntPtr.Zero));
    }
    void OnEvent(IntPtr hook,uint ev,IntPtr h,int id,int child,uint tid,uint time){
        if(hook!=handle||ev!=Destroy||id!=Client||child!=0||word==IntPtr.Zero||h==IntPtr.Zero)return;
        if(Desktop.GetForegroundWindow()==word&&Desktop.Class(h)=="_WwG")
            reader.Edited(word,time);
    }
    internal void Detach(){
        if(handle!=IntPtr.Zero)UnhookWinEvent(handle);
        handle=word=IntPtr.Zero;
    }
}

// The foreground window, not the global ROT, identifies the Word instance.
// Every Word RCW stays on this one background STA. Only value snapshots leave it.
internal sealed class WordReader : IDisposable
{
    [DllImport("oleacc.dll")]
    static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint id, ref Guid iid,
        [MarshalAs(UnmanagedType.Interface)] out object result);
    delegate bool Visit(IntPtr h, IntPtr data);
    [DllImport("user32.dll")]
    static extern bool EnumChildWindows(IntPtr hwnd, Visit action, IntPtr data);

    readonly Action<IntPtr,Mark[],bool,bool> publish;
    readonly Action<IntPtr,string,bool> status;
    readonly object sync = new object();
    readonly Thread worker;
    readonly Stopwatch clock = Stopwatch.StartNew();
    long Now { get { return clock.ElapsedMilliseconds; } }
    IntPtr target;
    bool sections,enabled;
    internal volatile bool Automatic;
    long lastNavigation=-10000;
    internal void PaneChanged(){ Interlocked.Exchange(ref lastNavigation,Now); }
    volatile int generation;
    readonly Dictionary<IntPtr,int> revisions=new Dictionary<IntPtr,int>();
    int reading,quietAfter=Environment.TickCount;
    int Revision(IntPtr w){lock(sync){int n;return revisions.TryGetValue(w,out n)?n:0;}}
    internal void Edited(IntPtr w,uint stamp){
        if(Volatile.Read(ref reading)!=0||unchecked((int)stamp-Volatile.Read(ref quietAfter))<=0)return;
        lock(sync){if(target!=w)return;revisions[w]=Revision(w)+1;Monitor.Pulse(sync);}
        Diagnostic.Note("document invalidated");
    }
    void BeginRead(){Volatile.Write(ref reading,1);}
    void EndRead(){
        Volatile.Write(ref quietAfter,unchecked(Environment.TickCount+110));
        Volatile.Write(ref reading,0);
    }
    volatile bool stopping;
    bool refresh;
    Pending jump;
    sealed class Pending { internal Mark Mark; internal HighlightSpan Span; }

    public WordReader(Action<IntPtr,Mark[],bool,bool> publish, Action<IntPtr,string,bool> status)
    {
        this.publish=publish;
        this.status=status;
        worker=new Thread(Run){IsBackground=true,Name="Word 标注读取"};
        worker.SetApartmentState(ApartmentState.STA);
        worker.Start();
    }
    public void SetTarget(IntPtr wordHwnd,bool includeSections=false,bool active=false)
    {
        lock(sync){
            if(stopping || (target==wordHwnd && sections==includeSections && enabled==active))return;
            target=wordHwnd;sections=includeSections;enabled=active;
            ++generation;
            refresh=false;
            jump=null;
            Monitor.Pulse(sync);
        }
    }
    public void Refresh(){
        lock(sync){ if(!stopping){refresh=true;Monitor.Pulse(sync);} }
    }
    public void Jump(Mark mark,HighlightSpan span){
        lock(sync){
            if(stopping||target==IntPtr.Zero||span==null)return;
            jump=new Pending{Mark=mark,Span=span};
            Monitor.Pulse(sync);
        }
    }
    public void Dispose(){
        lock(sync){stopping=true;++generation;jump=null;Monitor.Pulse(sync);}
        // Give the STA time to release its live Word ranges, even on a tray exit.
        if(Thread.CurrentThread!=worker)worker.Join(350);
    }

    // A successful intermediate paragraph is not a successful scan. In particular,
    // the same Word field can fail every time after a number of valid matches.
    internal sealed class ScanAttempts {
        internal int Failures {get;private set;}
        internal bool Paused {get{return Failures>=3;}}
        internal void Reset(){Failures=0;}
        internal void Failed(){++Failures;}
        internal void TickSucceeded(bool scanning){if(!scanning)Reset();}
    }

    // Cache one session per COM document, not per filename or foreground switch.
    // The STA owns every RCW including dormant sessions and unfinished scans.
    readonly List<Session> cache=new List<Session>();
    Session Bind(IntPtr hwnd){
        IntPtr child=IntPtr.Zero;
        EnumChildWindows(hwnd,(h,p)=>{
            if(!Desktop.IsWindowVisible(h)||Desktop.Class(h)!="_WwG")return true;
            child=h;return false;
        },IntPtr.Zero);
        if(child==IntPtr.Zero)return null;
        object result;
        var dispatch=new Guid("00020400-0000-0000-C000-000000000046");
        Marshal.ThrowExceptionForHR(AccessibleObjectFromWindow(child,0xFFFFFFF0,ref dispatch,out result));
        W.Window win=(W.Window)result;W.Document doc=null;
        try{
            if(win==null||win.Hwnd!=hwnd.ToInt32())return null;
            doc=win.Document;
            if(doc==null)return null;
            var found=cache.FirstOrDefault(x=>ReferenceEquals(x.Doc,doc));
            foreach(var other in cache)if(other!=found)other.Windows.Remove(hwnd);
            if(found==null){
                found=new Session(this,doc);
                doc=null;cache.Add(found);
                Diagnostic.Note("new document");
            }else Diagnostic.Note("cache resume");
            found.Bind(hwnd,win);
            win=null;
            return found;
        }finally{Release(win);Release(doc);}
    }
    void Prune(){
        foreach(var session in cache.ToArray()){
            session.Windows.RemoveWhere(h=>!Desktop.IsWindow(h)||Desktop.Pid(h)!=session.Pid);
            if(session.Windows.Count==0){
                session.Dispose();cache.Remove(session);Diagnostic.Note("cache released");
            }
        }
        lock(sync){foreach(var k in revisions.Keys.Where(h=>!Desktop.IsWindow(h)).ToArray())revisions.Remove(k);}
    }
    void Run(){
        Session s=null;
        var attempts=new ScanAttempts();
        int serial=-1,delay=0;
        long cleanup=0;
        try{
            while(!stopping){
                IntPtr hwnd;bool force,body,active;Pending request;int current;
                lock(sync){
                    if(!stopping&&serial==generation&&jump==null&&!refresh&&delay!=0)
                        Monitor.Wait(sync,delay);
                    if(stopping)break;
                    current=generation;hwnd=target;body=sections;active=enabled;
                    request=jump;jump=null;force=refresh;refresh=false;
                }
                if(serial!=current){
                    s=null;serial=current;attempts.Reset();
                }
                if(Now>=cleanup){
                    Prune();cleanup=Now+900;
                    if(s!=null&&!cache.Contains(s))s=null;
                }
                if(hwnd==IntPtr.Zero||!Front(hwnd)){delay=250;continue;}
                try{
                    if(force)attempts.Reset();
                    if(attempts.Paused){delay=500;continue;}
                    if(s==null){
                        s=Bind(hwnd);
                        if(s==null){delay=280;continue;}
                        s.Resume(body);
                    }
                    if(force)s.Blocked=false;
                    if(s.Blocked){delay=500;continue;}
                    if(!active&&!s.Started){delay=360;continue;}
                    delay=s.Tick(force,request);
                    attempts.TickSucceeded(s.Scanning);
                }catch(OperationCanceledException){
                    s=null;delay=160;
                }catch(Exception ex){
                    if(stopping||serial!=generation||!Front(hwnd)){s=null;delay=180;continue;}
                    Diagnostic.Note("read error "+ex.GetType().Name+" "+ex.HResult.ToString("X"));
                    attempts.Failed();
                    if(s!=null)s.Failed(attempts.Paused);
                    s=null;delay=attempts.Failures*500;
                    if(attempts.Paused){
                        Diagnostic.Note("scan paused");status(hwnd,"读取中断，请刷新",true);
                    }
                }
            }
        }finally{foreach(var item in cache)item.Dispose();cache.Clear();}
    }
    static bool Front(IntPtr hwnd){
        return Desktop.GetForegroundWindow()==hwnd && !Desktop.IsIconic(hwnd) &&
               Desktop.IsWindowEnabled(hwnd);
    }
    static void Release(object value){
        if(value==null)return;
        try{if(Marshal.IsComObject(value))Marshal.ReleaseComObject(value);}
        catch(InvalidComObjectException){}
    }
    // Balance each acquired interface, including the intermediate collections.
    // Never FinalRelease an RCW that could be shared elsewhere in the STA.
    internal sealed class Temp : IDisposable {
        readonly List<object> refs=new List<object>(8);
        internal T Take<T>(T value) where T:class {refs.Add(value);return value;}
        internal void Clear(){
            for(int i=refs.Count-1;i>=0;--i)Release(refs[i]);
            refs.Clear();
        }
        public void Dispose(){Clear();}
    }
    // A Source represents one matched paragraph or table. The live anchor tracks
    // text edits; Word offsets are never derived from the displayed snippet.
    sealed class Live : IDisposable {
        internal W.Range Anchor,Title;
        internal int Start,Heading,Level;
        internal string Text;
        internal HighlightSpan[] Spans;
        public void Dispose(){Release(Anchor);Release(Title);Anchor=Title=null;}
        internal bool Same(Live b){
            return Start==b.Start&&Heading==b.Heading&&Level==b.Level&&Text==b.Text&&
                Spans.Length==b.Spans.Length&&Spans.Zip(b.Spans,(a,x)=>a.Same(x)).All(y=>y);
        }
    }
    // Word can return the same highlighted entry for a search starting inside
    // a TOC field. Never pass those positions to Find, even for the first hit.
    // All ranges here are half-open Word main-story offsets.
    internal static IEnumerable<Tuple<int,int>> SearchRanges(int start,int end,IEnumerable<Tuple<int,int>> tocs){
        int pos=start;
        foreach(var toc in tocs.OrderBy(z=>z.Item1)){
            if(toc.Item1>=end)break;
            if(toc.Item2<=pos||toc.Item2<=toc.Item1)continue;
            if(pos<toc.Item1)yield return Tuple.Create(pos,toc.Item1);
            pos=Math.Max(pos,toc.Item2);
            if(pos>=end)yield break;
        }
        if(pos<end)yield return Tuple.Create(pos,end);
    }
    internal static bool ValidMatch(int pos,int limit,int first,int last){
        return first>=pos && last>first && last<=limit;
    }
    sealed class Session : IDisposable {
        readonly WordReader owner;
        IntPtr hwnd;
        bool includeSections;
        W.Window window;
        readonly W.Document doc;
        internal W.Document Doc { get{return doc;} }
        internal readonly HashSet<IntPtr> Windows=new HashSet<IntPtr>();
        internal int Pid;
        W.Range previous;
        readonly List<Tuple<int,int>> tocs=new List<Tuple<int,int>>();
        List<Live> rows=new List<Live>(),buffer;
        IEnumerator<Live> scan;
        internal bool Scanning {get{return scan!=null;}}
        internal bool Started {get;private set;}
        int start,end,previousFrom=-1,previousTo=-1,seenRevision;
        long settling,localDue,knownActionUntil;
        bool saved,initial=true,dirty,verifyAfterResume;
        long possibleEdit;
        long nextWatch,nextFull,lastSent;
        long Now {get{return owner.Now;}}
        internal Session(WordReader owner,W.Document doc){
            this.owner=owner;this.doc=doc;saved=doc.Saved;
        }
        internal void Bind(IntPtr word,W.Window win){
            if(hwnd!=word){
                Release(previous);previous=null;previousFrom=previousTo=-1;
                seenRevision=owner.Revision(word);
            }
            hwnd=word;Pid=Desktop.Pid(word);Windows.Add(hwnd);
            Release(window);window=win;
        }
        internal bool Blocked;
        internal void Resume(bool body){
            includeSections=body;nextWatch=0;knownActionUntil=Now+900;
            possibleEdit=0;verifyAfterResume=Started&&!Scanning;
            // Keep the last good snapshot during a retry. A rebind to the
            // same document is neither a successful scan nor a manual retry.
            if(Started)Send(initial&&buffer!=null?buffer:rows,!initial&&scan==null&&nextFull!=0);
            if(Blocked)owner.status(hwnd,"读取中断，请刷新",true);
            else if(dirty)Indeterminate();
        }
        internal void Failed(bool paused){CancelScan();Blocked=paused;dirty=false;nextFull=0;}
        void Check(){
            if(owner.stopping)throw new OperationCanceledException();
        }
        static void Clear(List<Live> list){
            if(list!=null){foreach(var x in list)x.Dispose();list.Clear();}
        }
        void CancelScan(){
            if(scan!=null)scan.Dispose();
            scan=null;Clear(buffer);buffer=null;
        }
        public void Dispose(){
            CancelScan();Clear(rows);
            Release(previous);previous=null;
            Release(window);Release(doc);
        }
        void Send(List<Live> items,bool complete){
            Check();
            var marks=new List<Mark>();
            foreach(var group in items.OrderBy(x=>x.Start).GroupBy(x=>x.Heading)){
                var spans=group.SelectMany(x=>x.Spans).Where(x=>includeSections||x.InHeading).OrderBy(x=>x.Start).ToArray();
                if(spans.Length==0)continue;
                var first=group.First();
                marks.Add(new Mark{Start=first.Heading,Level=first.Level,Text=first.Text,Spans=spans,
                    Colors=spans.Select(x=>x.Color).Distinct().ToArray()});
            }
            owner.publish(hwnd,marks.ToArray(),complete,includeSections);lastSent=Now;
        }
        void Indeterminate(){
            dirty=true;
            nextFull=owner.Automatic?Now+3000:long.MaxValue;
            owner.status(hwnd,owner.Automatic?"待自动刷新":"可能有遗漏，请刷新",false);
            Diagnostic.Note("uncertain "+(owner.Automatic?"auto":"hint"));
        }
        internal int Tick(bool force,Pending request){
            Check();
            if(request!=null){
                owner.BeginRead();
                try{Go(request);}finally{owner.EndRead();}
            }
            if(dirty&&owner.Automatic!=(nextFull!=long.MaxValue))Indeterminate();
            if(scan==null && (force || !Started || Now>=nextFull)){
                owner.BeginRead();
                try{BeginScan();}finally{owner.EndRead();}
            }
            if(scan!=null){
                bool more;
                owner.BeginRead();
                try{more=scan.MoveNext();}finally{owner.EndRead();}
                if(more){
                    var item=scan.Current;
                    if(item!=null){
                        buffer.Add(item);
                        if(initial&&(buffer.Count==1||Now-lastSent>=320))Send(buffer,false);
                    }
                    return 1;
                }
                scan.Dispose();scan=null;
                Clear(rows);rows=buffer;buffer=null;
                initial=false;dirty=false;nextFull=long.MaxValue;nextWatch=0;
                Send(rows,true);
                knownActionUntil=Now+700;
                Diagnostic.Note("scan end");
            }
            if(Now>=nextWatch){
                Watch();
                nextWatch=Now+285;
            }
            return (int)Math.Max(5,Math.Min(300,Math.Min(nextFull,nextWatch)-Now));
        }
        void ReadTocs(Temp t){
                var list=t.Take(doc.TablesOfContents);
                tocs.Clear();
                int count=list.Count;
                for(int i=1;i<=count;i++){
                    var zone=t.Take(t.Take(list[i]).Range);
                    if(zone.StoryType==W.WdStoryType.wdMainTextStory)tocs.Add(Tuple.Create(zone.Start,zone.End));
                }
        }
        void BeginScan(){
            Started=true;dirty=false;possibleEdit=0;localDue=0;nextFull=long.MaxValue;
            seenRevision=owner.Revision(hwnd);
            settling=0;
            Diagnostic.Note("scan begin");
            using(var t=new Temp()){
                var current=t.Take(window.Document);
                if(!ReferenceEquals(current,doc))throw new OperationCanceledException();
                ReadTocs(t);
                var content=t.Take(doc.Content);
                start=content.Start;end=content.End;
            }
            buffer=new List<Live>();
            scan=Matches().GetEnumerator();
        }
        bool InToc(int position){
            return tocs.Exists(zone=>position>=zone.Item1 && position<zone.Item2);
        }

        IEnumerable<Live> Matches(){
            foreach(var range in SearchRanges(start,end,tocs)){
                Check();
                foreach(var hit in SearchBlock(range.Item1,range.Item2))yield return hit;
            }
        }
        W.Find OpenSearch(Temp t,int pos,int limit,out W.Range area){
            area=t.Take(doc.Range(pos,limit));
            var find=t.Take(area.Find);
            find.ClearFormatting();
            find.Text="";
            find.Forward=true;
            find.Wrap=W.WdFindWrap.wdFindStop;
            find.MatchWildcards=false;
            find.MatchWholeWord=false;
            find.Format=true;
            find.Highlight=-1;
            return find;
        }
        IEnumerable<Live> SearchBlock(int pos,int limit){
            using(var t=new Temp()){
                W.Range area;
                var find=OpenSearch(t,pos,limit,out area);
                bool recovered=false;
                // Highlight-only Find is private to this Range, never Selection.Find.
                while(pos<limit){
                    Check();
                    if(!find.Execute())yield break;
                    Check();
                    int first=area.Start,last=area.End;
                    if(!ValidMatch(pos,limit,first,last)){
                        // A field can pull Word back to a previous result. Try one
                        // fresh Range at the exact same boundary. Don't skip text
                        // or treat a truncated search as a complete document.
                        if(recovered)throw new InvalidOperationException("Word 查找范围未前进");
                        Diagnostic.Note("retry find range");
                        recovered=true;
                        t.Clear();
                        find=OpenSearch(t,pos,limit,out area);
                        continue;
                    }
                    recovered=false;
                    // A highlighted paragraph mark alone has no visible anchor.
                    // Skip it without opening its paragraph and formatting collections.
                    if(last==first+1&&area.Text=="\r"){
                        pos=last;
                        if(pos<limit)area.SetRange(pos,limit);
                        continue;
                    }
                    int next=last,coveredTableEnd=-1;
                    using(var batch=new Temp()){
                        var paragraphs=batch.Take(area.Paragraphs);
                        int n=paragraphs.Count;
                        for(int i=1;i<=n;++i){
                            Check();
                            Live hit=null;
                            using(var part=new Temp()){
                                var p=part.Take(paragraphs[i]);
                                var r=part.Take(p.Range);
                                int a=r.Start,b=r.End;
                                if(b<=first||a>=last||a<coveredTableEnd)continue;
                                next=Math.Max(next,b);
                                var tables=part.Take(r.Tables);
                                bool table=tables.Count>0;
                                if(table){
                                    // A Word Find starting inside a row can return the first
                                    // matching cell again. Read all colors once per table.
                                    r=part.Take(part.Take(tables[1]).Range);
                                    a=r.Start;b=r.End;
                                    coveredTableEnd=b;
                                    next=Math.Max(next,b);
                                }
                                hit=ReadPart(r,a,b,table,part);
                            }
                            yield return hit;
                        }
                    }
                    // Read/ReadPart collected every color in the matched paragraph
                    // (or table), including other runs and adjacent field results.
                    pos=next;
                    if(pos<limit)area.SetRange(pos,limit);
                }
            }
        }

        // GoTo is evaluated on a private range at the match. Word supplies the
        // preceding heading even if the corresponding branch is collapsed.
        W.Range PreviousHeading(int position,Temp t){
            while(position>0){
                Check();
                var origin=t.Take(doc.Range(position,position));
                object what=W.WdGoToItem.wdGoToHeading,which=W.WdGoToDirection.wdGoToPrevious,count=1;
                var point=t.Take(origin.GoTo(ref what,ref which,ref count));
                if(point==null||point.StoryType!=W.WdStoryType.wdMainTextStory)return null;
                var para=t.Take(t.Take(point.Paragraphs).First);
                var title=t.Take(para.Range);
                int at=title.Start;
                if(at<0||at>=position)return null;
                position=at;
                if(InToc(at)||t.Take(title.Tables).Count>0)continue;
                int level=(int)t.Take(title.ParagraphFormat).OutlineLevel;
                if(level>=1&&level<=9)return title;
            }
            return null;
        }
        static string Clean(string raw){return raw.Replace('\t',' ').Replace('\v',' ').Trim();}
        Live ReadPart(W.Range r,int a,int b,bool table,Temp t){
            if(InToc(a)||r.StoryType!=W.WdStoryType.wdMainTextStory)return null;
            var spans=new List<HighlightSpan>();
            var tmp=t.Take(r.Duplicate);
            if(table){
                // Skip unmarked subtrees in large tables. Split colored ranges
                // using actual Word paragraphs, not string indices or cell counts.
                var runs=new List<HighlightSpan>();
                Collect(tmp,a,b,runs);
                foreach(var run in runs){
                    tmp.SetRange(run.Start,run.End);
                    var ps=t.Take(tmp.Paragraphs);
                    int count=ps.Count;
                    for(int i=1;i<=count;i++){
                        var p=t.Take(t.Take(ps[i]).Range);
                        int x=Math.Max(run.Start,p.Start),y=Math.Min(run.End,TextEnd(p));
                        if(x<y)spans.Add(new HighlightSpan{Start=x,End=y,Color=run.Color});
                    }
                }
            }else Collect(tmp,a,TextEnd(r),spans);
            if(spans.Count==0)return null;
            int level=table?10:(int)t.Take(r.ParagraphFormat).OutlineLevel;
            bool own=level>=1&&level<=9;
            foreach(var hit in spans){
                tmp.SetRange(hit.Start,hit.End);
                hit.Text=Clean((tmp.Text??"").Replace("\a","").Replace("\r"," "));
                hit.InHeading=own;
            }
            spans.RemoveAll(x=>x.Text.Length==0);
            if(spans.Count==0)return null;
            W.Range title=own?r:PreviousHeading(a,t);
            if(title==null)return null;
            if(!own)level=(int)t.Take(title.ParagraphFormat).OutlineLevel;
            var name=((t.Take(title.ListFormat).ListString??"").Trim()+" "+Clean(title.Text??"")).Trim();
            if(name.Length==0)return null;
            return new Live{Start=a,Heading=title.Start,Level=level,Text=name,Spans=spans.ToArray(),
                Anchor=r.Duplicate,Title=title.Duplicate};
        }
        static int TextEnd(W.Range range){
            int b=range.End;
            var text=range.Text??"";
            // A cell terminator shows as CR + BEL but consumes one Word position.
            if(text.EndsWith("\r",StringComparison.Ordinal)||text.EndsWith("\r\a",StringComparison.Ordinal))--b;
            return b;
        }
        void Collect(W.Range r,int a,int b,List<HighlightSpan> spans){
            if(a>=b)return;
            Check();r.SetRange(a,b);
            int color=(int)r.HighlightColorIndex;
            if(color==(int)W.WdConstants.wdUndefined && b-a>1){
                int mid=a+(b-a)/2;
                Collect(r,a,mid,spans);Collect(r,mid,b,spans);
            }else if(color>=(int)W.WdColorIndex.wdBlack && color<=(int)W.WdColorIndex.wdGray25){
                var last=spans.Count==0?null:spans[spans.Count-1];
                if(last!=null&&last.End==a&&last.Color==color)last.End=b;
                else spans.Add(new HighlightSpan{Start=a,End=b,Color=color});
            }
        }
        // On length changes rebase only stored sources using their live Word
        // anchors. No scan of unmarked paragraphs. Re-read changed paragraphs below.
        bool Rebase(){
            bool moved=false;
            foreach(var x in rows.ToArray()){
                int pos=x.Anchor.Start,head=x.Title.Start;
                if(x.Anchor.End<=pos||x.Title.End<=head){
                    rows.Remove(x);x.Dispose();moved=true;continue;
                }
                int shift=pos-x.Start;
                if(shift==0&&head==x.Heading)continue;
                x.Spans=x.Spans.Select(z=>new HighlightSpan{Start=z.Start+shift,End=z.End+shift,
                    Color=z.Color,Text=z.Text,InHeading=z.InHeading}).ToArray();
                x.Start=pos;x.Heading=head;moved=true;
            }
            return moved;
        }
        bool Recheck(W.Range range,HashSet<int> visited,ref bool tooMany){
            if(range==null||range.StoryType!=W.WdStoryType.wdMainTextStory)return false;
            bool changed=false;
            using(var t=new Temp()){
                var paragraphs=t.Take(range.Paragraphs);
                int n=paragraphs.Count;
                if(n>128){tooMany=true;return false;}
                for(int i=1;i<=n;i++){
                    using(var part=new Temp()){
                        var r=part.Take(part.Take(paragraphs[i]).Range);
                        int a=r.Start;
                        if(visited.Contains(a))continue;
                        var tables=part.Take(r.Tables);
                        bool table=tables.Count>0;
                        if(table){
                            r=part.Take(part.Take(tables[1]).Range);a=r.Start;
                        }
                        if(!visited.Add(a))continue;
                        var old=rows.FirstOrDefault(x=>x.Start==a);
                        var item=ReadPart(r,a,r.End,table,part);
                        if(old==null&&item==null)continue;
                        if(old!=null&&item!=null&&old.Same(item)){item.Dispose();continue;}
                        if(old!=null){rows.Remove(old);old.Dispose();}
                        if(item!=null)rows.Add(item);
                        changed=true;
                    }
                }
            }
            return changed;
        }
        void Watch(){
            using(var t=new Temp()){
                var active=t.Take(window.Selection);
                if(active==null)return;
                var selection=t.Take(active.Range);
                var content=t.Take(doc.Content);
                if(selection==null||content==null)return;
                int length=content.End;
                bool isSaved=doc.Saved;
                bool firstEdit=saved&&!isSaved;
                saved=isSaved;
                bool resized=length!=end;
                if(resized&&length!=observedEnd){
                    observedEnd=length;localDue=Now+650;
                    // Postpone an outstanding automatic refresh while the user types,
                    // including the interval before the local edit settles.
                    if(dirty&&owner.Automatic)nextFull=Now+3000;
                }
                if(resized&&Now<localDue)return;
                int rev=owner.Revision(hwnd);
                bool resume=verifyAfterResume;
                verifyAfterResume=false;
                bool editSignal=firstEdit||rev!=seenRevision||resized;
                bool edited=editSignal||resume;
                if(possibleEdit>0&&Now-possibleEdit>550){
                    if(Interlocked.Read(ref owner.lastNavigation)<possibleEdit-950&&!edited)Indeterminate();
                    possibleEdit=0;
                }
                seenRevision=rev;
                int from=-1,to=-1;
                if(selection.StoryType==W.WdStoryType.wdMainTextStory){from=selection.Start;to=selection.End;}
                bool moved=from!=previousFrom||to!=previousTo;
                bool delayed=settling!=0&&Now>=settling;
                if(!moved&&!edited&&!delayed)return;
                if(delayed||edited)settling=0;
                if(moved&&!edited&&to>from)settling=Now+580;
                bool checkPrior=previous!=null&&(edited||previousTo>previousFrom&&moved);
                bool checkHere=from>=0&&(edited||delayed);
                if(checkHere||checkPrior||resized){
                    owner.BeginRead();
                    try{
                        var visited=new HashSet<int>();
                        bool changed=false,uncertain=false;
                        // Inserting (or replacing) text leaves the caret at the former
                        // end of the selection plus the exact story length delta.
                        bool localTyping=resized&&from>=0&&from==to&&previousFrom>=0&&
                            from-previousTo==length-end;
                        if(resized){end=length;observedEnd=0;localDue=0;changed=Rebase();ReadTocs(t);}
                        if(checkHere)changed|=Recheck(selection,visited,ref uncertain);
                        if(checkPrior)changed|=Recheck(previous,visited,ref uncertain);
                        if(changed){
                            knownActionUntil=Now+880;
                            Diagnostic.Note("local update sources="+visited.Count);
                            Send(rows,true);
                            if(dirty)Indeterminate();
                        }
                        // A batch operation or a change outside the known selections
                        // cannot be localized from an accessibility notification.
                        // The native pane also destroys its accessibility client when
                        // switching tabs. Wait for that UI event before treating an
                        // otherwise uncorroborated edit hint as an unknown change.
                        // A large selection alone, even Select All, is not a batch edit.
                        uncertain=uncertain&&editSignal;
                        bool unknown=edited&&!changed&&!localTyping&&(firstEdit||resized||from<0&&!resume);
                        if(changed||unknown||uncertain||localTyping)possibleEdit=0;
                        else if(edited&&!resume&&!moved&&from==to&&Now>knownActionUntil&&
                                Now-Interlocked.Read(ref owner.lastNavigation)>950)possibleEdit=Now;
                        if(uncertain||unknown)Indeterminate();
                        else if(dirty&&owner.Automatic&&edited)nextFull=Now+3000;
                    }finally{owner.EndRead();}
                }
                previousFrom=from;previousTo=to;
                if(moved||previous==null){
                    Release(previous);previous=null;
                    if(from>=0)previous=selection.Duplicate;
                }
            }
        }
        int observedEnd;
        void Go(Pending request){
            var list=initial&&buffer!=null?buffer:rows;
            var item=list.FirstOrDefault(x=>x.Heading==request.Mark.Start&&x.Text==request.Mark.Text&&
                x.Spans.Any(z=>z.Same(request.Span)));
            if(item!=null&&TrySelect(item,request.Span))return;
            Diagnostic.Note("stale jump");
            owner.status(hwnd,"标注已变化，请刷新",false);
        }
        bool TrySelect(Live item,HighlightSpan hit){
            using(var t=new Temp()){
                if(!Front(hwnd)||!ReferenceEquals(t.Take(window.Document),doc))return false;
                int a=hit.Start,b=hit.End;
                if(item.Anchor.Start!=item.Start||item.Title.Start!=item.Heading||b>item.Anchor.End||
                   a<item.Start||a>=b||InToc(a))return false;
                var dest=t.Take(doc.Range(a,b));
                if((int)dest.HighlightColorIndex!=hit.Color||Clean(dest.Text??"")!=hit.Text)return false;
                var app=t.Take(window.Application);
                var w=t.Take(app.ActiveWindow);
                if(w.Hwnd!=hwnd.ToInt32()||!ReferenceEquals(t.Take(w.Document),doc)||!Front(hwnd))return false;
                dest.Collapse(W.WdCollapseDirection.wdCollapseStart);
                dest.Select();
                object top=true;
                if(Front(hwnd))window.ScrollIntoView(dest,ref top);
                knownActionUntil=Now+950;
                Diagnostic.Note("jump start="+a+" end="+b+" color="+hit.Color);
            }
            nextWatch=0;return true;
        }
    }
}
