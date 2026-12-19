using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using F=System.Windows.Forms;
using W=Microsoft.Office.Interop.Word;

[assembly:AssemblyVersion("2.3.0.0")]
[assembly:AssemblyFileVersion("2.3.0.0")]
[assembly:AssemblyProduct("Word 标注导航")]
[assembly:AssemblyTitle("标注导航 · Word 功能区版")]
[assembly:AssemblyDescription("Word 桌面版原生导航的标题标记与标注清单")]
[assembly:ComVisible(false)]

internal static class Diagnostic {
    // Diagnostics are opt-in for the isolated test runner. No document text or path.
    static readonly object sync=new object();
    static string path;
    internal static void Start(bool test){
        var target=Environment.GetEnvironmentVariable(test?"YN_TEST_LOG":"YN_OFFICE_LOG");
        if(!string.IsNullOrEmpty(target)&&target.EndsWith(".log",StringComparison.OrdinalIgnoreCase))path=target;
    }
    internal static void Note(string s){
        if(path==null)return;
        lock(sync){try{File.AppendAllText(path,DateTime.Now.ToString("HH:mm:ss.fff ")+s+Environment.NewLine,Encoding.UTF8);}catch{}}
    }
}

internal static class Program {
    [STAThread]static int Main(string[] args){
        Desktop.Awareness(true);
        F.Application.EnableVisualStyles();
        F.Application.SetCompatibleTextRenderingDefault(false);
        long handle=0;
        bool testing=args.Length==2&&(args[0]=="--test-window"||args[0]=="--exit-test")&&long.TryParse(args[1],out handle)&&handle>0;
        var target=testing?(IntPtr)handle:IntPtr.Zero;
        int pid=0;
        bool office=args.Length==2&&args[0]=="--office"&&int.TryParse(args[1],out pid)&&OfficeBridge.IsWord(pid);
        if(args.Length!=0&&args[0]=="--office"&&!office)return 2;
        if(testing||office)Diagnostic.Start(testing);
        string id=@"Local\MarkNav.2.0."+(testing?handle.ToString():"desktop");
        bool stop=args.Length>0&&(args[0]=="--exit"||args[0]=="--exit-test");
        if(stop){
            if(args[0]=="--exit-test"&&!testing)return 2;
            try{using(var signal=EventWaitHandle.OpenExisting(id+".stop"))signal.Set();}catch(WaitHandleCannotBeOpenedException){}
            return 0;
        }
        bool first;
        using(var mutex=new Mutex(true,id,out first)){
            if(!first){
                if(!testing&&!office)try{using(var wake=EventWaitHandle.OpenExisting(id+".wake"))wake.Set();}catch(WaitHandleCannotBeOpenedException){}
                return 0;
            }
            try{
                using(var halt=new EventWaitHandle(false,EventResetMode.AutoReset,id+".stop"))
                using(var wake=new EventWaitHandle(false,EventResetMode.AutoReset,id+".wake"))
                using(var app=new Controller(target,halt,wake,office?pid:0)){
                    F.Application.ThreadException+=(s,e)=>app.Recover(e.Exception);
                    F.Application.Run(app);
                }
                return 0;
            }catch(Exception ex){
                Diagnostic.Note("startup "+ex.GetType().Name+" "+ex.HResult.ToString("X"));
                if(!testing&&!office)F.MessageBox.Show("无法启动标注导航。请确认正在使用 Windows 桌面版 Word。\n"+ex.Message,
                    "标注导航",F.MessageBoxButtons.OK,F.MessageBoxIcon.Error);
                return 1;
            }finally{mutex.ReleaseMutex();}
        }
    }
}
internal sealed class Controller : F.ApplicationContext {
    readonly F.Control dispatch=new F.Control();
    readonly F.Timer pulse=new F.Timer();
    readonly IntPtr restricted;
    readonly EventWaitHandle stop,wake;
    readonly F.NotifyIcon tray;
    readonly F.ContextMenuStrip menu;
    readonly F.ToolStripMenuItem summary,pause,sections;
    readonly string preference,settings;
    readonly OfficeBridge bridge;
    readonly bool launchedByWord;
    readonly HashSet<int> hosts=new HashSet<int>();
    long emptySince=-1;
    string first="nav",fallback="hint";
    sealed class Page {
        internal int Pid;
        internal IntPtr Editor;
        internal string First;
        internal bool Enabled,Open,Refresh;
        internal Surface Layer;
        internal bool Completed,Sections;
        internal Mark[] Snapshot;
        
    }
    readonly Dictionary<IntPtr,Page> pages=new Dictionary<IntPtr,Page>();
    Page page;
    long nextCheck;
    
    bool includeSections;
    readonly Icon icon;
    readonly WordReader reader;
    readonly DocumentEvents activity;
    readonly Navigation navigation;
    readonly HashSet<IntPtr> offered=new HashSet<IntPtr>();
    readonly Stopwatch clock=Stopwatch.StartNew();
    Surface surface;
    long nextTry,noticeUntil,aboutTime,hiddenAt,nextOffer;
    int hintCount,openFailures;
    bool paused,done,closing;
    IntPtr current,lastWord;
    View layout;
    string notice="",paneIssue="";
    Mark[] data=new Mark[0];
    public Controller(IntPtr limit,EventWaitHandle stopSignal,EventWaitHandle activate,int officePid){
        restricted=limit;stop=stopSignal;wake=activate;
        // The isolated test runner never reads or writes the user's preference.
        if(limit==IntPtr.Zero)
            preference=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"WordMarkNav","include-sections.txt");
        else {
            var testLog=Environment.GetEnvironmentVariable("YN_TEST_LOG");
            if(!String.IsNullOrEmpty(testLog)&&Path.IsPathRooted(testLog)&&testLog.EndsWith(".log",StringComparison.OrdinalIgnoreCase))
                preference=Path.Combine(Path.GetDirectoryName(testLog),"test-sections.txt");
        }
        try{includeSections=File.Exists(preference)&&File.ReadAllText(preference).Trim()=="1";}catch(IOException){}catch(UnauthorizedAccessException){}
        launchedByWord=officePid!=0;
        if(launchedByWord)hosts.Add(officePid);
        if(preference!=null)settings=Path.Combine(Path.GetDirectoryName(preference),limit==IntPtr.Zero?"options23.txt":"test-options.txt");
        try{
            if(File.Exists(settings)){
                var opts=File.ReadAllLines(settings);
                if(opts.Length>=2){
                    if(opts[0]=="manual"||opts[0]=="doc")first=opts[0];
                    if(opts[1]=="auto")fallback="auto";
                }
            }
        }catch(IOException){}catch(UnauthorizedAccessException){}
        Diagnostic.Note("sections="+includeSections+" first="+first+" fallback="+fallback);
        var dispatcherHandle=dispatch.Handle;
        reader=new WordReader((word,m,c,mode)=>Send(()=>{if(includeSections==mode)Publish(word,m,c);}),
            (word,s,pausedRead)=>Send(()=>Message(word,s,pausedRead)));
        reader.Automatic=fallback=="auto";activity=new DocumentEvents(reader);
        navigation=new Navigation((word,v,rows)=>Send(()=>Show(word,v,rows)),(word,s)=>Send(()=>{
            if(word!=current)return;
            paneIssue=s??"";SetTray();
        }));
        {
            menu=new F.ContextMenuStrip();
            menu.Font=new Font("Microsoft YaHei UI",9.5f);
            summary=new F.ToolStripMenuItem("正在等待 Word"){Enabled=false};
            menu.Items.Add(summary);menu.Items.Add(new F.ToolStripSeparator());
            menu.Items.Add("打开标注",null,(s,e)=>Open(current!=IntPtr.Zero?current:lastWord));
            menu.Items.Add("立即刷新",null,(s,e)=>Refresh(true));
            sections=new F.ToolStripMenuItem("包含小节正文"){Checked=includeSections};
            sections.Click+=(s,e)=>ChangeSections(!includeSections);
            menu.Items.Add(sections);
            pause=new F.ToolStripMenuItem("全部暂停");menu.Items.Add(pause);
            pause.Click+=(s,e)=>Toggle();
            menu.Items.Add("使用说明",null,(s,e)=>Help());
            menu.Items.Add(new F.ToolStripSeparator());
            if(!launchedByWord)menu.Items.Add("退出标注导航",null,(s,e)=>ExitThread());
            icon=Icon.ExtractAssociatedIcon(F.Application.ExecutablePath);
            tray=new F.NotifyIcon{Icon=icon??SystemIcons.Information,Text="Word 标注导航",ContextMenuStrip=menu,Visible=true};
            tray.MouseDoubleClick+=(s,e)=>{if(e.Button==F.MouseButtons.Left)Refresh(true);};
            tray.BalloonTipClicked+=(s,e)=>Help();
        }
        if(limit==IntPtr.Zero)bridge=new OfficeBridge((pid,h,cmd)=>{
            if(closing)return "STOP";
            return (string)dispatch.Invoke(new Func<string>(()=>Command(pid,h,cmd)));
        });
        pulse.Interval=48;pulse.Tick+=(s,e)=>Tick();pulse.Start();
        Diagnostic.Note("start");
    }
    void Send(Action action){
        if(closing)return;
        try{dispatch.BeginInvoke((Action)(()=>{if(!closing)action();}));}catch(InvalidOperationException){}
    }
    public void Recover(Exception ex){
        Diagnostic.Note("ui "+ex.GetType().Name+" "+ex.HResult.ToString("X"));
        if(closing)return;
        try{Detach();}catch{}
        nextTry=clock.ElapsedMilliseconds+900;
    }
    Page Remember(IntPtr word){
        if(word==IntPtr.Zero||!Desktop.IsWindow(word)||Desktop.Class(word)!="OpusApp")return null;
        Page item;
        if(!pages.TryGetValue(word,out item)){
            item=new Page{Pid=Desktop.Pid(word),First=first};
            pages.Add(word,item);
        }
        return item;
    }
    string Command(int pid,IntPtr h,string cmd){
        if(cmd=="disconnect"){
            hosts.Remove(pid);
            if(page!=null&&page.Pid==pid&&launchedByWord)Detach();
            return "OK";
        }
        hosts.Add(pid);emptySince=-1;
        var item=Remember(h);
        if(cmd!="status")Diagnostic.Note("ribbon "+cmd);
        switch(cmd){
            case "open":Open(h);break;
            case "refresh":if(!paused&&current==h&&item!=null&&item.Enabled)Refresh(false);break;
            case "pause":Toggle();break;
            case "sections":ChangeSections(!includeSections);break;
            case "first-doc":case "first-nav":case "first-manual":
                first=cmd.Substring(6);SaveOptions();break;
            case "fallback-auto":case "fallback-hint":
                fallback=cmd.Substring(9);reader.Automatic=fallback=="auto";SaveOptions();break;
        }
        return "OK "+(paused?"1":"0")+" "+(includeSections?"1":"0")+" "+first+" "+fallback+" "+(item!=null&&item.Enabled?"1":"0");
    }
    void SaveOptions(){
        if(settings==null)return;
        try{
            Directory.CreateDirectory(Path.GetDirectoryName(settings));
            File.WriteAllLines(settings,new[]{first,fallback},Encoding.ASCII);
        }catch(Exception ex)when(ex is IOException||ex is UnauthorizedAccessException){
            Balloon("设置已生效，无法保存到本机。");
        }
    }
    void Open(IntPtr h){
        if(paused||h==IntPtr.Zero)return;
        var p=Remember(h);if(p==null)return;
        p.Open=p.Enabled=true;offered.Remove(h);openFailures=0;
        if(current==h){
            reader.SetTarget(h,includeSections,true);
            Offer(h);Render();
        }
    }
    void Toggle(){
        paused=!paused;
        if(paused)Detach();
        if(pause!=null)pause.Text=paused?"全部继续":"全部暂停";
        SetTray();
    }
    void Help(){
        F.MessageBox.Show("在 Word 的“标注导航”选项卡选择首次查找时机。默认在打开导航窗格后查找。\n\n"+
            "在“标注”清单中点击章节可展开或收起，点击带颜色的摘要可定位原文。勾选“包含小节正文”可查看正文和表格中的标记。\n\n"+
            "改动范围不明确时，可选择提示手动刷新或停止编辑后自动刷新。“全部暂停”对所有窗口生效。"+
            "\n\nWord 标注导航 2.3  ·  仅在本机处理文档","Word 标注导航",F.MessageBoxButtons.OK,F.MessageBoxIcon.Information);
    }
    void ChangeSections(bool enabled){
        if(includeSections==enabled||closing)return;
        includeSections=enabled;
        sections.Checked=enabled;
        Diagnostic.Note("sections="+enabled);
        if(preference!=null){
            try{
                Directory.CreateDirectory(Path.GetDirectoryName(preference));
                File.WriteAllText(preference,enabled?"1":"0",Encoding.ASCII);
            }catch(Exception ex) when (ex is IOException || ex is UnauthorizedAccessException){
                Balloon("切换已生效，未能保存设置。下次启动时请重新选择。");
            }
        }
        if(surface!=null)surface.ConfigureSections(enabled,ChangeSections);
        if(current!=IntPtr.Zero){
            data=new Mark[0];done=false;notice="";
            reader.SetTarget(current,enabled,page.Enabled);
            navigation.Request(current,data,true);
            Render();
        }
        SetTray();
    }
    void SetTray(){
        if(tray==null||closing)return;
        string state=paused?"已暂停":current==IntPtr.Zero?"请切回 Word 文档":
            paneIssue!=""?paneIssue:notice!=""?notice:page!=null&&!page.Enabled?"等待启用":done?"标注章节  "+data.Length:"正在查找标注";
        summary.Text=state;
        string text="Word 标注导航  ·  "+state;if(text.Length>60)text=text.Substring(0,59);
        if(tray.Text!=text)tray.Text=text;
    }
    void Balloon(string msg){
        if(tray==null||closing||restricted!=IntPtr.Zero||hintCount>=3)return;
        hintCount++;tray.ShowBalloonTip(4000,"Word 标注导航",msg,F.ToolTipIcon.Info);
    }
    void Refresh(bool fromTray){
        if(paused)return;
        if(fromTray&&current==IntPtr.Zero){
            if(lastWord!=IntPtr.Zero&&pages.ContainsKey(lastWord))pages[lastWord].Refresh=true;
            return;
        }
        if(current==IntPtr.Zero||!page.Enabled)return;
        notice="";noticeUntil=0;reader.Refresh();
        navigation.Request(current,data,true);Render();SetTray();
    }
    void Message(IntPtr word,string msg,bool pausedRead){
        if(word!=current||current==IntPtr.Zero)return;
        notice=msg??"";noticeUntil=pausedRead||notice.Contains("可能有遗漏")||notice.Contains("待自动刷新")?long.MaxValue:clock.ElapsedMilliseconds+4500;
        if(pausedRead)done=false;
        Diagnostic.Note("reader status chars="+notice.Length);
        Render();SetTray();
    }
    void Jump(Mark mark,HighlightSpan span){
        if(current==IntPtr.Zero || Desktop.GetForegroundWindow()!=current || !data.Contains(mark))return;
        reader.Jump(mark,span);
    }
    void Render(){
        if(surface==null||layout==null||layout.Word!=current||Desktop.GetForegroundWindow()!=current||Desktop.IsIconic(current)){
            if(surface!=null)surface.Hide();return;
        }
        if(!page.Enabled){surface.Hide();return;}
        surface.Update(layout,data,done,notice);
        if(page.Open){surface.OpenList();if(surface.Opened)page.Open=false;}
    }
    void Publish(IntPtr word,Mark[] rows,bool complete){
        if(word!=current||word==IntPtr.Zero||rows==null)return;
        page.Enabled=true;page.Snapshot=rows;page.Sections=includeSections;page.Completed=complete;
        Diagnostic.Note("marks n="+rows.Length+" complete="+complete+" spans="+rows.Sum(x=>x.Spans.Length));
        if(noticeUntil==long.MaxValue){notice="";noticeUntil=0;}
        done=complete;data=rows;
        navigation.Request(word,data);
        Render();SetTray();
    }
    void Show(IntPtr word,View v,Mark[] rows){
        if(word!=current||word==IntPtr.Zero)return;
        if(v!=null && data!=rows)return;
        if(v==null||layout==null||layout.Active!=v.Active)reader.PaneChanged();
        layout=v;
        if(layout==null){surface.Hide();return;}
        if(layout.Dpi<72)return;
        Render();
    }
    void Attach(IntPtr word){
        current=lastWord=word;hiddenAt=0;paneIssue=notice="";data=new Mark[0];done=false;
        openFailures=0;nextOffer=0;
        page=Remember(word);
        page.Editor=FindDocument(word);
        if(page.Snapshot!=null&&page.Sections==includeSections){data=page.Snapshot;done=page.Completed;}
        if(page.Layer==null)page.Layer=new Surface(Jump,()=>Refresh(false));
        surface=page.Layer;
        surface.ConfigureSections(includeSections,ChangeSections);
        if(page.Open)Offer(word);
        if(page.First=="doc"||page.First=="nav"&&Desktop.WorkPane(word)!=IntPtr.Zero)page.Enabled=true;
        activity.Attach(word);
        navigation.Request(word,data);reader.SetTarget(word,includeSections,page.Enabled);SetTray();
        if(page.Refresh){page.Refresh=false;Refresh(false);}
        Diagnostic.Note("attached");
    }
    void Detach(){
        activity.Detach();
        reader.SetTarget(IntPtr.Zero);navigation.Request(IntPtr.Zero,new Mark[0]);
        current=IntPtr.Zero;layout=null;hiddenAt=0;
        if(surface!=null){surface.Hide();surface=null;}
        page=null;
        data=new Mark[0];notice=paneIssue="";done=false;
        SetTray();
    }
    void Offer(IntPtr word){
        if(offered.Contains(word))return;
        nextOffer=clock.ElapsedMilliseconds+800;
        if(Desktop.WorkPane(word)!=IntPtr.Zero){offered.Add(word);return;}
        // A Word Start screen or a document still loading can already be foreground.
        // Do not consume the per-window offer until its editing surface exists.
        if(FindDocument(word)==IntPtr.Zero)return;
        offered.Add(word);
        var t=new Thread(()=>OpenPane(word)){IsBackground=true,Name="Open Word navigation"};
        t.SetApartmentState(ApartmentState.STA);t.Start();
    }
    void OpenPane(IntPtr word){
        bool connected=false;
        try{
            if(Desktop.GetForegroundWindow()!=word || !Desktop.IsWord(word))return;
            var h=FindDocument(word);if(h==IntPtr.Zero)return;
            object o;var id=new Guid("00020400-0000-0000-C000-000000000046");
            int hr=AccessibleObjectFromWindow(h,0xFFFFFFF0,ref id,out o);
            if(hr<0||o==null)return;
            using(var refs=new WordReader.Temp()){
                var window=(W.Window)refs.Take(o);
                var active=refs.Take(refs.Take(window.Application).ActiveWindow);
                if(Desktop.GetForegroundWindow()!=word || window.Hwnd!=word.ToInt32() ||
                   active.Hwnd!=word.ToInt32())return;
                if(!window.DocumentMap)window.DocumentMap=true;
                connected=true;
            }
        }catch(Exception e){Diagnostic.Note("pane "+e.HResult.ToString("X"));}
        finally{
            if(!connected)Send(()=>{
                if(current!=word || ++openFailures<3)offered.Remove(word);
            });
        }
    }
    delegate bool WindowProc(IntPtr h,IntPtr l);
    [DllImport("user32.dll")]static extern bool EnumChildWindows(IntPtr w,WindowProc proc,IntPtr l);
    [DllImport("oleacc.dll")]static extern int AccessibleObjectFromWindow(IntPtr h,uint obj,ref Guid id,[MarshalAs(UnmanagedType.Interface)]out object result);
    static IntPtr FindDocument(IntPtr word){
        IntPtr h=IntPtr.Zero;
        EnumChildWindows(word,(child,l)=>{if(Desktop.IsWindowVisible(child)&&Desktop.Class(child)=="_WwG"){h=child;return false;}return true;},IntPtr.Zero);
        return h;
    }
    void Tick(){
        long now=clock.ElapsedMilliseconds;
        if(closing)return;
        if(stop.WaitOne(0)|| (restricted!=IntPtr.Zero&&!Desktop.IsWindow(restricted))){ExitThread();return;}
        if(wake.WaitOne(0))Help();
        if(now>=aboutTime){
            aboutTime=now+700;
            foreach(var k in pages.Keys.ToArray()){
                var entry=pages[k];
                // Word may retain an empty frame after closing the last document.
                // A destroyed editor must not transfer its snapshot to the next file.
                if(Desktop.IsWindow(k)&&Desktop.Pid(k)==entry.Pid&&Desktop.Class(k)=="OpusApp"&&
                    (entry.Editor==IntPtr.Zero||Desktop.IsWindow(entry.Editor)))continue;
                if(k==current)Detach();
                if(entry.Layer!=null)entry.Layer.Dispose();
                pages.Remove(k);offered.Remove(k);
            }
            hosts.RemoveWhere(pid=>!OfficeBridge.IsWord(pid));
            if(launchedByWord&&hosts.Count==0){
                if(emptySince<0)emptySince=now;
                if(now-emptySince>=1250){ExitThread();return;}
            }
        }
        if(paused||now<nextTry)return;
        var fg=Desktop.GetForegroundWindow();
        if(fg==IntPtr.Zero||fg!=current||Desktop.IsIconic(fg)||!Desktop.IsWindowEnabled(fg)){
            if(current!=IntPtr.Zero){
                if(surface!=null)surface.Hide();
                if(hiddenAt==0)hiddenAt=now;
                bool other=fg!=IntPtr.Zero&&fg!=current&&Desktop.Class(fg)=="OpusApp";
                if(!other&&now-hiddenAt<480&&Desktop.IsWindow(current))return;
                Detach();
            }
            if(fg!=IntPtr.Zero&&(restricted==IntPtr.Zero||fg==restricted)&&Desktop.IsWord(fg)&&
                (!launchedByWord||hosts.Contains(Desktop.Pid(fg)))&&FindDocument(fg)!=IntPtr.Zero)Attach(fg);
            else nextTry=now+130;
            return;
        }
        if(hiddenAt!=0){
            hiddenAt=0;navigation.Request(current,data,true);Render();
        }
        if(page.Open&&now>=nextOffer&&!offered.Contains(current)&&openFailures<3)Offer(current);
        if(now>=nextCheck){
            nextCheck=now+220;
            if(!page.Enabled&&page.First=="nav"&&Desktop.WorkPane(current)!=IntPtr.Zero){
                page.Enabled=true;reader.SetTarget(current,includeSections,true);
                navigation.Request(current,data,true);SetTray();Render();
            }
            
        }
        if(notice!=""&&now>noticeUntil){notice="";Render();SetTray();}
    }
    protected override void Dispose(bool disposing){
        if(disposing&&!closing){
            closing=true;
            pulse.Stop();pulse.Dispose();
            if(tray!=null){tray.Visible=false;tray.Dispose();menu.Dispose();if(icon!=null)icon.Dispose();}
            activity.Detach();navigation.Dispose();reader.Dispose();
            if(bridge!=null)bridge.Dispose();
            foreach(var entry in pages.Values)if(entry.Layer!=null)entry.Layer.Dispose();
            dispatch.Dispose();
        }
        base.Dispose(disposing);
    }
}
