using System;
using System.Collections.Concurrent;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Pipes;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Text;
using System.Threading;
using Extensibility;
using Office=Microsoft.Office.Core;
using W=Microsoft.Office.Interop.Word;

[assembly:AssemblyTitle("Word 标注导航 · 功能区")]

namespace WordMarkNav {
    // RibbonX queries IDispatch on the add-in class for these callbacks.
    [ComVisible(true), Guid("7F9F69E2-99F0-48D2-AB10-A7BFA81F6F86")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonActions {
        [DispId(1)] void Loaded(Office.IRibbonUI bar);
        [DispId(2)] void Press(Office.IRibbonControl button);
        [DispId(3)] void IncludeBody(Office.IRibbonControl box,bool value);
        [DispId(4)] void Mode(Office.IRibbonControl menu,string id,int index);
        [DispId(5)] bool Checked(Office.IRibbonControl box);
        [DispId(6)] int Index(Office.IRibbonControl menu);
        [DispId(7)] string Caption(Office.IRibbonControl button);
        [DispId(8)] bool Enabled(Office.IRibbonControl button);
    }

    [ComVisible(true),Guid(Names.Guid),ProgId(Names.ProgID)]
    [ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(IRibbonActions))]
    public sealed class Ribbon : IRibbonActions, IDTExtensibility2, Office.IRibbonExtensibility {
        const string Xml=@"<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='Loaded'>
 <ribbon><tabs>
  <tab id='MarkNav23Tab' label='标注导航'>
   <group id='MarkNav23Commands' label='标注操作'>
    <button id='MarkNav23Open' size='large' imageMso='BookmarkInsert' getLabel='Caption' getEnabled='Enabled' onAction='Press' screentip='打开标注清单' supertip='在当前窗口显示高亮摘要，单击摘要直接定位原文。'/>
    <button id='MarkNav23Refresh' size='large' imageMso='ChartRefresh' label='立即刷新' getEnabled='Enabled' onAction='Press' screentip='重新查找当前文档中的全部标注'/>
    <button id='MarkNav23Pause' size='large' imageMso='MacroRecorderPause' getLabel='Caption' onAction='Press' screentip='暂停或继续所有 Word 窗口中的标注导航'/>
   </group>
   <group id='MarkNav23Options' label='查找设置'>
    <dropDown id='MarkNav23First' label='首次查找' sizeString='停止编辑后自动刷新' getSelectedItemIndex='Index' onAction='Mode' screentip='从下一份新文档开始应用'>
     <item id='MarkNav23Nav' label='打开导航窗格时'/>
     <item id='MarkNav23Doc' label='打开文档时'/>
     <item id='MarkNav23Manual' label='手动启用时'/>
    </dropDown>
    <dropDown id='MarkNav23Fallback' label='位置不明' sizeString='停止编辑后自动刷新' getSelectedItemIndex='Index' onAction='Mode' screentip='仅在无法确定改动位置时应用'>
     <item id='MarkNav23Hint' label='提示手动刷新'/>
     <item id='MarkNav23Auto' label='停止编辑后刷新'/>
    </dropDown>
    <checkBox id='MarkNav23Body' label='包含小节正文' getPressed='Checked' onAction='IncludeBody' screentip='包括小节正文和表格内的高亮'/>
   </group>
  </tab>
 </tabs></ribbon>
</customUI>";
        [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h,out int pid);
        [DllImport("user32.dll",CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h,StringBuilder dest,int count);

        Office.IRibbonUI bar;
        W.ApplicationEvents4_Event word;
        System.Windows.Forms.Timer timer;
        Bridge bridge;
        long current;
        bool paused,sections,enabled;
        string first="nav",fallback="hint";
        string state="";
        int ticks;

        public string GetCustomUI(string ribbonID) { Bridge.Log("get UI");return Xml; }
        public void OnConnection(object application,ext_ConnectMode mode,object instance,ref Array custom){
            try{
                Stop();
                bridge=new Bridge();
                Bridge.Log("connect");
                timer=new System.Windows.Forms.Timer { Interval=160 };
                timer.Tick+=Tick;
                timer.Start();
                try{
                    word=(W.ApplicationEvents4_Event)application;
                    word.WindowActivate+=Activated;
                }catch(Exception e){Bridge.Log("events "+e.HResult.ToString("X"));}
                current=Foreground();
                bridge.Post(current,"status");
            }catch(Exception e){Bridge.Log("connect "+e.HResult.ToString("X"));}
        }
        public void OnAddInsUpdate(ref Array custom){}
        public void OnStartupComplete(ref Array custom){}
        public void OnBeginShutdown(ref Array custom){Stop();}
        public void OnDisconnection(ext_DisconnectMode mode,ref Array custom){Stop();}
        public void Loaded(Office.IRibbonUI ui){
            bar=ui;
            Bridge.Log("loaded");
        }
        void Stop(){
            if(timer!=null){timer.Stop();timer.Dispose();timer=null;}
            if(word!=null){
                try{word.WindowActivate-=Activated;}catch{}
                word=null;
            }
            bar=null;
            if(bridge!=null){bridge.Close();bridge=null;}
        }
        void Activated(W.Document document,W.Window window){
            try{
                current=window.Hwnd;
                if(bridge!=null)bridge.Post(current,"status");
            }catch(Exception e){Bridge.Log("activate "+e.HResult.ToString("X"));}
        }
        // HWND reads do not query Word's document content or Selection.
        long Foreground(){
            var h=GetForegroundWindow();
            int pid;
            GetWindowThreadProcessId(h,out pid);
            if(bridge==null || pid!=bridge.Pid)return current;
            var name=new StringBuilder(24);
            GetClassName(h,name,name.Capacity);
            return name.ToString()=="OpusApp"?h.ToInt64():current;
        }
        void Tick(object sender,EventArgs args){
            try{
                var b=bridge;if(b==null)return;
                long handle=Foreground();
                if(current!=handle||++ticks>=6){
                    current=handle;ticks=0;
                    b.Post(current,"status");
                }
                var result=Interlocked.Exchange(ref b.Latest,null);
                if(result==null||result.Handle!=current||result.State==state)return;
                string[] a=result.State.Split(' ');
                if(a.Length!=6||a[0]!="OK")return;
                paused=a[1]=="1";sections=a[2]=="1";first=a[3];fallback=a[4];enabled=a[5]=="1";
                if(bar!=null)bar.Invalidate();
                state=result.State;
            }catch(Exception e){Bridge.Log("tick "+e.HResult.ToString("X"));}
        }
        void Send(Office.IRibbonControl control,string cmd){
            var b=bridge;
            if(b==null)return;
            current=Foreground();
            try{
                var window=control.Context as W.Window;
                if(window!=null)current=window.Hwnd;
            }catch{} // Protected view may not expose a Word.Window.
            state="";
            b.Post(current,cmd);
        }
        public void Press(Office.IRibbonControl button){
            try{
                switch(button.Id){
                    case "MarkNav23Open":Send(button,"open");break;
                    case "MarkNav23Refresh":Send(button,"refresh");break;
                    case "MarkNav23Pause":Send(button,"pause");break;
                }
            }catch(Exception e){Bridge.Log("press "+e.HResult.ToString("X"));}
        }
        public void IncludeBody(Office.IRibbonControl control,bool value){
            try{if(value!=sections)Send(control,"sections");}catch(Exception e){Bridge.Log("body "+e.HResult.ToString("X"));}
        }
        public void Mode(Office.IRibbonControl menu,string id,int index){
            try{
                string command;
                switch(id){
                    case "MarkNav23Nav":command="first-nav";break;
                    case "MarkNav23Doc":command="first-doc";break;
                    case "MarkNav23Manual":command="first-manual";break;
                    case "MarkNav23Hint":command="fallback-hint";break;
                    case "MarkNav23Auto":command="fallback-auto";break;
                    default:return;
                }
                Send(menu,command);
            }catch(Exception e){Bridge.Log("mode "+e.HResult.ToString("X"));}
        }
        public bool Checked(Office.IRibbonControl box){return sections;}
        public int Index(Office.IRibbonControl menu){
            try{
                if(menu.Id=="MarkNav23First")return first=="doc"?1:first=="manual"?2:0;
                return fallback=="auto"?1:0;
            }catch{return 0;}
        }
        public bool Enabled(Office.IRibbonControl button){
            try{return !paused&&(button.Id!="MarkNav23Refresh"||enabled);}catch{return false;}
        }
        public string Caption(Office.IRibbonControl button){
            try{
                if(button.Id=="MarkNav23Pause")return paused?"全部继续":"全部暂停";
            }catch{}
            return !enabled&&first=="manual"?"启用标注":"打开标注";
        }
    }

    // Worker owns no Office object. Never block Word's UI on a launch or IPC.
    internal sealed class Bridge {
        internal sealed class Result {internal string State;internal long Handle;}
        internal Result Latest;
        readonly ConcurrentQueue<Tuple<long,string>> pending=new ConcurrentQueue<Tuple<long,string>>();
        readonly AutoResetEvent wake=new AutoResetEvent(false);
        readonly string server,exe;
        internal readonly int Pid;
        volatile bool closing;
        readonly Stopwatch clock=Stopwatch.StartNew();
        long nextStart;
        static readonly string trace=Environment.GetEnvironmentVariable("YN_OFFICE_LOG");
        internal static void Log(string msg){
            if(String.IsNullOrEmpty(trace)||!trace.EndsWith(".log",StringComparison.OrdinalIgnoreCase))return;
            try{File.AppendAllText(trace,DateTime.Now.ToString("HH:mm:ss.fff ")+"Ribbon "+msg+Environment.NewLine,new UTF8Encoding(false));}catch{}
        }
        internal Bridge(){
            using(var p=Process.GetCurrentProcess()){Pid=p.Id;server="WordMarkNav23."+p.SessionId;}
            exe=Path.Combine(Path.GetDirectoryName(typeof(Ribbon).Assembly.Location),Names.Helper);
            new Thread(Run){Name="Word 标注导航通信",IsBackground=true}.Start();
        }
        internal void Post(long hwnd,string cmd){
            if(closing)return;
            if(cmd=="status"&&!pending.IsEmpty)return;
            if(cmd!="status")Log("command "+cmd);
            pending.Enqueue(Tuple.Create(hwnd,cmd));wake.Set();
        }
        internal void Close(){
            Log("disconnect");closing=true;wake.Set();
        }
        void Run(){
            try{
                while(!closing){
                    Tuple<long,string> item;
                    if(!pending.TryDequeue(out item)){wake.WaitOne();continue;}
                    string value=Exchange(item.Item1,item.Item2);
                    if(value!=null)Interlocked.Exchange(ref Latest,new Result{State=value,Handle=item.Item1});
                }
                Exchange(0,"disconnect");
            }catch(Exception e){Log("worker "+e.HResult.ToString("X"));}
            finally{wake.Dispose();}
        }
        string Exchange(long hwnd,string cmd){
            bool stopping=cmd=="disconnect";
            using(var pipe=new NamedPipeClientStream(".",server,PipeDirection.InOut,PipeOptions.Asynchronous,TokenImpersonationLevel.Identification)){
                try{
                    try{pipe.Connect(stopping?150:240);}
                    catch(TimeoutException){
                        if(closing||stopping)return null;
                        if(clock.ElapsedMilliseconds>=nextStart){
                            nextStart=clock.ElapsedMilliseconds+8000;
                            Start();
                        }
                        pipe.Connect(1800);
                    }
                    // Don't retry a command once written: pause and sections are toggles.
                    var data=Encoding.UTF8.GetBytes(String.Format(CultureInfo.InvariantCulture,"{0} {1} {2}\n",Pid,hwnd,cmd));
                    pipe.Write(data,0,data.Length);
                    var reply=new byte[128];
                    int used=0;
                    while(used<reply.Length){
                        var read=pipe.ReadAsync(reply,used,reply.Length-used);
                        if(!read.Wait(1200)||read.Result==0)return null;
                        used+=read.Result;
                        if(reply[used-1]==10)return Encoding.UTF8.GetString(reply,0,used).Trim('\uFEFF','\r','\n',' ');
                    }
                }catch(Exception e){Log("pipe "+e.HResult.ToString("X"));}
            }
            return null;
        }
        void Start(){
            if(closing||!File.Exists(exe))return;
            Log("launch helper");
            using(Process.Start(new ProcessStartInfo(exe,"--office "+Pid){
                UseShellExecute=false,CreateNoWindow=true,WindowStyle=ProcessWindowStyle.Hidden,
                WorkingDirectory=Path.GetDirectoryName(exe)
            })){}
        }
    }
}
