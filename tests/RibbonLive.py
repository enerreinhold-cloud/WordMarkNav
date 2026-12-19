"""Live Word/COM Ribbon tests. Use only the new Word instance and private example copies."""
from pathlib import Path
import argparse, ctypes as c, os, shutil, time, subprocess, gc, tempfile, json, re
import win32gui as gui, win32api, pythoncom, win32com.client as client, win32process, psutil
import WordSmoke as S
from WordSmoke import wait, windows, owner, require, sha, now, fixture, fixture_sha, center
from PIL import ImageGrab
u=c.windll.user32
def log(*x):
    line=' '.join(str(i) for i in x)
    print(line,flush=True)
    with results.open('a',encoding='utf8') as stream: print(time.strftime('%H:%M:%S'),line,file=stream)
def events():
    return trace.read_text(encoding='utf-8-sig',errors='replace') if trace.exists() else ''
def scans():
    return events().count('scan begin')
def complete():
    return events().count('scan end')
def getnative(h):
    from uuid import UUID
    guid=(c.c_byte*16).from_buffer_copy(UUID('00020400-0000-0000-C000-000000000046').bytes_le)
    obj=c.c_void_p()
    hr=c.windll.oleacc.AccessibleObjectFromWindow(c.c_void_p(h),0xFFFFFFF0,c.byref(guid),c.byref(obj))
    if hr or not obj.value:return None
    try:
        return client.Dispatch(pythoncom.ObjectFromAddress(obj.value,pythoncom.IID_IDispatch))
    finally:
        vt=c.cast(obj,c.POINTER(c.POINTER(c.c_void_p))).contents
        c.WINFUNCTYPE(c.c_ulong,c.c_void_p)(vt[2])(obj)

def firstwindow(proc):
    if proc.poll()!=None: raise RuntimeError('Isolated Word exited')
    for top in windows(0,lambda x:owner(x)==proc.pid and gui.GetClassName(x)=='OpusApp'):
        for h in windows(top,lambda x:gui.GetClassName(x)=='_WwG'):
            try:
                win=getnative(h)
                if win is not None and int(win.Hwnd)==top:return win
            except Exception:pass
    return None
def wordwindows(pid):
    return windows(0,lambda x:owner(x)==pid and gui.GetClassName(x)=='OpusApp')
def bring(h):
    if gui.IsIconic(h):gui.ShowWindow(h,9)
    if gui.GetForegroundWindow()!=h:
        try:gui.SetForegroundWindow(h)
        except Exception:pass
    wait(lambda:gui.GetForegroundWindow()==h,'isolated Word foreground',10)
def helper():
    return next((p for p in psutil.process_iter(['name']) if p.info['name']=='Word标注导航.exe'),None)
def form(suffix):
    proc=helper()
    if not proc:return None
    return next(iter(windows(0,lambda x:owner(x)==proc.pid and gui.GetWindowText(x)=='YellowNav.'+suffix)),None)
S.OBSERVER=r"""
[Console]::InputEncoding=[Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, WindowsBase
$a=[System.Windows.Automation.AutomationElement]
$sc=[System.Windows.Automation.TreeScope]
while ($line=[Console]::ReadLine()) {
 try {
   $q=$line.Split('|')
   $root=$a::FromHandle([IntPtr]([long]$q[0]))
   $result=@{}
   $cond=[System.Windows.Automation.PropertyCondition]::new($a::NameProperty,$q[1])
   $node=$root.FindFirst($sc::Descendants,$cond)
   if($node) {
       $rect=$node.Current.BoundingRectangle
       $result.box=@([int]$rect.Left,[int]$rect.Top,[int]$rect.Right,[int]$rect.Bottom)
       $result.cls=$node.Current.ClassName
       $result.enabled=$node.Current.IsEnabled
       $result.kind=$node.Current.ControlType.ProgrammaticName
       if($q[2] -eq 'activate'){
          $pattern=$null
          foreach($x in @('SelectionItem','Invoke','Toggle','ExpandCollapse')){
            $kind=([type]("System.Windows.Automation."+$x+"Pattern"))::Pattern
            if($node.TryGetCurrentPattern($kind,[ref]$pattern)){
               switch($x){
                  'SelectionItem' {$pattern.Select()}
                  'Invoke' {$pattern.Invoke()}
                  'Toggle' {$pattern.Toggle()}
                  'ExpandCollapse' {$pattern.Expand()}
               }
               $result.method=$x
               break
            }
          }
       }
   }
   [Console]::WriteLine(($result | ConvertTo-Json -Compress))
 } catch { [Console]::WriteLine('{"error":true}') }
}
"""
def ui(h,name,activate=False):
    require(owner(h)==pid,'wrong window')
    return observer.geometry(str(h)+'|'+name+'|'+('activate' if activate else 'read'))
def choose(h,name):
    bring(h)
    info=wait(lambda:ui(h,name),'visible '+name,6)
    require(info['enabled'],'disabled '+name)
    ans=ui(h,name,True)
    if 'method' not in ans:
        point=center(ans['box'])
        target=gui.WindowFromPoint(point)
        require(target and owner(target)==pid,'control obscured')
        x,y=gui.ScreenToClient(target,point); data=win32api.MAKELONG(x,y)
        for m,k in ((0x200,0),(0x201,1),(0x202,0)):
            gui.PostMessage(target,m,k,data);time.sleep(.05)
    time.sleep(.38)
    return ans
def save_ribbon(h):
    bring(h)
    r=gui.GetWindowRect(h)
    bbox=(r[0]+15,r[1]+int(47*u.GetDpiForWindow(h)/96),min(r[2]-20,r[0]+int(1040*u.GetDpiForWindow(h)/96)),r[1]+int(188*u.GetDpiForWindow(h)/96))
    for x in range(bbox[0]+1,bbox[2],25):
        for y in range(bbox[1]+1,bbox[3],22):
            require(owner(gui.WindowFromPoint((x,y)))==pid,'ribbon obscured')
    ImageGrab.grab(bbox=bbox,all_screens=True).save(out/'ribbon.png')
def test(word,d,h,tmp):
    global observer
    addin=word.COMAddIns.Item('WordMarkNav.Ribbon23')
    log('COM connected',addin.Connect,'Word',word.Build)
    require(addin.Connect,'COM add-in did not connect')
    wait(helper,'helper process',9)
    observer=S.Observer()
    log('native tab',choose(h,'标注导航'))
    time.sleep(.75)
    for name in ['打开标注','立即刷新','全部暂停','首次查找','位置不明','包含小节正文']:
        log(name,ui(h,name))
    save_ribbon(h)
    log('open',choose(h,'打开标注'))
    wait(lambda:form('List'),'ribbon opens overlay',10)
    log('PASS ribbon open')
    def toggle(name,option,cmd):
        old=events().count('ribbon '+cmd)
        choose(current,name)
        choose(current,option)
        wait(lambda:events().count('ribbon '+cmd)>old,'command '+cmd)
        log('PASS mode',option)
    def openfile(label):
        nonlocal current
        path=tmp/(label+'.docx')
        shutil.copyfile(fixture,path)
        item=word.Documents.Open(str(path),ConfirmConversions=False,ReadOnly=True,AddToRecentFiles=False,Visible=True)
        docs.append(item)
        item.Activate()
        current=int(item.ActiveWindow.Hwnd)
        require(owner(current)==pid and Path(item.FullName)==path,'unexpected document')
        bring(current)
        time.sleep(1.2)
        choose(current,'标注导航')
        log(label,'map',item.ActiveWindow.DocumentMap,'scans',scans())
        return item
    def expect(n,reason,delay=.7):
        time.sleep(delay)
        require(scans()==n,reason+' expected '+str(n)+' scans, observed '+str(scans()))
        log('PASS',reason,'total full scans',scans())
    def openmap(item,value):
        item.ActiveWindow.DocumentMap=value
        time.sleep(.8)
    def activate(item):
        nonlocal current
        item.Activate()
        current=int(item.ActiveWindow.Hwnd)
        bring(current)
        time.sleep(.75)
    current=h
    docs=[]
    try:
        if args.release:
            # Run only package-specific checks. Other Ribbon settings are verified separately.
            base=scans()
            a=openfile('Release')
            choose(current,'打开标注')
            wait(lambda:complete()==base+1 and form('List') and 'marks n=7 complete=True spans=9' in events(),'release list')
            p=helper()
            root=Path(os.environ['LOCALAPPDATA'])/'WordMarkNav'/'2.3'
            require(Path(p.exe())==root/'Word标注导航.exe','unexpected helper location')
            log('PASS installed helper sha256',sha(Path(p.exe())))
            t=S.Smoke(Path(p.exe()),out,Path(a.FullName))
            t.before=before_launch
            t.h=current
            t.pid=pid
            t.doc=a
            t.word=word
            class Helper:
                pid=p.pid
                returncode=None
                def poll(self):return None if p.is_running() else 0
            t.app=Helper()
            t.dpi=u.GetDpiForWindow(current)
            t.bar=wait(lambda:t.child(current,'MsoCommandBar',('导航','Navigation')),'active navigation')
            t.logfile=results
            t.group_click(3)
            t.group_colors(['Y','YG','C','YM','Y','M','Y','R','C'],'release-details',save=True)
            t.group_click(5)
            wait(lambda:word.Selection.Start==word.Selection.End==157,'jump to table cell')
            log('PASS installed click lands on exact table highlight')
            t.restore_minimized(trace)
            t.group_click(3)
            a.Range(50,52).Select()
            time.sleep(.8)
            before=len(events())
            a.Range(50,52).HighlightColorIndex=4
            wait(lambda:'marks n=7 complete=True spans=10' in events()[before:],'local edit under Ribbon')
            expect(base+1,'installed integration local edit',1)
            t.group_colors(['YG','YG','C','YM','Y','R','C'],'release-local')
            # Word can release an untouched initial blank when the first file opens.
            # Use a second private file as the switch target.
            refdoc=openfile('Reference')
            if not refdoc.ActiveWindow.DocumentMap:openmap(refdoc,True)
            wait(lambda:complete()==base+2,'reference list')
            activate(a)
            expect(base+2,'switch back to edited document')
            t.bar=wait(lambda:t.child(current,'MsoCommandBar',('导航','Navigation')),'returned navigation')
            if not form('List'):choose(current,'打开标注')
            t.group_colors(['YG','YG','C','YM','Y','R','C'],'release-edited-cache')
            return
        toggle('位置不明','停止编辑后刷新','fallback-auto')
        toggle('位置不明','提示手动刷新','fallback-hint')
        toggle('首次查找','手动启用时','first-manual')
        openmap(d,False)
        baseline=scans()
        a=openfile('A')
        openmap(a,True)
        expect(baseline,'manual mode waits even with navigation open')
        require(not ui(current,'立即刷新')['enabled'],'refresh should wait for enablement')
        choose(current,'启用标注')
        wait(lambda:complete()==baseline+1 and form('List'),'manual open')
        wait(lambda:'marks n=7 complete=True spans=9' in events(),'full content')
        expect(baseline+1,'one scan on manual enable')
        for count,detail in [(6,7),(7,9)]:
            before=len(events())
            choose(current,'包含小节正文')
            wait(lambda:f'marks n={count} complete=True spans={detail}' in events()[before:],'filter changed')
        expect(baseline+1,'toggle body twice from cached data')
        choose(current,'全部暂停')
        wait(lambda:not form('List'),'pause hides list')
        require(not ui(current,'立即刷新')['enabled'],'pause disables refresh')
        choose(current,'全部继续')
        expect(baseline+1,'pause/resume')
        choose(current,'立即刷新')
        wait(lambda:complete()==baseline+2,'manual refresh')
        expect(baseline+2,'one explicit refresh')
        toggle('首次查找','打开文档时','first-doc')
        openmap(a,False)
        b=openfile('B')
        require(not b.ActiveWindow.DocumentMap,'B unexpectedly had navigation open')
        wait(lambda:complete()==baseline+3,'on document open')
        expect(baseline+3,'document-open mode, pane remains closed')
        toggle('首次查找','打开导航窗格时','first-nav')
        cdoc=openfile('C')
        require(not cdoc.ActiveWindow.DocumentMap,'C unexpectedly had navigation open')
        expect(baseline+3,'default mode waits for navigation')
        openmap(cdoc,True)
        wait(lambda:complete()==baseline+4,'on navigation open')
        expect(baseline+4,'default starts on navigation open')
        for doc in [a,b,cdoc,a]:activate(doc)
        expect(baseline+4,'switch documents A B C A')
        openmap(a,True)
        ax=a.ActiveWindow
        second=ax.NewWindow()
        bring(int(second.Hwnd))
        expect(baseline+4,'second window on same document',1.6)
        second.Close()
        activate(a)
        expect(baseline+4,'back to original window')
        log('PASS installed ribbon behavior')
    finally:
        for item in reversed(docs):
            if Path(item.FullName).parent==tmp and owner(item.ActiveWindow.Hwnd)==pid:item.Close(0)
        docs.clear()

if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('out',type=Path)
    parser.add_argument('--release',action='store_true',help='Short test of the installed helper and jumps')
    parser.add_argument('--word',type=Path,default=Path(os.environ['ProgramFiles'])/'Microsoft Office/root/Office16/WINWORD.EXE')
    args=parser.parse_args()
    u.SetThreadDpiAwarenessContext(c.c_void_p(-4))
    out=args.out.resolve()
    out.mkdir(exist_ok=True,parents=True)
    trace=out/'office.log'
    results=out/'verify.log'
    require(not helper(),'Another helper running')
    require(sha(fixture)==fixture_sha and not trace.exists(),'Use fresh output and verified fixture')
    env=dict(os.environ,YN_OFFICE_LOG=str(trace))
    exe=args.word.resolve()
    before_launch=set(win32process.EnumProcesses())
    proc=subprocess.Popen([str(exe),'/x','/w'],env=env)
    pid=proc.pid
    observer=word=d=win=orig=None
    with tempfile.TemporaryDirectory(prefix='MarkRibbon-') as tmp:
        try:
            win=wait(lambda:firstwindow(proc),'own blank Word editor',25,.25)
            h=int(win.Hwnd);bring(h)
            word=win.Application;d=win.Document
            time.sleep(1.1)
            wait(lambda:owner(h)==pid and word.Documents.Count==1 and not d.Path and d.Content.End==1,'isolated blank window')
            word.AutomationSecurity=3
            orig=win.DocumentMap
            time.sleep(1.3)
            log('installed helper',bool(helper()),'map',orig,'scans',scans())
            test(word,d,h,Path(tmp))
        finally:
            if observer:observer.close()
            if word and d and gui.IsWindow(h) and owner(h)==pid and word.Documents.Count:
                if d.Name.startswith(('文档','Document')) and not d.Path and d.Content.End==1:
                    if orig is not None:win.DocumentMap=orig
                    if word.Documents.Count==1:
                        if d.Saved:gui.PostMessage(h,0x10,0,0)
                        else:word.Quit(0)
                    else:d.Close(0)
            win=d=word=None
            gc.collect()
            time.sleep(1)
            remaining=wordwindows(pid)
            if (proc.poll() is None and len(remaining)==1 and gui.GetWindowText(remaining[0])=='Word'
                and not windows(remaining[0],lambda ch:gui.GetClassName(ch)=='_WwG')):
                gui.PostMessage(remaining[0],0x10,0,0)
    try:proc.wait(14)
    except subprocess.TimeoutExpired:
        remaining=wordwindows(pid)
        require(len(remaining)==1 and gui.GetWindowText(remaining[0])=='Word' and
                not windows(remaining[0],lambda ch:gui.GetClassName(ch)=='_WwG'),'Unexpected Word state')
        gui.PostMessage(remaining[0],0x10,0,0)
        proc.wait(15)
    wait(lambda:not helper(),'helper shutdown',12)
    log('PASS Word and helper exited')
