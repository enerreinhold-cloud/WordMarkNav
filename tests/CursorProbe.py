"""Compare Windows cursor shape over an isolated Word sample. No global clicks or keystrokes."""
import argparse, os, time, tempfile, subprocess, shutil, ctypes, datetime, gc
from pathlib import Path
import win32gui as g, win32api as api, win32process as proc, win32com.client
from WordSmoke import fixture, fixture_sha, sha, require, wait, owner, windows, user, now
from collections import Counter

def log(*args):
    msg=datetime.datetime.now().strftime('%H:%M:%S.%f')[:-3]+' '+' '.join(map(str,args))
    with (out/'measure.log').open('a',encoding='utf-8') as f: print(msg,file=f)
    print(msg,flush=True)
def capture(h,point,label,seconds,process=None):
    records=[]
    start=now()
    while True:
        t=now()-start
        if t>seconds:break
        flags,handle,xy=g.GetCursorInfo()
        if g.GetForegroundWindow()!=h or xy!=point:
            raise RuntimeError('User moved the mouse or changed windows; no more automation')
        value=shapes.get(handle,str(handle)) if flags==1 else 'hidden'
        records.append((t,value))
        time.sleep(.001)
    require(process is None or process.poll() is None,'app exited')
    changes=[p for i,p in enumerate(records) if not i or records[i-1][1]!=p[1]]
    inactive=[p for p in changes if p[0]>=3.5]
    log(label,'samples',len(records),'counts',dict(Counter(k for t,k in records)),
        'transitions after 3.5s',len(inactive),'busy episodes',sum(k in ('Wait','Working') for _,k in inactive))
    with (out/(label+'.tsv')).open('w',encoding='utf-8') as f:
        for t,k in changes:print('%.4f\t%s'%(t,k),file=f)
    log('First shape changes',[(round(t,3),k) for t,k in changes[:10]])
    if label.startswith('patched'):
        require(not inactive and changes[-1][1]=='Text','Unexpected cursor changes after startup')
        log('PASS stable text pointer after 3.5s, last transition at',round(changes[-1][0],4))

def operations(doc,point,h):
    import threading
    buf=[];done=threading.Event()
    def listen():
        while not done.is_set():
            flags,k,p=g.GetCursorInfo()
            if buf==[] or k!=buf[-1][1]:buf.append((now(),k))
            time.sleep(.001)
    doc.Range(46,47).Select()
    w=doc.ActiveWindow;sel=w.Selection;p=sel.Range.Paragraphs.First
    r=p.Range;area=doc.Content.Duplicate;find=area.Find;find.ClearFormatting();find.Highlight=-1;find.Text='';find.Wrap=0;find.Format=True
    ls=[('window.Selection',lambda:w.Selection),('selection.range',lambda:sel.Range),('doc.Content.End',lambda:doc.Content.End),('doc.Saved',lambda:doc.Saved),('story',lambda:r.StoryType),('r.Start',lambda:r.Start),('r.Paragraphs.First',lambda:r.Paragraphs.First),('para.Range',lambda:p.Range),('outline',lambda:p.OutlineLevel),('r.Information',lambda:r.Information(12)),('r.Text',lambda:r.Text),('r.Duplicate',lambda:r.Duplicate),('highlights',lambda:r.HighlightColorIndex),('r.setrange',lambda:r.SetRange(46,52)),('list',lambda:r.ListFormat.ListString),('doc.range',lambda:doc.Range(46,52)),('doc.TablesOfContents.Count',lambda:doc.TablesOfContents.Count),('area.SetRange',lambda:area.SetRange(0,doc.Content.End)),('find',lambda:find.Execute()),('xml.range',lambda:r.WordOpenXML),('xml.full',lambda:doc.Content.WordOpenXML),('undo',lambda:w.Application.CommandBars.GetLabelMso('Undo'))]
    worker=threading.Thread(target=listen);worker.start()
    try:
        time.sleep(.25)
        for name,f in ls:
            require(g.GetForegroundWindow()==h and api.GetCursorPos()==point,'changed')
            for i in [1,2,3]:
                old=len(buf)
                started=now()
                try:
                    value=f()
                except Exception as ex: log(name,'fail',type(ex));break
                ms=round((now()-started)*1000)
                time.sleep(.035)
                if len(buf)>old or i==3:
                    log(name,ms,[(round(1000*(at-started),1),shapes.get(k,k)) for at,k in buf[old:]][:11])
    finally:done.set();worker.join()

def run(path):
    before=set(proc.EnumProcesses())
    app=win32com.client.DispatchEx('Word.Application')
    require(not app.Documents.Count,'Not a fresh Word process')
    app.AutomationSecurity=3
    doc=app.Documents.Open(str(path),ConfirmConversions=False,ReadOnly=True,AddToRecentFiles=False,Visible=True)
    h=int(doc.ActiveWindow.Hwnd)
    pid=owner(h)
    require(pid and pid not in before and Path(doc.FullName)==path and doc.ReadOnly,'Wrong instance')
    point=origin=None
    state=view=None
    try:
        app.Visible=True
        app.WindowState=0
        doc.Activate()
        time.sleep(.4)
        view=doc.ActiveWindow.View.Type
        doc.ActiveWindow.View.Type=3
        time.sleep(.6)
        state=doc.ActiveWindow.DocumentMap
        doc.ActiveWindow.DocumentMap=True
        doc.Range(0,0).Select()
        x,y,r,b=api.GetMonitorInfo(api.MonitorFromPoint((0,0)))['Work']
        w,ht=min(1650,r-x-70),min(1160,b-y-70)
        g.SetWindowPos(h,0,(x+r-w)//2,(y+b-ht)//2,w,ht,0)
        if g.GetForegroundWindow()!=h:
            try:g.SetForegroundWindow(h)
            except Exception:pass
        wait(lambda:g.GetForegroundWindow()==h,'foreground',8)
        time.sleep(.8)
        child=wait(lambda:next(iter(windows(h,lambda w: g.GetClassName(w)=='_WwG' and owner(w)==pid)),None),'word body')
        l,t,r,b=g.GetWindowRect(child)
        origin=api.GetCursorPos()
        point=(l+int(.54*(r-l)),t+int(.32*(b-t)))
        require(owner(g.WindowFromPoint(point))==pid and g.GetForegroundWindow()==h,'covered')
        api.SetCursorPos(point)
        time.sleep(.5)
        log('Isolated Word',pid,'dpi',user.GetDpiForWindow(h),'cursor',shapes.get(g.GetCursorInfo()[1]))
        for arg in args.modes:
            require(g.GetForegroundWindow()==h and owner(h)==pid and api.GetCursorPos()==point,'foreground/position changed')
            if arg=='api':
                operations(doc,point,h)
                continue
            if arg=='off':
                capture(h,point,'off',min(8,duration))
                continue
            label,file=arg.split('=',1)
            exe=Path(file).resolve()
            log('Start',label,sha(exe))
            env=dict(os.environ,YN_TEST_LOG=str(out/(label+'.log')))
            p=subprocess.Popen([str(exe),'--test-window',str(h)],cwd=exe.parent,env=env)
            try:
                capture(h,point,label,duration,p)
                if label=='patched':
                    require(owner(h)==pid and g.GetForegroundWindow()==h and api.GetCursorPos()==point,'changed')
                    doc.Range(46,48).Select()
                    time.sleep(1.35)
                    require(owner(h)==pid and g.GetForegroundWindow()==h and api.GetCursorPos()==point,'changed')
                    doc.Range(46,48).HighlightColorIndex=4
                    capture(h,point,'patched-after-edit',min(duration,15),p)
                    require(owner(h)==pid and g.GetForegroundWindow()==h and api.GetCursorPos()==point,'changed')
                    doc.Range(0,0).Select()
                    capture(h,point,'patched-after-click',min(duration,11),p)
            finally:
                if p.poll() is None:
                    subprocess.run([str(exe),'--exit-test',str(h)],timeout=5)
                    p.wait(timeout=6)
                time.sleep(.6)
    finally:
        if point and api.GetCursorPos()==point:api.SetCursorPos(origin)
        if owner(h)==pid and Path(doc.FullName)==path:
            if state is not None: doc.ActiveWindow.DocumentMap=state
            if view is not None: doc.ActiveWindow.View.Type=view
            doc.Close(0)
            if not app.Documents.Count:app.Quit(0)
        doc=app=None
        gc.collect()
        wait(lambda:pid not in proc.EnumProcesses(),'Word cleanup',15,.15)
        require(sha(path)==fixture_sha,'sample file changed')
        log('Word exited, disk sample unchanged')

if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('out',type=Path)
    parser.add_argument('seconds',type=float)
    parser.add_argument('modes',nargs='+',help='off, api, or label=path-to-exe')
    args=parser.parse_args()
    out=args.out.resolve()
    duration=args.seconds
    require(duration>3.5,'Allow more than 3.5 seconds for the startup measurement')
    for mode in args.modes:
        if mode in ('api','off'):continue
        label,_,file=mode.partition('=')
        require(label.replace('-','').replace('_','').isalnum() and Path(file).is_file(),
                'Expected label=path-to-exe')
    out.mkdir(exist_ok=True, parents=True)
    user.SetThreadDpiAwarenessContext(ctypes.c_void_p(-4))
    shapes={g.LoadCursor(0,c):name for c,name in [(32512,'Arrow'),(32513,'Text'),(32514,'Wait'),(32650,'Working'),(32649,'Hand')]}
    with tempfile.TemporaryDirectory(prefix='CursorSample-') as work:
        sample=Path(work)/'CursorSample.docx'
        require(sha(fixture)==fixture_sha,'sample changed')
        shutil.copyfile(fixture,sample)
        ctypes.windll.winmm.timeBeginPeriod(1)
        try:run(sample)
        finally:ctypes.windll.winmm.timeEndPeriod(1)
