"""Probe broad selections, local typing and unknown-range fallback using a private Word instance."""
import argparse,ctypes,os,time,tempfile,subprocess,gc,shutil
from pathlib import Path
import win32com.client as client,win32gui as gui,win32process
from WordSmoke import Smoke, user, wait, require, owner, sha, center

def run(test,mode):
    test.logfile=test.out/(mode+'.log')
    trace=test.out/(mode+'-trace.log')
    require(not trace.exists(), 'use a fresh directory')
    def read():
        return trace.read_text(encoding='utf-8-sig') if trace.exists() else ''
    def scans():
        return read().count('scan begin')
    def check(label,expected):
        test.guard()
        require(scans()==expected and 'read error' not in read(),label+' scans='+str(scans()))
        test.log('PASS',label,'total scans',scans())
    test.log('BEGIN',mode,sha(test.exe))
    test.word=client.DispatchEx('Word.Application')
    require(not test.word.Documents.Count,'unrelated document')
    test.word.AutomationSecurity=3
    test.word.DisplayAlerts=0
    test.doc=test.word.Documents.Add()
    d=test.doc
    test.h=int(d.ActiveWindow.Hwnd)
    test.pid=owner(test.h)
    require(test.pid and test.pid not in test.before,'unexpected Word instance')
    try:
        d.Content.Text='Example\r'+' '.join('X%02d'%i for i in range(1,16))+'\r'+'Plain text.\r'*166
        d.Paragraphs(1).Range.Style=-2
        start=d.Paragraphs(2).Range.Start
        for i in range(15):
            a=start+4*i
            d.Range(a,a+3).HighlightColorIndex=i+1
        pos=d.Paragraphs(7).Range.Start
        d.Range(0,0).Select()
        d.SaveAs2(str(test.sample), FileFormat=12, AddToRecentFiles=False)
        test.word.Visible=True
        d.Activate()
        if gui.GetForegroundWindow()!=test.h:
            try:gui.SetForegroundWindow(test.h)
            except Exception:pass
        test.guard()
        test.original_map=d.ActiveWindow.DocumentMap
        d.ActiveWindow.DocumentMap=True
        test.dpi=user.GetDpiForWindow(test.h)
        trace.with_name('test-sections.txt').write_text('1',encoding='ascii')
        trace.with_name('test-options.txt').write_text('nav\n'+mode+'\n',encoding='ascii')
        test.app=subprocess.Popen([str(test.exe),'--test-window',str(test.h)],env=dict(os.environ,YN_TEST_LOG=str(trace)))
        wait(lambda:'marks n=1 complete=True spans=15' in read(),'15 colors on one line')
        require(d.Saved,'initial load touched document')
        time.sleep(1.2)
        check('15 separate Word colors',1)
        if mode=='auto':
            d.Content.Select()
            time.sleep(1.55)
            d.Range(0,0).Select()
            time.sleep(3.9)
            check('select 168 paragraphs and release',1)
            require('uncertain ' not in read(),'false unknown selection')
        # A change in another paragraph, with the selection still at position 0.
        test.guard()
        require(test.word.Selection.Start==0,'selection moved')
        d.Range(pos,pos+5).HighlightColorIndex=6
        wait(lambda:'uncertain '+mode in read(),'unknown edit indication')
        t=time.monotonic()
        if mode=='hint':
            time.sleep(4)
            check('prompt waits for explicit refresh',1)
            tab=wait(lambda:test.form('Tab'),'overlay')
            test.click(tab,center(gui.GetWindowRect(tab)))
            view=wait(lambda:test.form('List'),'list')
            _,_,r,b=gui.GetWindowRect(view)
            test.click(view,(r-round(20*test.dpi/96),b-round(12*test.dpi/96)))
        else:
            end=d.Content.End-1
            d.Range(end,end).Select()
            time.sleep(.65)
            for i in range(10):
                test.word.Selection.TypeText('A')
                time.sleep(.38)
            check('defer while continuously typing',1)
            t=time.monotonic()
        wait(lambda:scans()==2,'one new scan',10)
        delay=time.monotonic()-t
        if mode=='auto': require(delay>=2.5,'rescan started during typing')
        wait(lambda:'marks n=1 complete=True spans=16' in read(),'new range found')
        test.log('PASS recovered distant edit, seconds after last input',round(delay,2))
        if mode=='auto':
            time.sleep(1.1)
            for i in range(4):
                test.word.Selection.TypeText('B')
                time.sleep(.34)
            time.sleep(5)
            check('append plain text beyond last mark',2)
        check('unknown edit fully resolved',2)
    finally:
        if test.app and test.app.poll() is None:
            subprocess.run([str(test.exe),'--exit-test',str(test.h)],check=True,timeout=7)
            test.app.wait(10)
        if owner(test.h)==test.pid and (not d.Path or Path(d.FullName)==test.sample):
            if test.original_map is not None:d.ActiveWindow.DocumentMap=test.original_map
            d.Close(0)
            if not test.word.Documents.Count:test.word.Quit(0)
        test.doc=test.word=d=None
        gc.collect()
        wait(lambda:test.pid not in win32process.EnumProcesses(),'test Word shutdown',18)
        test.log('PASS closed private Word instance')
if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('exe',type=Path)
    parser.add_argument('out',type=Path)
    parser.add_argument('modes',nargs='*',help='auto, hint, or both (default)')
    args=parser.parse_args()
    require(args.exe.is_file(),'Missing EXE')
    require(all(mode in ('auto','hint') for mode in args.modes),'Use auto or hint')
    user.SetThreadDpiAwarenessContext(ctypes.c_void_p(-4))
    for mode in args.modes or ['auto','hint']:
        with tempfile.TemporaryDirectory(prefix='MarkFallback-') as work:
            run(Smoke(args.exe.resolve(),args.out.resolve(),Path(work)/'Fallback.docx'),mode)
