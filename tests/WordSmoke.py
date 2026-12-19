"""Shared Word integration harness. Use DetailSmoke.py for v2.3.
The older standalone section checks assume a different list layout.
"""
from __future__ import annotations

import base64
import ctypes
import gc
import hashlib
import json
import os
from pathlib import Path
import queue
import subprocess
import threading
import time

import win32api
import win32com.client
import win32gui as gui
import win32process
from PIL import ImageGrab

user = ctypes.windll.user32
now = time.perf_counter
fixture = Path(__file__).resolve().parents[1] / 'samples' / 'NavTrial.docx'
fixture_sha = 'afd2ba5533fff0dbeda598f47da52e6811949e7306624102c27d141b0c39b3c1'


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def require(condition, reason):
    if not condition:
        raise RuntimeError(reason)


def owner(hwnd):
    return win32process.GetWindowThreadProcessId(hwnd)[1] if hwnd else 0


def center(rect):
    x, y, r, b = rect
    return (x + r) // 2, (y + b) // 2


def wait(fn, what, timeout=12, delay=.06):
    begin = now()
    while now() - begin < timeout:
        value = fn()
        if value:
            return value
        time.sleep(delay)
    raise TimeoutError('Timed out: '+what)


def windows(parent, test):
    found = []

    def visit(h, _):
        if gui.IsWindowVisible(h) and test(h):
            found.append(h)

    if parent:
        gui.EnumChildWindows(parent, visit, None)
    else:
        gui.EnumWindows(visit, None)
    return found


# One persistent out-of-process UIA observer. No calls into the app under test.
# Emit only native Word geometry in physical pixels. Match the fixed sample
# numbers independently of the app's color-detection or navigation logic.
OBSERVER = r"""
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes,WindowsBase
$a = [System.Windows.Automation.AutomationElement]
$scope = [System.Windows.Automation.TreeScope]
function ByClass($parent,$cls) {
    $cond = [System.Windows.Automation.PropertyCondition]::new($a::ClassNameProperty,$cls)
    $parent.FindFirst($scope::Descendants,$cond)
}
function Rect($r) {
    @([int]$r.Left,[int]$r.Top,[int]$r.Right,[int]$r.Bottom)
}
while ($line=[Console]::ReadLine()) {
    try {
        $pane=$a::FromHandle([IntPtr]([int]$line))
        $tree=ByClass $pane 'NetUINavPaneTabGroup'
        $bar=ByClass $pane 'NetUIPanViewer'
        $result=@{}
        if ($bar) {
            $tabs=$bar.FindAll($scope::Children,[System.Windows.Automation.Condition]::TrueCondition)
            if ($tabs.Count -eq 3) {
                $result.titles=Rect $tabs[0].Current.BoundingRectangle
                $result.pages=Rect $tabs[1].Current.BoundingRectangle
                $result.results=Rect $tabs[2].Current.BoundingRectangle
                foreach($i in 0..2) {
                    if($tabs[$i].GetCurrentPropertyValue([System.Windows.Automation.SelectionItemPattern]::IsSelectedProperty) -eq $true){$result.current=$i}
                }
            }
        }
        if ($tree) {
            $req=[System.Windows.Automation.CacheRequest]::new()
            $req.Add($a::BoundingRectangleProperty)
            $req.Add($a::NameProperty)
            $ctx=$req.Activate()
            try {
                $rows=$tree.FindAll($scope::Children,[System.Windows.Automation.Condition]::TrueCondition)
                $result.total=$rows.Count
                foreach($row in $rows) {
                    $num=($row.Cached.Name -split '\s+')[0]
                    if($num -in @('1.1','1.1.1','1.1.2','1.1.3','1.1.4','1.2','1.2.1','1.2.2','1.4.5','1.6.2','1.8.7')){
                        $result[$num]=Rect $row.Cached.BoundingRectangle
                        if ($num -eq '1.1') {
                            $text=ByClass $row 'NetUILabel'
                            if($text){$result.fold=Rect $text.Cached.BoundingRectangle}
                        }
                    }
                }
            } finally {$ctx.Dispose()}
        }
        [Console]::WriteLine(($result | ConvertTo-Json -Compress -Depth 4))
    } catch { [Console]::WriteLine('{"error":true}') }
}
"""


class Observer:
    def __init__(self):
        b64 = base64.b64encode(OBSERVER.encode('utf-16-le')).decode('ascii')
        self.proc = subprocess.Popen(['powershell.exe','-NoProfile','-NonInteractive','-EncodedCommand', b64],
                                     stdin=subprocess.PIPE, stdout=subprocess.PIPE, text=True, encoding='utf-8',
                                     creationflags=subprocess.CREATE_NO_WINDOW)
        self.q = queue.Queue()
        threading.Thread(target=self.reader, daemon=True).start()

    def reader(self):
        for line in self.proc.stdout:
            self.q.put(line)
        self.q.put(None)

    def geometry(self, hwnd):
        self.proc.stdin.write(str(hwnd)+'\n')
        self.proc.stdin.flush()
        value = self.q.get(timeout=10)
        require(value, 'UIA observer stopped')
        answer = json.loads(value)
        require('error' not in answer, 'UIA could not read the fixture window')
        return answer

    def close(self):
        self.proc.stdin.close()
        try:
            self.proc.wait(timeout=2)
        except subprocess.TimeoutExpired:
            self.proc.terminate()
            self.proc.wait(timeout=2)


def classify(r, g, b):
    # Dark glyphs, neutral backgrounds and Word's own blue selection are excluded.
    if min(r, g)-b > 24 and abs(r-g) < 42:
        return 'Y'
    if g-max(r,b) > 24:
        return 'G'
    if min(g,b)-r > 25 and abs(g-b) < 20:
        return 'C'
    if min(r,b)-g > 25 and abs(r-b) < 20:
        return 'M'
    if r-max(g,b) > 24:
        return 'R'
    return ''


def tones(image, rect, origin):
    """Require vertical coverage, not isolated ClearType edge pixels."""
    left, top, right, bottom = rect
    x0, y0 = origin
    x = max(0,left-x0)
    y = max(0,top-y0+3)
    r = min(image.width,right-x0)
    b = min(image.height,bottom-y0-3)
    if y >= b or x >= r:
        return 'off'
    seen = dict.fromkeys('YGCRM', 0)
    # Sample only the middle 60% of a row.
    pixels = image.load()
    for yp in (y+(b-y)*v//10 for v in range(2,9)):
        counts = dict.fromkeys(seen,0)
        for xp in range(x, r):
            color = classify(*pixels[xp,yp])
            if color:
                counts[color] += 1
        for name, n in counts.items():
            if n >= 2:
                seen[name] += 1
    return ''.join(name for name,v in seen.items() if v >= 5)


def hue_bands(image, rect, origin, tone):
    """Find broad single-color rows in the custom list without guessing header height."""
    x0, y0 = origin
    x, y, r, b = rect
    x, y = max(0,x-x0), max(0,y-y0)
    r, b = min(image.width,r-x0), min(image.height,b-y0)
    pixels = image.load()
    groups = []
    for yp in range(y,b):
        hits = sum(classify(*pixels[xp,yp])==tone for xp in range(x+5,r-5,5))
        if hits >= max(4,(r-x)//22):
            if groups and yp-groups[-1][1]<=3:
                groups[-1][1]=yp
            else:
                groups.append([yp,yp])
    return [y0+(a+c)//2 for a,c in groups if c-a>=8]


class Smoke:
    def __init__(self, exe, out, sample):
        self.exe, self.out, self.sample = exe, out, sample
        self.out.mkdir(parents=True,exist_ok=True)
        self.logfile = self.out / 'smoke.log'
        self.word = self.doc = self.app = self.observer = self.pid = None
        self.original_map = self.original_view = None
        self.before = set(win32process.EnumProcesses())

    def log(self, *values):
        line = ' '.join(map(str,values))
        print(line, flush=True)
        with self.logfile.open('a', encoding='utf-8') as output:
            print(time.strftime('%H:%M:%S'),line,file=output)

    def start(self):
        self.log('BEGIN',self.exe.name,'sha256',sha(self.exe))
        self.word = win32com.client.DispatchEx('Word.Application')
        require(not self.word.Documents.Count, 'Word instance not isolated')
        self.word.AutomationSecurity = 3
        self.word.DisplayAlerts = 0
        self.doc = self.word.Documents.Open(str(self.sample),ConfirmConversions=False,ReadOnly=True,
                                            AddToRecentFiles=False,Visible=True)
        self.h = int(self.doc.ActiveWindow.Hwnd)
        self.pid = owner(self.h)
        require(self.pid and self.pid not in self.before and self.ours(), 'Not a new fixture process')
        self.word.Visible = True
        self.word.WindowState = 0
        self.doc.Activate()
        time.sleep(.45)
        left,top,right,bottom=win32api.GetMonitorInfo(win32api.MonitorFromPoint((0,0)))['Work']
        w, h = min(1450,right-left-80),min(1180,bottom-top-70)
        gui.SetWindowPos(self.h,0,(left+right-w)//2,(top+bottom-h)//2,w,h,0)
        if gui.GetForegroundWindow()!=self.h:
            try:
                gui.SetForegroundWindow(self.h)
            except Exception:
                pass
        self.original_view=self.doc.ActiveWindow.View.Type
        if self.original_view!=3:
            self.doc.ActiveWindow.View.Type=3
            wait(lambda:self.doc.ActiveWindow.View.Type==3,'switch to print layout')
            time.sleep(.55)
        self.log('Word view',self.original_view,'to print layout',self.doc.ActiveWindow.View.Type)
        self.original_map=self.doc.ActiveWindow.DocumentMap
        if not self.original_map:
            self.doc.ActiveWindow.DocumentMap=True
            time.sleep(.35)
        self.doc.Range(0,0).Select()
        self.dpi = user.GetDpiForWindow(self.h)
        self.log('Word',self.word.Version,self.word.Build,'pid',self.pid,'hwnd',self.h,'dpi',self.dpi)
        self.guard()
        initial=self.snapshot_doc()
        self.app = subprocess.Popen([str(self.exe),'--test-window',str(self.h)],cwd=self.exe.parent)
        self.log('trial pid',self.app.pid)
        then=now()
        self.bar=wait(lambda: self.child(self.h,'MsoCommandBar',('导航','Navigation')),'already open native navigation')
        self.log('PASS native navigation visible',round((now()-then)*1000),'ms')
        self.nav=wait(lambda: self.child(self.bar,'NetUIHWND'),'native tree host')
        self.observer=Observer()
        self.guard()
        g=self.geometry()
        require('1.1.1' in g and 'results' in g,'Open fixture headings not found '+str(g))
        self.until_colors({'1.1.1':'Y','1.1.2':'YG','1.1.3':'C','1.1.4':''}, '01-start', 25)
        self.log('startup to observed markers ms',round((now()-then)*1000))
        tab = gui.GetWindowRect(wait(lambda:self.form('Tab'),'fourth tab'))
        original=self.geometry()['results']
        require(tab[0]>=original[2]-5 and abs(center(tab)[1]-center(original)[1])<=self.dpi//10,
                f'Fourth tab displacement {tab} {original}')
        self.log('PASS native tab alignment',tab,'results',original)
        after=self.snapshot_doc()
        changed=[key for key in initial if initial[key]!=after[key]]
        self.log('Word snapshot changed fields',changed)
        require(not changed,'Unexpected change during attach '+str(changed))

    def snapshot_doc(self):
        s=self.word.Selection
        f=s.Find
        return dict(start=s.Start,end=s.End,saved=self.doc.Saved,length=self.doc.Content.End,
                    search=f.Text,highlight=f.Highlight,format=f.Format,whole=f.MatchWholeWord,wild=f.MatchWildcards)

    def ours(self):
        return (self.doc is not None and self.pid not in self.before and owner(self.h)==self.pid
                and self.doc.ReadOnly and Path(self.doc.FullName)==self.sample
                and self.doc.ActiveWindow.Hwnd==self.h)

    def child(self,h,cls,names=None):
        return next(iter(windows(h,lambda w: owner(w)==self.pid and gui.GetClassName(w)==cls
                                 and (not names or gui.GetWindowText(w) in names))), None)

    def form(self,suffix):
        return next(iter(windows(0,lambda w: owner(w)==self.app.pid
                                 and gui.GetWindowText(w)=='YellowNav.'+suffix)),None)

    def guard(self):
        if self.app:
            require(self.app.poll() is None,'Trial exited '+str(self.app.returncode))
        if gui.GetForegroundWindow()!=self.h or gui.IsIconic(self.h):
            self.log('PAUSE awaiting return to isolated document')
            wait(lambda: gui.GetForegroundWindow()==self.h and not gui.IsIconic(self.h),
                 'No input sent while fixture inactive',15,.1)
        require(gui.IsWindow(self.h) and owner(self.h)==self.pid and self.sample.name in gui.GetWindowText(self.h),
                'Test document identity changed')

    def geometry(self):
        self.guard()
        require(owner(self.nav)==self.pid and gui.IsChild(self.h,self.nav),'Native navigation changed')
        return self.observer.geometry(self.nav)

    def snap(self):
        self.guard()
        require(owner(self.bar)==self.pid and gui.IsChild(self.h,self.bar) and gui.IsWindowVisible(self.bar),
                'Fixture navigation is unavailable')
        rect=gui.GetWindowRect(self.bar)
        left,top,right,bottom=rect
        require(right-left>120 and bottom-top>180,'Navigation is too small')
        allowed={self.pid,self.app.pid}
        def unobscured():
            if gui.GetForegroundWindow()!=self.h or gui.GetWindowRect(self.bar)!=rect:
                return False
            for y in range(top+4,bottom,22):
                for x in range(left+4,right,22):
                    if owner(gui.WindowFromPoint((x,y))) not in allowed:
                        return False
            return True
        require(unobscured(),'Native navigation obscured; screenshot skipped')
        image=ImageGrab.grab(bbox=rect,include_layered_windows=True,all_screens=True).convert('RGB')
        require(unobscured(),'Window changed during capture')
        return image, (left,top)

    def until_colors(self,expected,label,timeout=10,before_override=None):
        started=now()
        observed={}
        g=before_override or self.geometry()
        count=0
        while now()-started<timeout:
            if count%6==5 and before_override is None:
                g=self.geometry()
            count+=1
            image,orig=self.snap()
            observed={k:tones(image,g[k],orig) if k in g else 'missing' for k in expected}
            if observed==expected:
                elapsed=round((now()-started)*1000)
                image.save(self.out/(label+'.png'))
                self.log('PASS',label,observed,elapsed,'ms', {k:g[k][1] for k in expected})
                return g
            time.sleep(.08)
        image.save(self.out/(label+'-diagnostic.png'))
        raise AssertionError(f'{label} expected {expected}, observed {observed}, geometry {g}')

    def click(self,hwnd,point):
        self.guard()
        require(hwnd and owner(hwnd) in (self.pid,self.app.pid),'Window ownership check')
        target=gui.WindowFromPoint(point)
        require(target==hwnd or gui.IsChild(hwnd,target),f'Click blocked {point} target={target}, expected={hwnd}')
        require(owner(target)==owner(hwnd),'Unexpected target process')
        x,y=gui.ScreenToClient(target,point)
        pack=win32api.MAKELONG(x,y)
        for msg,k in [(0x200,0),(0x201,1),(0x202,0)]:
            require(owner(target) in (self.pid,self.app.pid),'Test control closed')
            gui.PostMessage(target,msg,k,pack)
            time.sleep(.04)
        time.sleep(.14)

    def group_click(self, index):
        listing = wait(lambda: self.form('List'), 'list to click')
        x, y, r, b = gui.GetWindowRect(listing)
        height = (23*self.dpi+48)//96
        require(y+(index+1)*height < b-round(23*self.dpi/96), 'Row off-screen')
        self.click(listing, ((x+r)//2, y+index*height+height//2))

    def group_colors(self, want, label, timeout=8, save=False):
        """Read the actual list pixels, including an empty row after all entries."""
        observed = []
        def matches():
            listing = self.form('List')
            if not listing:
                return False
            x, y, r, b = gui.GetWindowRect(listing)
            height = (23*self.dpi+48)//96
            require(y+(len(want)+1)*height <= b-round(23*self.dpi/96), 'List too short')
            image, origin = self.snap()
            observed[:] = [tones(image, (x, y+i*height, r, y+(i+1)*height), origin)
                           for i in range(len(want)+1)]
            if observed == list(want)+['']:
                if save:
                    require(sha(self.sample)==fixture_sha, 'Screenshots only permitted on synthetic fixture')
                    image.save(self.out/(label+'.png'))
                return True
            return False
        try:
            wait(matches, label, timeout, .1)
        except TimeoutError:
            raise AssertionError(f'{label} expected {want}, observed {observed}') from None

    def restore_minimized(self, trace):
        """Exercise the same Word window beyond the old 480 ms detach threshold."""
        self.guard()
        require(self.ours(), 'Unexpected Word document before minimize')
        state = self.snapshot_doc()
        scans = trace.read_text(encoding='utf-8-sig').count('scan begin')
        try:
            gui.ShowWindow(self.h, 6)  # SW_MINIMIZE
            wait(lambda: gui.IsIconic(self.h), 'minimize')
            time.sleep(1)
            require(not any(self.form(kind) for kind in ('Tab','Ink','List')), 'Overlay still visible')
        finally:
            if gui.IsWindow(self.h) and owner(self.h)==self.pid:
                gui.ShowWindow(self.h, 9)  # SW_RESTORE
                try:
                    gui.SetForegroundWindow(self.h)
                except gui.error:
                    pass
        self.guard()
        then = now()
        wait(lambda: self.form('Tab') and self.form('List'), 'restore expanded list')
        dt = round((now()-then)*1000)
        time.sleep(.9)
        require(self.snapshot_doc()==state, 'State changed after restore')
        delta = trace.read_text(encoding='utf-8-sig').count('scan begin') - scans
        require(delta==0, 'Unchanged document was rescanned after restore')
        self.log('PASS minimize/restore, list visible ms', dt, 'new scans', delta)

    def refresh(self):
        require(self.ours(),'Wrong fixture')
        first,tail=self.doc.Range(46,48),self.doc.Range(50,52)
        require(first.Text=='洪涝' and tail.Text=='装备','Sample title changed')
        for span,color,expected,label in [(tail,4,'YG','02-mixed'),(first,0,'G','03-green'),
                                            (tail,0,'','04-clear'),(first,7,'Y','05-restored')]:
            self.guard()
            span.Select()
            time.sleep(.32)
            span.HighlightColorIndex=color
            # Move away immediately on the clear operation to exercise prior-selection tracking.
            if label=='04-clear':
                self.doc.Range(53,53).Select()
            self.until_colors({'1.1.1':expected,'1.1.2':'YG','1.1.3':'C'},label,15)
        self.doc.Range(0,0).Select()

    def recolor(self):
        self.guard()
        require(self.ours(),'Wrong fixture')
        section=self.doc.Range(46,48)
        section.Select()
        time.sleep(1.8)
        for tone,c,label in [('G',4,'same-green'),('R',6,'same-red'),('',0,'same-none'),('Y',7,'same-yellow')]:
            self.guard()
            require((self.word.Selection.Start,self.word.Selection.End)==(46,48),'Selection moved')
            section.HighlightColorIndex=c
            self.until_colors({'1.1.1':tone,'1.1.2':'YG'},label,6)
            time.sleep(.55)
        self.doc.Range(0,0).Select()
        self.log('PASS color changes without a selection move')

    def wheel(self,n):
        self.guard()
        pt=center(gui.GetWindowRect(self.nav))
        require(gui.WindowFromPoint(pt)==self.nav,'Wheel target is obscured')
        for _ in range(abs(n)):
            require(gui.GetForegroundWindow()==self.h and owner(self.nav)==self.pid,'Interrupted wheel input')
            gui.PostMessage(self.nav,0x20a,win32api.MAKELONG(0,120 if n>0 else -120),win32api.MAKELONG(*pt))
            time.sleep(.04)

    def scroll(self):
        initial=self.geometry()
        self.wheel(-3)
        middle=self.geometry()
        if '1.4.5' in middle:
            y=center(middle['1.4.5'])[1]
            y0=gui.GetWindowRect(self.nav)
            if y0[1]+180<y<y0[3]-30:
                self.until_colors({'1.4.5':'Y'},'06-scroll-middle')
        self.wheel(-25)
        last=self.until_colors({'1.8.7':'C'},'07-scroll-end')
        require(last['1.8.7'][1]<initial['1.8.7'][1],'No native movement detected')
        self.wheel(30)
        top=self.until_colors({'1.1.1':'Y','1.1.2':'YG','1.1.3':'C'},'08-scroll-return')
        require(abs(top['1.1.1'][1]-initial['1.1.1'][1])<=2,'Unexpected final position')
        self.log('PASS scroll return, displacement',initial['1.8.7'][1]-last['1.8.7'][1])

    def fold(self):
        before=self.geometry()
        left,top,_,bottom=before['fold']
        point=(left-round(self.dpi*11/144),(top+bottom)//2)
        self.click(self.nav,point)
        closed=wait(lambda: (g if (g:=self.geometry()).get('total')==before['total']-4 else None),'fold')
        require('1.1.1' not in closed,'Collapsed child exposed')
        self.until_colors({'1.1.1':'','1.1.2':'','1.1.3':''},'09-fold',before_override=before)
        self.click(self.nav,point)
        self.until_colors({'1.1.1':'Y','1.1.2':'YG','1.1.3':'C'},'10-expand')

    def resize(self):
        self.guard()
        x,y,r,b=gui.GetWindowRect(self.h)
        width,height=r-x,b-y
        old=self.geometry()['1.1.1']
        oldtab=gui.GetWindowRect(self.form('Tab'))
        try:
            gui.SetWindowPos(self.h,0,x+46,y+31,width-108,height-96,0x14)
            time.sleep(.35)
            moved=self.until_colors({'1.1.1':'Y','1.1.2':'YG','1.1.3':'C'},'11-resize')
            tab=gui.GetWindowRect(self.form('Tab'))
            dr=[moved['1.1.1'][i]-old[i] for i in (0,1)]
            dt=[tab[i]-oldtab[i] for i in (0,1)]
            require(dr==dt and all(dr),f'Header tracking error: {dr} vs {dt}')
            self.log('PASS window movement + resize',dr)
        finally:
            if self.ours():
                gui.SetWindowPos(self.h,0,x,y,width,height,0x14)
        time.sleep(.4)
        self.until_colors({'1.1.1':'Y'},'12-restore')

    def zoom(self):
        self.guard()
        require(self.ours(),'Wrong document for view zoom')
        zoom=self.doc.ActiveWindow.View.Zoom
        original=zoom.Percentage
        original_fit=zoom.PageFit
        try:
            for percent,suffix in [(100,'start'),(130,'plus'),(100,'return')]:
                self.guard()
                self.doc.ActiveWindow.View.Zoom.Percentage=percent
                self.log('Word zoom requested',percent,'observed',self.doc.ActiveWindow.View.Zoom.Percentage)
                wait(lambda:self.doc.ActiveWindow.View.Zoom.Percentage==percent,'document zoom',3)
                time.sleep(.4)
                self.until_colors({'1.1.1':'Y','1.1.2':'YG','1.1.3':'C'},'zoom-'+suffix)
                self.log('PASS Word document zoom',percent,'display DPI',user.GetDpiForWindow(self.h))
        finally:
            if self.ours():
                self.doc.ActiveWindow.View.Zoom.Percentage=original
                if original_fit:
                    self.doc.ActiveWindow.View.Zoom.PageFit=original_fit
        self.log('Restored fixture zoom',original,'fit',original_fit)

    def panes(self):
        self.guard()
        for label,k in [('pages',1),('results',2)]:
            self.click(self.nav,center(self.geometry()[label]))
            wait(lambda:self.geometry().get('current')==k,'switch to '+label)
            wait(lambda:not self.form('Ink') and self.form('Tab'),'hide native marks on '+label)
            tab=self.form('Tab')
            self.click(tab,center(gui.GetWindowRect(tab)))
            wait(lambda:self.form('List'),'list from '+label)
            self.click(self.nav,center(self.geometry()['titles']))
            wait(lambda:self.geometry().get('current')==0 and not self.form('List'),'return from '+label)
            self.until_colors({'1.1.1':'Y','1.1.2':'YG','1.1.3':'C'},'return-'+label)
            self.log('PASS roundtrip',label,'to list to headings')
        self.doc.ActiveWindow.DocumentMap=False
        wait(lambda:not self.form('Tab') and not self.form('Ink'),'hide with navigation')
        time.sleep(.6)
        require(not self.doc.ActiveWindow.DocumentMap,'Closed pane unexpectedly re-opened')
        self.doc.ActiveWindow.DocumentMap=True
        self.bar=wait(lambda:self.child(self.h,'MsoCommandBar',('导航','Navigation')),'reopen native pane')
        self.nav=wait(lambda:self.child(self.bar,'NetUIHWND'),'reopen native tree')
        self.until_colors({'1.1.1':'Y','1.1.2':'YG','1.1.3':'C'},'reopen')
        self.log('PASS manual close and reopen')

    def typing(self):
        # The test log is opt-in. It contains timing and counters only, no text.
        trace=Path(os.environ['YN_TEST_LOG'])
        wait(lambda:trace.is_file() and 'marks n=6 complete=True' in trace.read_text(encoding='utf-8-sig'),'initial indexing')
        def scans():
            return trace.read_text(encoding='utf-8-sig').count('scan begin')
        self.guard()
        require(self.ours(),'Wrong fixture')
        original=self.doc.Content.End
        pos=self.doc.Paragraphs(9).Range.Start
        start_count=scans()
        tick=now()
        n=0
        transitions=[]
        while now()-tick<5.75:
            self.guard()
            self.doc.Range(pos+n,pos+n).InsertBefore('测')
            n+=1
            time.sleep(.15)
            if scans()>start_count+len(transitions):
                transitions.append(round(now()-tick,2))
        self.log('Simulated edits',n,'new scan times in seconds',transitions)
        require(n>15 and self.doc.Content.End==original+n,'Editing pace or length unexpected')
        require(not transitions,'Unexpected full scan during typing in manual fallback mode')
        time.sleep(1)
        heading=self.doc.Paragraphs(10).Range.Start
        self.doc.Range(heading,heading+1).Select()
        time.sleep(.7)
        self.doc.Range(heading,heading+1).HighlightColorIndex=6
        self.until_colors({'1.1.1':'Y','1.1.4':'R'},'typing-add',12)
        self.guard()
        heading=self.doc.Paragraphs(10).Range.Start
        self.doc.Range(heading,heading+1).HighlightColorIndex=0
        self.doc.Range(pos,pos+n).Delete()
        require(self.doc.Content.End==original,'Typing length not restored')
        self.until_colors({'1.1.1':'Y','1.1.4':''},'typing-restored',12)
        require(scans()==start_count,'Unexpected full scan after localized edits in manual mode')
        self.log('PASS local recheck during typing')

    def edits(self):
        self.guard()
        require(self.ours(),'Wrong fixture')
        p=self.doc.Paragraphs(10).Range
        require(p.Text.strip()=='雨量站校核','Unexpected heading')
        # Add characters in the preceding body text and mark just one character of this new heading.
        insert_at=self.doc.Paragraphs(9).Range.Start
        self.doc.Range(insert_at,insert_at).InsertBefore('测试')
        require(self.doc.Range(insert_at,insert_at+2).Text=='测试','Missing test edit')
        p=self.doc.Paragraphs(10).Range
        self.doc.Range(p.Start,p.Start+1).Select()
        time.sleep(.7)
        self.doc.Range(p.Start,p.Start+1).HighlightColorIndex=6
        self.until_colors({'1.1.1':'Y','1.1.4':'R'},'edit-part',15)
        tab=self.form('Tab')
        self.click(tab,center(gui.GetWindowRect(tab)))
        listing=wait(lambda:self.form('List'),'open during edit')
        def red_rows():
            image,origin=self.snap()
            return hue_bands(image,gui.GetWindowRect(listing),origin,'R')
        wait(lambda:len(red_rows())==2,'red heading added to list')
        self.doc.Range(p.Start,p.Start+1).HighlightColorIndex=0
        wait(lambda:len(red_rows())==1,'removed heading disappears from open list',15)
        self.snap()[0].save(self.out/'edit-clear-list.png')
        self.log('PASS automatic list addition and removal while open')
        self.click(tab,center(gui.GetWindowRect(tab)))
        self.doc.Range(insert_at,insert_at+2).Delete()
        self.doc.Range(0,0).Select()
        self.until_colors({'1.1.1':'Y','1.1.4':''},'edit-clear',15)
        require(self.doc.Range(46,48).Text=='洪涝','Original positions not restored')

    def section(self):
        """Exercise the actual checkbox, native UIA rows and list on the isolated fixture."""
        self.guard()
        require(self.ours(),'Wrong fixture')
        self.doc.Range(0,0).Select()
        # Word counts cell markers in paragraph positions. Match the actual text
        # and ask Word for the range, without relying on flattened string offsets.
        target='北岸站第1组记录已交由值班人员核对。'
        first='河岸站同步记录桥下水位和路面积水深度。'
        wanted={'雨量站校核','保留原始记录，供下一次对照。','等待复查','北岸试验区','供电检查',target,first}
        start={}
        paragraphs=self.doc.Paragraphs
        for i in range(1,paragraphs.Count+1):
            para=paragraphs(i).Range
            title=para.Text.rstrip('\r\x07')
            if title in wanted:
                start.setdefault(title,para.Start)
            if len(start)==len(wanted):
                break
        require(set(start)==wanted,'Missing fixture paragraphs '+str(wanted-set(start)))
        require(start['雨量站校核']<start['等待复查']<start['北岸试验区']<start['供电检查']<start[target],
                'Unexpected heading or table order')
        def part(title,term):
            left=start[title]+title.index(term)
            span=self.doc.Range(left,left+len(term))
            require(span.Text==term,'Fixture span mismatch '+term)
            return span
        table=part('等待复查','等待复查')
        body=part(target,'第1组')
        under_title=part(first,'桥下')
        require(table.Tables.Count==1 and table.HighlightColorIndex==5 and
                part('保留原始记录，供下一次对照。','原始记录').HighlightColorIndex==7,
                'Expected yellow body and magenta table')
        def change(span,color):
            self.guard()
            require(self.ours(),'Wrong fixture before edit')
            span.Select()
            time.sleep(1.15)
            self.guard()
            span.HighlightColorIndex=color
        def show(opened):
            tab=wait(lambda:self.form('Tab'),'section tab')
            self.click(tab,center(gui.GetWindowRect(tab)))
            wait(lambda:bool(self.form('List'))==opened,'section list visibility')
        def toggle():
            listing=wait(lambda:self.form('List'),'list before toggle')
            x,_,_,bottom=gui.GetWindowRect(listing)
            self.click(listing,(x+round(36*self.dpi/96),bottom-round(12*self.dpi/96)))
        height=(23*self.dpi+48)//96
        def expect_list(want,label):
            # Require the entire color sequence plus an empty next row.
            observed=[]
            def read():
                listing=self.form('List')
                if not listing:
                    return None
                x,y,right,bottom=gui.GetWindowRect(listing)
                require(y+(len(want)+1)*height<bottom,'List too short for sample')
                image,origin=self.snap()
                observed[:]=[tones(image,(x,y+i*height,right,y+(i+1)*height),origin)
                             for i in range(len(want)+1)]
                if observed==want+['']:
                    image.save(self.out/(label+'.png'))
                    self.log('PASS',label,observed[:-1])
                    return listing,(x+right)//2,y
            try:
                return wait(read,label,16,.12)
            except TimeoutError:
                self.snap()[0].save(self.out/(label+'-diagnostic.png'))
                raise AssertionError(f'{label} expected {want}, observed {observed}')

        titles=['Y','YG','C','Y','R','C']
        nearby={'1.2':'','1.2.2':''}
        self.until_colors({'1.1.1':'Y','1.1.4':'','1.2.1':'',**nearby},'section-before')
        original=self.snapshot_doc()
        show(True)
        expect_list(titles,'section-list-before')
        toggle()
        expect_list(['Y','YG','C','YM','Y','R','C'],'section-list-on')
        show(False)
        self.until_colors({'1.1.1':'Y','1.1.4':'YM','1.2.1':'',**nearby},'section-on',15)
        require(self.snapshot_doc()==original,'Checkbox changed the selection, content, save or search state')
        change(table,0)
        self.until_colors({'1.1.4':'Y','1.2.1':'',**nearby},'section-no-table',15)
        change(body,4)
        self.until_colors({'1.1.4':'Y','1.2.1':'G',**nearby},'section-green',15)
        show(True)
        listing,x,y=expect_list(['Y','YG','C','Y','G','Y','R','C'],'section-list-green')
        require(self.word.Selection.Start!=start['供电检查'],'Jump already at target')
        self.group_click(4)
        self.group_click(5)
        wait(lambda:self.word.Selection.Start==body.Start,'jump to marked body text',6)
        self.log('PASS body-only mark jumps to marked text',body.Start)
        self.group_click(4)
        show(False)
        change(body,3)
        self.until_colors({'1.2.1':'C',**nearby},'section-cyan',15)
        change(body,0)
        self.until_colors({'1.1.4':'Y','1.2.1':'',**nearby},'section-clear',15)
        change(under_title,4)
        self.until_colors({'1.1.1':'YG','1.1.2':'YG','1.1.4':'Y'},'section-combined',15)
        show(True)
        expect_list(['YG','YG','C','Y','Y','R','C'],'section-list-combined')
        toggle()
        expect_list(titles,'section-list-off')
        show(False)
        self.until_colors({'1.1.1':'Y','1.1.4':'','1.2.1':'',**nearby},'section-off',15)
        self.guard()
        require(self.ours(),'Wrong fixture before restoring highlights')
        under_title.HighlightColorIndex=0
        table.HighlightColorIndex=5
        self.doc.Range(0,0).Select()
        self.log('PASS reverted to title-only with body highlights still present')

    def section_restart(self):
        """Restart the binary on the same synthetic window. The preference is isolated."""
        self.guard()
        require(self.ours() and 'YN_TEST_LOG' in os.environ,'Need isolated preferences')
        pref=Path(os.environ['YN_TEST_LOG']).parent/'test-sections.txt'
        def switch():
            tab=wait(lambda:self.form('Tab'),'toggle tab')
            self.click(tab,center(gui.GetWindowRect(tab)))
            listing=wait(lambda:self.form('List'),'marked listing')
            x,_,_,b=gui.GetWindowRect(listing)
            self.click(listing,(x+round(36*self.dpi/96),b-round(12*self.dpi/96)))
            self.click(tab,center(gui.GetWindowRect(tab)))
            wait(lambda:not self.form('List'),'close after toggle')
        def shutdown():
            self.guard()
            subprocess.run([str(self.exe),'--exit-test',str(self.h)],check=True,timeout=5)
            require(self.app.wait(timeout=6)==0,'Failed to stop trial')
        def relaunch():
            require(self.ours() and gui.GetForegroundWindow()==self.h,'Inactive test window')
            self.app=subprocess.Popen([str(self.exe),'--test-window',str(self.h)],cwd=self.exe.parent)
            wait(lambda:self.form('Tab'),'tab after relaunch')
        switch()
        self.until_colors({'1.1.4':'YM'},'persist-on')
        require(pref.read_text().strip()=='1','On preference not written')
        shutdown()
        # Multiple cells of one row. Remove the original body color so the two
        # exact table colors can be verified on the native row.
        require(self.doc.Range(139,143).Text=='原始记录','body sample changed')
        self.doc.Range(139,143).HighlightColorIndex=0
        t=self.doc.Tables(1)
        p=t.Cell(1,1).Range.Start
        self.doc.Range(p,p+1).HighlightColorIndex=6
        a=self.doc.Paragraphs(17).Range.Start
        insert='附加说明。\r'
        self.doc.Range(a,a).InsertBefore(insert)
        first=self.doc.Paragraphs(17).Range
        second=self.doc.Paragraphs(18).Range
        require(first.Text==insert and second.Text.startswith('北岸站第1组') and
                first.ParagraphFormat.OutlineLevel==10 and second.ParagraphFormat.OutlineLevel==10,'Unexpected paragraph styles')
        a,b=first.Start,second.Start
        self.doc.Range(a,a+2).HighlightColorIndex=4
        self.doc.Range(b+1,b+3).HighlightColorIndex=3
        self.doc.Range(0,0).Select()
        relaunch()
        self.until_colors({'1.1.4':'RM','1.2':'','1.2.1':'GC','1.2.2':''},'persist-reopened',15)
        self.log('PASS remembered enabled mode, multiple cells and two body paragraphs')
        self.doc.Range(a,a+2).Select()
        time.sleep(.7)
        self.doc.Range(a,a+2).HighlightColorIndex=0
        self.until_colors({'1.2.1':'C','1.2.2':''},'persist-one-remains',12)
        self.doc.Range(b+1,b+3).Select()
        time.sleep(.7)
        self.doc.Range(b+1,b+3).HighlightColorIndex=0
        self.until_colors({'1.2.1':'','1.1.4':'RM'},'persist-none',12)
        switch()
        self.until_colors({'1.1.4':'','1.1.2':'YG'},'persist-off')
        require(pref.read_text().strip()=='0','Off preference not written')
        shutdown()
        relaunch()
        self.until_colors({'1.1.4':'','1.1.2':'YG','1.1.3':'C'},'persist-off-reopened')
        self.log('PASS remembered disabled mode')

    def tabs(self):
        self.doc.Range(0,0).Select()
        tab=self.form('Tab')
        self.click(tab,center(gui.GetWindowRect(tab)))
        listing=wait(lambda:self.form('List'),'open marked list')
        def find_rows():
            rect=gui.GetWindowRect(listing)
            image,orig=self.snap()
            rows=hue_bands(image,rect,orig,'Y')
            if len(rows)==2 and len(hue_bands(image,rect,orig,'C'))==2 and len(hue_bands(image,rect,orig,'R'))==1:
                image.save(self.out/'13-list.png')
                return rows
            return None
        try:
            rows=wait(find_rows,'expected color bands in list')
        except TimeoutError:
            self.snap()[0].save(self.out/'13-list-diagnostic.png')
            raise
        x=center(gui.GetWindowRect(listing))[0]
        for y,expected in [(rows[1],615),(rows[0],46)]:
            self.click(listing,(x,y))
            self.click(listing,(x,y+(23*self.dpi+48)//96))
            wait(lambda:self.word.Selection.Start==expected,f'jump to {expected}',5)
            self.click(listing,(x,y))
            self.log('PASS list jump',expected)
        back=self.form('Back') or self.form('Tab')
        self.click(back,center(gui.GetWindowRect(back)))
        wait(lambda:not self.form('List'),'dismiss list')
        self.until_colors({'1.1.1':'Y','1.1.2':'YG'},'14-back')
        point=center(self.geometry()['1.1.3'])
        self.click(self.nav,point)
        wait(lambda:self.word.Selection.Start==104,'native click through overlay',5)
        self.log('PASS native click-through',104)

    def close(self):
        if self.observer:
            self.observer.close()
        if self.doc is not None and self.ours():
            try:
                if self.original_map is not None and self.doc.ActiveWindow.DocumentMap!=self.original_map:
                    self.doc.ActiveWindow.DocumentMap=self.original_map
                if self.original_view is not None and self.doc.ActiveWindow.View.Type!=self.original_view:
                    self.doc.ActiveWindow.View.Type=self.original_view
            finally:
                self.doc.Close(0)
        self.doc=None
        if self.word is not None and self.pid and self.pid not in self.before and not self.word.Documents.Count:
            self.word.Quit(0)
        self.word=None
        gc.collect()
        if self.app:
            try:
                self.app.wait(timeout=5)
                self.log('PASS trial exited on window close',self.app.returncode)
            except subprocess.TimeoutExpired:
                subprocess.run([str(self.exe),'--exit-test',str(self.h)], timeout=5,check=True)
                self.app.wait(timeout=5)
                self.log('Trial required --exit-test after close')
        if self.pid and self.pid not in self.before:
            wait(lambda:self.pid not in win32process.EnumProcesses(),'Word process cleanup',12,.2)
        require(sha(self.sample)==fixture_sha and sha(fixture)==fixture_sha,'Sample changed on disk')
        self.log('PASS isolated cleanup, fixture unchanged')


if __name__=='__main__':
    raise SystemExit('WordSmoke is a helper module. Run tests/DetailSmoke.py --help for the v2.3 CLI.')
