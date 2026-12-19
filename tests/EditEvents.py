"""Observe accessibility notifications in a disposable Word fixture, without the add-on.

Usage: python -X utf8 -u EditEvents.py OUTPUT_DIRECTORY
The log contains only event metadata, no document text or window titles.
"""
import ctypes as ct
from ctypes import wintypes as wt
from collections import Counter
import gc
from pathlib import Path
import shutil
import argparse
import tempfile
import time

import pythoncom
import win32com.client
import win32gui as gui
import win32process
from WordSmoke import fixture, fixture_sha, now, owner, require, sha, wait, windows


u32 = ct.WinDLL('user32', use_last_error=True)
Proc = ct.WINFUNCTYPE(None, wt.HANDLE, wt.DWORD, wt.HWND, wt.LONG, wt.LONG,
                      wt.DWORD, wt.DWORD)
install = u32.SetWinEventHook
install.argtypes = (wt.DWORD, wt.DWORD, wt.HMODULE, Proc, wt.DWORD, wt.DWORD, wt.DWORD)
install.restype = wt.HANDLE
remove = u32.UnhookWinEvent
remove.argtypes = (wt.HANDLE,)
remove.restype = wt.BOOL

names = {0x0004:'menustart', 0x0005:'menuend', 0x0006:'popupstart', 0x0007:'popupend',
         0x8000:'create', 0x8001:'destroy', 0x8002:'show', 0x8003:'hide',
         0x8004:'reorder', 0x8005:'focus', 0x8006:'selection', 0x8007:'selectionadd',
         0x8008:'selectionremove', 0x8009:'selectionwithin', 0x800a:'state',
         0x800b:'location', 0x800c:'name', 0x800d:'description', 0x800e:'value',
         0x8013:'invoked', 0x8014:'textselection', 0x8019:'liveregion'}


def observe(doc, h, pid, log):
    active = False
    records = Counter()

    @Proc
    def on_event(hook, event, hwnd, obj, child, thread, stamp):
        if not active or obj == -9:  # Never count the cursor as a document change.
            return
        if event < 0x8000 and event not in names and not 0x101 <= event <= 0x1ff:
            return
        try:
            cls = gui.GetClassName(hwnd) if hwnd else 'no-HWND'
        except Exception:
            cls = 'expired-HWND'
        records[(cls, event, obj, child)] += 1

    def guard():
        require(gui.GetForegroundWindow() == h and gui.IsWindow(h) and owner(h) == pid,
                'Test window is no longer foreground')

    def pump(seconds):
        deadline = now() + seconds
        while now() < deadline:
            guard()
            require(not pythoncom.PumpWaitingMessages(), 'Unexpected WM_QUIT')
            time.sleep(.01)
        pythoncom.PumpWaitingMessages()

    def phase(name, action=None, seconds=1.35):
        nonlocal active
        guard()
        pythoncom.PumpWaitingMessages()
        records.clear()
        active = True
        try:
            if action:
                action()
            pump(seconds)
        finally:
            active = False
        log(name, 'events', sum(records.values()), 'groups', len(records))
        for (cls, ev, obj, child), n in sorted(records.items()):
            log(' ', cls, '0x%04X' % ev, names.get(ev, 'other'), 'obj', obj, 'child', child, 'count', n)

    def set_color(a, b, color):
        doc.Range(a, b).HighlightColorIndex = color

    def verify(a, b, color):
        require(doc.Range(a, b).HighlightColorIndex == color, 'Unexpected highlight')
        selection = doc.ActiveWindow.Selection
        require((selection.Start, selection.End) == (50, 52), 'Selection drifted')

    guard()
    doc.Range(50, 52).Select()
    verify(50, 52, 0)
    verify(615, 616, 7)
    insert = doc.Paragraphs(9).Range.Start
    length = doc.Content.End
    require(pid > 0, 'Missing process ID')
    hook = install(1, 0x80ff, None, on_event, pid, 0, 0)  # WINEVENT_OUTOFCONTEXT
    if not hook:
        raise ct.WinError(ct.get_last_error())
    try:
        started = now()
        pump(.65)
        phase('idle-before', seconds=2.1)
        phase('same-selection-add', lambda: set_color(50, 52, 4))
        verify(50, 52, 4)
        phase('same-selection-clear', lambda: set_color(50, 52, 0))
        verify(50, 52, 0)
        phase('distant-title-recolor', lambda: set_color(615, 616, 6))
        verify(615, 616, 6)
        phase('insert-body', lambda: doc.Range(insert, insert).InsertBefore('测试'))
        require(doc.Content.End == length + 2, 'Insertion failed')
        phase('delete-body', lambda: doc.Range(insert, insert + 2).Delete())
        require(doc.Content.End == length, 'Deletion failed')
        phase('collapse-selection', lambda: doc.Range(53, 53).Select())
        phase('move-caret', lambda: doc.Range(55, 55).Select())
        phase('idle-after', seconds=1.5)
        log('Observation seconds', round(now() - started, 2))
    finally:
        if not remove(hook):
            raise ct.WinError(ct.get_last_error())


def run(path, log):
    before = set(win32process.EnumProcesses())
    app = win32com.client.DispatchEx('Word.Application')
    require(not app.Documents.Count, 'Word instance not isolated')
    app.AutomationSecurity = 3
    doc = app.Documents.Open(str(path), ConfirmConversions=False, ReadOnly=True,
                             AddToRecentFiles=False, Visible=True)
    h = int(doc.ActiveWindow.Hwnd)
    pid = owner(h)
    require(pid and pid not in before and Path(doc.FullName) == path and doc.ReadOnly,
            'Unexpected Word instance')
    view = state = None
    try:
        app.Visible = True
        doc.Activate()
        view = doc.ActiveWindow.View.Type
        if view != 3:
            doc.ActiveWindow.View.Type = 3
        wait(lambda: doc.ActiveWindow.View.Type == 3, 'print layout', 4)
        state = doc.ActiveWindow.DocumentMap
        if not state:
            doc.ActiveWindow.DocumentMap = True
        if gui.GetForegroundWindow() != h:
            try:
                gui.SetForegroundWindow(h)
            except Exception:
                pass
        wait(lambda: gui.GetForegroundWindow() == h, 'test window foreground', 5)
        wait(lambda: windows(h, lambda w: owner(w) == pid and gui.GetClassName(w) == 'MsoCommandBar'
                             and gui.GetWindowText(w) in ('导航', 'Navigation')), 'native navigation', 4)
        log('Isolated Word PID', pid)
        observe(doc, h, pid, log)
    finally:
        if gui.IsWindow(h) and owner(h) == pid and Path(doc.FullName) == path and doc.ReadOnly:
            try:
                if state is not None and doc.ActiveWindow.DocumentMap != state:
                    doc.ActiveWindow.DocumentMap = state
                if view is not None and doc.ActiveWindow.View.Type != view:
                    doc.ActiveWindow.View.Type = view
            finally:
                doc.Close(0)
                if not app.Documents.Count:
                    app.Quit(0)
        doc = app = None
        gc.collect()
        wait(lambda: pid not in win32process.EnumProcesses(), 'Word cleanup', 15, .15)
        require(sha(path) == fixture_sha == sha(fixture), 'File changed on disk')
        log('Isolated Word closed, sample unchanged')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('out', type=Path)
    out = parser.parse_args().out.resolve()
    out.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='EditEvents-') as temp, (out/'events.log').open('w', encoding='utf-8') as stream:
        def write(*items):
            print(*items, flush=True)
            print(*items, file=stream, flush=True)
        require(sha(fixture) == fixture_sha, 'Unknown fixture')
        sample = Path(temp)/'EditEvents.docx'
        shutil.copyfile(fixture, sample)
        run(sample, write)
