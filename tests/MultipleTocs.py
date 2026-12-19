"""Real Word regression: use a disposable, unsaved document with two TOC fields."""
import argparse
import ctypes
import gc
import os
from pathlib import Path
import subprocess
import tempfile

import win32com.client
import win32gui as gui
import win32process
from WordSmoke import Smoke, center, owner, require, sha, tones, user, wait


def exercise(test):
    doc = test.doc
    doc.Content.Text = 'Before\rText A\r\rBetween\rText B\r\rAfter\rText C\rBody only\rText D\r'
    for i in [1, 4, 7, 9]:
        doc.Paragraphs(i).Range.Style = -2  # wdStyleHeading1
    for i in [6, 3]:
        pos = doc.Paragraphs(i).Range.Start
        doc.TablesOfContents.Add(doc.Range(pos, pos), UseHeadingStyles=True,
                                 UpperHeadingLevel=1, LowerHeadingLevel=3)
    require(doc.TablesOfContents.Count == 2, 'Expected two TOCs')
    for toc in doc.TablesOfContents:
        toc.Range.HighlightColorIndex = 5  # magenta should never appear

    def locate(label):
        match = [p.Range for p in doc.Paragraphs if p.Range.Text.strip() == label]
        require(len(match) == 1, 'Expected unique heading or paragraph')
        return match[0].Start

    labels = ['Before', 'Between', 'After', 'Body only']
    starts = [locate(label) for label in labels]
    a, b = doc.TablesOfContents(1).Range, doc.TablesOfContents(2).Range
    require(starts[0] < a.Start < a.End <= starts[1] < b.Start < b.End <= starts[2],
            'Unexpected TOC layout')
    for at, color in zip(starts[:3] + [locate('Text D')], [7, 4, 3, 6]):
        doc.Range(at, at+2).HighlightColorIndex = color
    doc.Range(0, 0).Select()
    test.word.Visible = True
    doc.Activate()
    if gui.GetForegroundWindow() != test.h:
        try:
            gui.SetForegroundWindow(test.h)
        except gui.error:
            pass
    test.guard()
    test.original_map = doc.ActiveWindow.DocumentMap
    doc.ActiveWindow.DocumentMap = True
    test.bar = wait(lambda: test.child(test.h, 'MsoCommandBar', ('导航', 'Navigation')), 'navigation')
    dpi = user.GetDpiForWindow(test.h)
    test.dpi = dpi
    height = (23*dpi+48)//96
    trace = test.sample.parent / 'multi.log'
    env = dict(os.environ, YN_TEST_LOG=str(trace))
    (trace.parent/'test-sections.txt').write_text('1', encoding='ascii')
    before = test.snapshot_doc()
    test.app = subprocess.Popen([str(test.exe), '--test-window', str(test.h)], env=env)
    tab = wait(lambda: test.form('Tab'), 'tab')
    test.click(tab, center(gui.GetWindowRect(tab)))
    listing = wait(lambda: test.form('List'), 'list')

    def assert_rows(colors, scans):
        def matched():
            data = trace.read_text(encoding='utf-8-sig')
            require('read error' not in data and data.count('scan begin') <= scans, 'Retry loop')
            if f'marks n={len(colors)} complete=True' not in data:
                return False
            image, origin = test.snap()
            x, y, r, _ = gui.GetWindowRect(listing)
            return [tones(image, (x, y+i*height, r, y+(i+1)*height), origin)
                    for i in range(len(colors)+1)] == list(colors) + ['']
        wait(matched, 'correct colors before/between/after TOCs')
        test.log('PASS two highlighted TOCs excluded, ordered colors', colors)

    assert_rows('YGCR', 1)
    require(test.snapshot_doc() == before, 'Unexpected document state change')
    x, y, r, bottom = gui.GetWindowRect(listing)
    for i, pos in enumerate(starts[:3]+[locate('Text D')]):
        test.group_click(i)
        test.group_click(i+1)
        wait(lambda: test.word.Selection.Start == pos, 'jump across TOC fields')
        test.group_click(i)
    test.log('PASS precise jumps across two TOCs', len(starts))
    test.click(listing, (x+round(36*dpi/96), bottom-round(12*dpi/96)))
    assert_rows('YGC', 1)


def main(exe, out):
    user.SetThreadDpiAwarenessContext(ctypes.c_void_p(-4))
    with tempfile.TemporaryDirectory(prefix='NavTOCs-') as temp:
        test = Smoke(exe, out, Path(temp)/'sample.docx')
        test.logfile = out/'multi-toc.log'
        test.log('BEGIN', sha(exe))
        test.word = win32com.client.DispatchEx('Word.Application')
        require(not test.word.Documents.Count, 'Unexpected documents')
        test.word.AutomationSecurity = 3
        test.word.DisplayAlerts = 0
        test.doc = test.word.Documents.Add()
        test.sample = Path(temp)/test.doc.Name
        test.h = int(test.doc.ActiveWindow.Hwnd)
        test.pid = owner(test.h)
        require(test.pid and test.pid not in test.before, 'Unexpected Word instance')
        try:
            exercise(test)
        finally:
            try:
                if test.app and test.app.poll() is None:
                    subprocess.run([str(exe), '--exit-test', str(test.h)], check=True, timeout=6)
                    test.app.wait(timeout=8)
            finally:
                if owner(test.h) == test.pid and test.doc.Name == test.sample.name:
                    try:
                        if test.original_map is not None:
                            test.doc.ActiveWindow.DocumentMap = test.original_map
                    finally:
                        test.doc.Close(0)
                        if not test.word.Documents.Count:
                            test.word.Quit(0)
        test.doc = test.word = None
        gc.collect()
        wait(lambda: test.pid not in win32process.EnumProcesses(), 'Word cleanup', 16, .15)
        test.log('PASS test document closed without saving')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('exe', type=Path)
    parser.add_argument('out', type=Path)
    args = parser.parse_args()
    main(args.exe.resolve(), args.out.resolve())
