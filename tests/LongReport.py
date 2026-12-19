"""python -B -X utf8 -u tests/LongReport.py EXE EVIDENCE_DIR

Build a disposable 3,600-paragraph DOCX and check the real Word navigation pane.
"""
import argparse
import ctypes
import gc
import os
from pathlib import Path
import re
import subprocess
import tempfile
import time
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from docx import Document
from docx.enum.text import WD_COLOR_INDEX

import win32api
import win32com.client
import win32gui as gui
import win32process
from WordSmoke import Smoke, center, hue_bands, now, owner, require, sha, user, wait


def make_report(path):
    """Six marked headings, each followed by one marked and 598 plain paragraphs."""
    doc = Document()
    for section in range(1, 7):
        heading = doc.add_heading(f'第 {section} 章 ', level=1)
        heading.add_run('检查要点').font.highlight_color = WD_COLOR_INDEX.YELLOW
        for row in range(1, 600):
            para = doc.add_paragraph(f'第 {section} 章第 {row} 条记录。')
            if row == 1:
                para.add_run('正文标注').font.highlight_color = WD_COLOR_INDEX.YELLOW
            para.add_run('这段文字用于测试长文档中章节导航、突出显示和局部更新。')
    doc.save(path)


def expected(path, sections):
    # Validate the generated XML independently before using it as the jump oracle.
    with ZipFile(path) as z:
        doc = ET.fromstring(z.read('word/document.xml'))
    ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
    paras = doc.findall('.//w:body/w:p', ns)
    require(len(paras) == 3600, 'Unexpected number of test paragraphs')
    ids = []
    for i, para in enumerate(paras):
        style = para.find('w:pPr/w:pStyle', ns)
        heading = style is not None and style.get('{'+ns['w']+'}val') == 'Heading1'
        if heading:
            ids.append([i])
        elif sections and para.find('.//w:highlight', ns) is not None:
            ids[-1].append(i)
    require(len(ids) == 6 and all(len(group) == 1 + int(sections) for group in ids),
            'Unexpected generated heading or highlight count')

    def truth(i):
        parts = []
        for run in paras[i].iter('{'+ns['w']+'}r'):
            text = ''.join(t.text or '' for t in run.findall('w:t', ns))
            highlight = run.find('w:rPr/w:highlight', ns)
            yellow = highlight is not None and highlight.get('{'+ns['w']+'}val') == 'yellow'
            if text:
                parts.append((text, yellow))
        plain = ''.join(t for t, _ in parts)
        marked = ''.join(t for t, colored in parts if colored)
        require(marked.strip() and plain.count(marked) == 1, 'Ambiguous reference paragraph')
        return plain, plain.index(marked), marked
    return [[truth(i) for i in group] for group in ids]


class Report(Smoke):
    def open_report(self):
        self.logfile = self.out / 'long-report.log'
        self.log('BEGIN exe sha256', sha(self.exe))
        self.word = win32com.client.DispatchEx('Word.Application')
        require(not self.word.Documents.Count, 'Word instance not isolated')
        self.word.AutomationSecurity = 3
        self.word.DisplayAlerts = 0
        self.doc = self.word.Documents.Open(str(self.sample), ConfirmConversions=False, ReadOnly=True,
                                            AddToRecentFiles=False, NoEncodingDialog=True, Visible=True)
        self.h = int(self.doc.ActiveWindow.Hwnd)
        self.pid = owner(self.h)
        require(self.pid and self.ours(), 'Unexpected Word instance')
        self.word.Visible = True
        self.doc.Activate()
        if gui.GetForegroundWindow() != self.h:
            try:
                gui.SetForegroundWindow(self.h)
            except gui.error:
                pass
        self.guard()
        self.original_view = self.doc.ActiveWindow.View.Type
        if self.original_view != 3:
            self.doc.ActiveWindow.View.Type = 3
        self.original_map = self.doc.ActiveWindow.DocumentMap
        if not self.original_map:
            self.doc.ActiveWindow.DocumentMap = True
        self.bar = wait(lambda: self.child(self.h, 'MsoCommandBar', ('导航', 'Navigation')), 'navigation')
        self.dpi = user.GetDpiForWindow(self.h)
        self.log('Word', self.word.Version, self.word.Build, 'dpi', self.dpi, 'TOCs', self.doc.TablesOfContents.Count)
        time.sleep(1)

    def check_idle(self, trace):
        self.guard()
        body = wait(lambda: self.child(self.h, '_WwG'), 'Word editor')
        pos = center(gui.GetWindowRect(body))
        require(owner(gui.WindowFromPoint(pos)) == self.pid, 'Editor obscured')
        busy = {gui.LoadCursor(0, kind) for kind in (32514, 32650)}
        original = win32api.GetCursorPos()
        episodes = samples = 0
        previous = False
        try:
            win32api.SetCursorPos(pos)
            time.sleep(.6)
            start = now()
            while now() - start < 5:
                flags, handle, point = gui.GetCursorInfo()
                require(gui.GetForegroundWindow()==self.h, 'Test window inactive')
                # Accept cursor movement inside the editor, never sample over other apps.
                target=gui.WindowFromPoint(point)
                require(target==body or gui.IsChild(body,target), 'Mouse left the document editor')
                current = flags == 1 and handle in busy
                episodes += int(current and not previous)
                previous = current
                samples += 1
                time.sleep(.002)
        finally:
            if win32api.GetCursorPos() == pos:
                win32api.SetCursorPos(original)
        scans = trace.read_text(encoding='utf-8-sig').count('scan begin')
        self.log('idle 5s samples', samples, 'busy episodes', episodes, 'total scans', scans)
        require(scans == 1 and episodes == 0, 'Unexpected scan or busy cursor during idle')

    def verify_position(self, truth, after_toc):
        text, offset, marked = truth
        selection = self.word.Selection
        if selection.Start < after_toc or selection.Start != selection.End:
            return False
        para = selection.Range.Paragraphs.First.Range
        if para.Text.rstrip('\r\x07') != text:
            return False
        # Use Word's visible prefix to verify the offset of the actual highlight.
        prefix = self.doc.Range(para.Start, selection.Start).Text or ''
        if prefix != text[:offset]:
            return False
        if not offset:
            return para.Start == selection.Start and self.doc.Range(para.Start, para.Start+1).HighlightColorIndex == 7
        if self.doc.Range(selection.Start, selection.Start+1).HighlightColorIndex == 7:
            return True
        # Word can snap a collapsed field-result caret to the field delimiter.
        for field in para.Fields:
            result = field.Result
            if (selection.Start in (field.Code.Start-1, result.Start) and
                    marked.startswith(result.Text or '') and result.HighlightColorIndex == 7):
                return True
        return False

    def verify_list(self, groups, trace, start):
        tab = wait(lambda: self.form('Tab'), 'fourth tab')
        self.group_colors('Y'*len(groups), 'exact collapsed yellow group rows')
        self.log('launch to visually verified full list ms', round((now()-start)*1000))
        self.check_idle(trace)
        toc_end = self.doc.TablesOfContents(1).Range.End if self.doc.TablesOfContents.Count else 0
        jumps = 0
        for i, group in enumerate(groups):
            self.group_click(i)
            self.group_colors('Y'*(len(groups)+len(group)), 'expanded group '+str(i+1))
            if i == 0:
                self.restore_minimized(trace)
                self.group_colors('Y'*(len(groups)+len(group)), 'same expanded group after restore')
            for j, detail in enumerate(group):
                self.group_click(i+j+1)
                try:
                    wait(lambda: self.verify_position(detail, toc_end), f'group {i+1} detail {j+1}', 5)
                except TimeoutError:
                    sel = self.word.Selection
                    p = sel.Range.Paragraphs.First.Range
                    self.log('jump mismatch, relative offsets actual/expected',
                             sel.Start-p.Start, detail[1], 'fields', p.Fields.Count,
                             'same paragraph', p.Text.rstrip('\r\x07') == detail[0])
                    raise
                jumps += 1
            self.group_click(i)
        self.log('PASS yellow groups and verified exact highlight jumps', len(groups), jumps)
        tab = wait(lambda: self.form('Tab'), 'fourth tab after restore')
        self.click(tab, center(gui.GetWindowRect(tab)))

        def native():
            ink = self.form('Ink')
            if not ink or self.form('List'):
                return False
            image, origin = self.snap()
            return hue_bands(image, gui.GetWindowRect(ink), origin, 'Y')

        bands = wait(native, 'native tree markers after jumping and closing the list')
        self.log('PASS visible yellow rows in scrolled native tree', len(bands))
        require(trace.read_text(encoding='utf-8-sig').count('scan begin') == 1, 'Unexpected scan during jumps')

    def check_incremental(self,trace,initial_count):
        # Only edit the disposable read-only copy, after checking jump invariants.
        self.guard()
        require(self.ours() and sha(self.sample)==self.sample_sha, 'Wrong local edit target')
        p=self.word.Selection.Range.Paragraphs.First
        for _ in range(48):
            p=p.Next(1)
            if p is None:break
            r=p.Range
            if r.Tables.Count or r.Fields.Count or r.ParagraphFormat.OutlineLevel!=10:continue
            if r.HighlightColorIndex==0 and (r.Text or '')[:8].strip() and r.End-r.Start>9:break
        else:raise RuntimeError('No suitable plain paragraph')
        require(p is not None,'Reached end of file')
        r=self.doc.Range(r.Start,r.Start+8)
        require(r.HighlightColorIndex==0, 'Unexpected format')
        r.Select()
        time.sleep(1.15)
        for color,action in [(4,'add'),(6,'recolor'),(0,'remove')]:
            self.guard()
            require(self.ours(),'No longer the disposable document')
            before=trace.read_text(encoding='utf-8-sig')
            since=now()
            self.word.Selection.Range.HighlightColorIndex=color
            def updated():
                data=trace.read_text(encoding='utf-8-sig')
                require(data.count('scan begin')==1 and 'read error' not in data, 'repeated scan or error')
                new=data[len(before):]
                return 'local update sources=' in new and f'complete=True spans={initial_count+int(color!=0)}' in new
            wait(updated,'local '+action,7)
            self.log('PASS long document',action,'ms',round((now()-since)*1000),'new full scans 0')
            time.sleep(.65)
        self.check_idle(trace)
        data=trace.read_text(encoding='utf-8-sig')
        require('uncertain ' not in data, 'Unexpected uncertainty while editing')
        self.log('PASS long document editing and idle')

    def run_mode(self, sections):
        self.guard()
        require(self.ours(), 'Wrong test document')
        self.doc.Range(0, 0).Select()
        groups = expected(self.sample, sections)
        before = self.snapshot_doc()
        trace = self.sample.parent / ('sections.log' if sections else 'headings.log')
        (trace.parent / 'test-sections.txt').write_text(str(int(sections)), encoding='ascii')
        env = dict(os.environ, YN_TEST_LOG=str(trace))
        self.log('sections', sections)
        start = now()
        self.app = subprocess.Popen([str(self.exe), '--test-window', str(self.h)], cwd=self.exe.parent, env=env)
        try:
            first = None
            opened = False
            while now() - start < 45:
                self.guard()
                data = trace.read_text(encoding='utf-8-sig') if trace.exists() else ''
                require('read error' not in data and data.count('scan begin') <= 1, 'Read error or repeated scan')
                if first is None and re.search(r'marks n=[1-9]\d* complete=', data):
                    first = round((now()-start)*1000)
                if first is not None and not opened and self.form('Tab'):
                    self.click(self.form('Tab'), center(gui.GetWindowRect(self.form('Tab'))))
                    opened = True
                    continue
                done = re.search(r'marks n=(\d+) complete=True spans=(\d+)', data)
                if done and opened:
                    full = round((now()-start)*1000)
                    self.log('launch to first nonempty / complete ms', first, full, 'groups', done[1], 'spans', done[2])
                    require(f'sections={sections}' in data and int(done[1]) == len(groups), 'Wrong mode/count')
                    require(sum(map(len,groups)) == int(done[2]), 'Unexpected detail count')
                    break
                time.sleep(.02)
            else:
                raise TimeoutError('Incomplete indexing after 45s')
            require(self.snapshot_doc() == before, 'Selection, save, search or length changed on load')
            self.verify_list(groups, trace, start)
            require(self.doc.Saved == before['saved'] and self.doc.Content.End == before['length'],
                    'Jump changed document')
            if sections and args.local_edits:self.check_incremental(trace,int(done[2]))
        finally:
            if self.app.poll() is None:
                subprocess.run([str(self.exe), '--exit-test', str(self.h)], check=True, timeout=6)
            require(self.app.wait(timeout=8) == 0, 'Test process exit')
            self.app = None

    def close_report(self):
        if self.pid and self.ours():
            try:
                if self.original_map is not None and self.doc.ActiveWindow.DocumentMap != self.original_map:
                    self.doc.ActiveWindow.DocumentMap = self.original_map
                if self.original_view is not None and self.doc.ActiveWindow.View.Type != self.original_view:
                    self.doc.ActiveWindow.View.Type = self.original_view
            finally:
                self.doc.Close(0)
                if not self.word.Documents.Count:
                    self.word.Quit(0)
            self.word = self.doc = None
            gc.collect()
            wait(lambda: self.pid not in win32process.EnumProcesses(), 'Word process cleanup', 18, .15)
        require(sha(self.sample) == self.sample_sha, 'Disk document changed')
        self.log('PASS cleanup and unchanged file hash')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('exe', type=Path)
    parser.add_argument('out', type=Path)
    parser.add_argument('--mode', choices=('headings','sections','both'), default='both')
    parser.add_argument('--local-edits',action='store_true')
    args = parser.parse_args()
    require(args.exe.is_file(), 'Missing EXE')
    user.SetThreadDpiAwarenessContext(ctypes.c_void_p(-4))
    with tempfile.TemporaryDirectory(prefix='WordLong-') as temp:
        copy = Path(temp)/'LongReport.docx'
        make_report(copy)
        test = Report(args.exe.resolve(), args.out.resolve(), copy)
        test.sample_sha = sha(copy)
        ctypes.windll.winmm.timeBeginPeriod(1)
        try:
            test.open_report()
            for mode in {'headings': (False,), 'sections': (True,), 'both': (False, True)}[args.mode]:
                test.run_mode(mode)
        finally:
            ctypes.windll.winmm.timeEndPeriod(1)
            test.close_report()
        test.log('PASS both modes' if args.mode == 'both' else 'PASS '+args.mode)
