"""python -B -X utf8 -u tests/DetailSmoke.py EXE EVIDENCE_DIR

Exercise the real 2.3 list, section switch and Word ranges in an isolated
read-only copy of NavTrial.docx. Only this synthetic fixture is captured.
"""
import argparse
import ctypes
import os
from pathlib import Path
import re
import shutil
import tempfile
import time

import win32gui as gui
from WordSmoke import Smoke, center, fixture, fixture_sha, now, require, sha, user, wait


TITLES = ['Y', 'YG', 'C', 'Y', 'R', 'C']
SECTIONS = ['Y', 'YG', 'C', 'YM', 'Y', 'R', 'C']


class DetailTrial(Smoke):
    def trace(self):
        return self.trace_file.read_text(encoding='utf-8-sig') if self.trace_file.exists() else ''

    def scans(self):
        return self.trace().count('scan begin')

    def unchanged(self, baseline, label):
        self.guard()
        delta = self.scans()-baseline
        self.log('new full scans', delta, label)
        require(delta == 0 and 'read error' not in self.trace(), 'Unexpected scan or error during '+label)

    def latest(self, groups, spans):
        states = re.findall(r'marks n=(\d+) complete=True spans=(\d+)', self.trace())
        return states and states[-1] == (str(groups), str(spans))

    def open_list(self, enabled):
        tab = wait(lambda: self.form('Tab'), 'fourth tab')
        if bool(self.form('List')) != enabled:
            self.click(tab, center(gui.GetWindowRect(tab)))
        wait(lambda: bool(self.form('List')) == enabled, 'expected list state')

    def toggle(self, sections):
        listing = wait(lambda: self.form('List'), 'list checkbox')
        x, _, _, b = gui.GetWindowRect(listing)
        self.click(listing, (x+round(36*self.dpi/96), b-round(12*self.dpi/96)))
        count, spans = (7, 9) if sections else (6, 7)
        wait(lambda: self.latest(count, spans), 'completed section switch')
        self.group_colors(SECTIONS if sections else TITLES, 'section switch')
        self.log('PASS sections', sections, 'groups', count, 'spans', spans)

    def show_group(self, index, colors, base, label, capture=False):
        self.group_click(index)
        self.group_colors(base[:index+1]+list(colors)+base[index+1:], label, save=capture)

    def jump(self, index, target, tone, label):
        self.guard()
        require(self.ours(), 'Jump outside test document')
        # Avoid false positives when an edit just selected the target.
        if self.word.Selection.Start == target:
            self.doc.Range(0,0).Select()
        self.group_click(index)
        def arrived():
            s = self.word.Selection
            return s.Start == s.End == target and self.doc.Range(target,target+1).HighlightColorIndex == tone
        wait(arrived, 'exact jump '+label, 6)
        self.log('PASS exact jump', label, target, 'color', tone)

    def edit(self, start, size, color, expected, label):
        baseline = self.scans()
        self.guard()
        require(self.ours(), 'Wrong document for test edit')
        span = self.doc.Range(start, start+size)
        span.Select()
        time.sleep(.7)
        self.guard()
        then = now()
        span.HighlightColorIndex = color
        self.group_colors(expected, label, timeout=8)
        require(self.doc.Range(start,start+size).HighlightColorIndex == color, 'Word did not apply edit')
        self.unchanged(baseline, label)
        self.log('PASS', label, 'ms', round((now()-then)*1000))

    def cross_paragraph(self):
        # One contiguous selection crosses the paragraph delimiter and must
        # yield two independent green detail rows in the same chapter.
        baseline = self.scans()
        require(self.doc.Range(50,55).Text == '装备\r河岸', 'Unexpected paragraph boundary')
        neutral = ['Y','Y']+SECTIONS[1:]
        both = ['YG','Y','G','G']+SECTIONS[1:]
        self.edit(50, 5, 4, both, 'selection-across-heading-and-body')
        for name, method, expected, color in (
                ('undo', self.doc.Undo, neutral, 0), ('redo', self.doc.Redo, both, 4)):
            self.guard()
            require(self.ours(), 'Wrong document during undo or redo')
            time.sleep(.55)
            method(1)
            require(all(self.doc.Range(i,i+1).HighlightColorIndex == color for i in [50,53]),
                    name+' did not affect both paragraphs')
            self.group_colors(expected, 'cross-paragraph '+name, timeout=8)
            self.log('PASS cross-paragraph', name)
        self.jump(2, 50, 4, 'end of heading')
        self.jump(3, 53, 4, 'start of body')
        self.edit(50, 5, 0, neutral, 'clear-across-heading-and-body')
        self.unchanged(baseline, 'cross-paragraph changes')

    def run_cross_only(self):
        wait(lambda: self.latest(6, 7), 'initial title index')
        self.open_list(True)
        self.toggle(True)
        self.show_group(0, 'Y', SECTIONS, 'first group')
        self.cross_paragraph()
        self.log('PASS cross-paragraph undo/redo')

    def details(self, extended=False):
        wait(lambda: self.latest(6, 7), 'six chapters with seven separate title marks')
        require(self.scans()==1, 'Unexpected startup scans')
        self.open_list(True)
        self.group_colors(TITLES, 'initial-groups', save=True)
        self.show_group(1, 'YG', TITLES, 'title-mixed', capture=True)
        self.restore_minimized(self.trace_file)
        self.group_colors(['Y','YG','Y','G']+TITLES[2:], 'title-mixed-restored')
        title = self.doc.Paragraphs(6).Range
        require(title.Text.strip()=='分布式光纤声波传感器', 'Unexpected synthetic title')
        self.jump(3, title.Start+title.Text.index('传感器'), 4, 'second color in heading')
        self.jump(2, title.Start, 7, 'first color in heading')
        self.group_click(1)
        self.show_group(0, 'Y', TITLES, 'before adding title color')
        require(self.doc.Range(50,52).Text=='装备', 'Wrong title range')
        self.edit(50, 2, 7, ['Y','Y','Y']+TITLES[1:], 'same-color-title')
        self.jump(2, 50, 7, 'second yellow in same heading')
        self.edit(50, 2, 4, ['YG','Y','G']+TITLES[1:], 'change-title-color')
        self.edit(50, 2, 0, ['Y','Y']+TITLES[1:], 'clear-title-color')
        self.group_click(0)
        time.sleep(.9)
        self.unchanged(1, 'all heading edits and jumps')
        self.toggle(True)
        baseline = self.scans()
        self.show_group(3, 'YM', SECTIONS, 'body-table', capture=True)
        cell = self.doc.Tables(1).Cell(1,2).Range
        require(cell.Text.rstrip('\r\x07')=='等待复查', 'Unexpected table sample')
        self.jump(5, cell.Start, 5, 'marked table cell')
        self.jump(4, 139, 7, 'partial body highlight')
        first_cell = self.doc.Tables(1).Cell(1,1).Range.Start
        self.edit(first_cell, 1, 6, SECTIONS[:3]+['YRM','Y','R','M']+SECTIONS[4:], 'second-table-cell')
        self.jump(5, first_cell, 6, 'new red in first cell')
        self.jump(6, cell.Start, 5, 'retained mark in second cell')
        self.edit(first_cell, 1, 0, SECTIONS[:4]+['Y','M']+SECTIONS[4:], 'clear-first-cell')
        self.group_click(3)
        self.show_group(0, 'Y', SECTIONS, 'before-identical-highlights')
        body = self.doc.Paragraphs(5).Range
        require(body.Text.count('水') == 2, 'Duplicate example missing')
        one = body.Start + body.Text.index('水')
        two = body.Start + body.Text.rindex('水')
        self.edit(one, 1, 7, ['Y','Y','Y']+SECTIONS[1:], 'first-yellow-body')
        self.edit(two, 1, 7, ['Y','Y','Y','Y']+SECTIONS[1:], 'second-identical-yellow-body')
        self.group_colors(['Y','Y','Y','Y']+SECTIONS[1:], 'duplicate-snippets', save=True)
        self.jump(3, two, 7, 'second identical snippet')
        self.jump(2, one, 7, 'first identical snippet')
        self.edit(one, 1, 0, ['Y','Y','Y']+SECTIONS[1:], 'remove-only-first-duplicate')
        self.jump(2, two, 7, 'remaining identical snippet')
        self.edit(two, 1, 0, ['Y','Y']+SECTIONS[1:], 'remove-last-duplicate')
        if extended:
            self.cross_paragraph()
        self.group_click(0)
        self.open_list(False)
        self.doc.Range(0,0).Select()
        self.until_colors({'1.1.1':'Y','1.1.2':'YG','1.1.3':'C','1.1.4':'YM'}, 'native-sections', 8)
        time.sleep(1)
        self.unchanged(baseline, 'all section edits and jumps')
        self.open_list(True)
        self.toggle(False)
        self.open_list(False)
        baseline = self.scans()
        self.panes()
        time.sleep(1)
        self.unchanged(baseline, 'native tab changes and reopening navigation')
        self.log('PASS v2.3 detail and local edit checks')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('exe', type=Path)
    parser.add_argument('out', type=Path)
    parser.add_argument('--extended', action='store_true', help='Also verify cross-paragraph undo/redo')
    parser.add_argument('--cross-only', action='store_true', help='Run only cross-paragraph and undo/redo')
    parser.add_argument('--auto', action='store_true', help='Run in auto fallback mode and wait out the timer')
    args = parser.parse_args()
    require(args.exe.is_file() and sha(fixture)==fixture_sha, 'Missing EXE or unexpected fixture')
    user.SetThreadDpiAwarenessContext(ctypes.c_void_p(-4))
    with tempfile.TemporaryDirectory(prefix='MarkNav23-') as tmp:
        sample = Path(tmp)/fixture.name
        shutil.copyfile(fixture, sample)
        trial = DetailTrial(args.exe.resolve(), args.out.resolve(), sample)
        trial.logfile = trial.out/'details.log'
        trial.trace_file = sample.parent/'test.log'
        os.environ['YN_TEST_LOG'] = str(trial.trace_file)
        (sample.parent/'test-sections.txt').write_text('0', encoding='ascii')
        if args.auto:
            (sample.parent/'test-options.txt').write_text('nav\nauto\n', encoding='ascii')
        try:
            trial.start()
            if args.cross_only:
                trial.run_cross_only()
            else:
                trial.details(args.extended)
            if args.auto:
                require('fallback=auto' in trial.trace(), 'Automatic mode did not load')
                time.sleep(4.2)
                trial.unchanged(1, 'automatic mode after local edits and timer delay')
                trial.log('PASS automatic mode kept the initial scan only')
        except Exception as ex:
            trial.log('FAIL', ex)
            raise
        finally:
            try:
                trial.close()
            finally:
                if trial.trace_file.exists():
                    shutil.copyfile(trial.trace_file, trial.out/'detail-trace.log')


if __name__ == '__main__':
    main()
