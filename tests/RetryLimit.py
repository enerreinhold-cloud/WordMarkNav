"""Inject a repeated Find result only in a disposable build and verify UI recovery."""
import argparse
import ctypes
import os
from pathlib import Path
import shutil
import subprocess
import tempfile
import time

import win32gui as gui
from WordSmoke import Smoke, center, fixture, fixture_sha, require, sha, tones, user, wait


def check(out):
    root = Path(__file__).resolve().parents[1]
    require(sha(fixture) == fixture_sha, 'Unrecognized synthetic fixture')
    with tempfile.TemporaryDirectory(prefix='NavRetryTest-') as tmp:
        work = Path(tmp)
        shutil.copytree(root/'src', work/'src')
        shutil.copyfile(root/'Build.ps1', work/'Build.ps1')
        src = work/'src'/'WordReader.cs'
        code = src.read_text(encoding='utf-8-sig')
        marker = 'int first=area.Start,last=area.End;'
        require(code.count(marker) == 1, 'Review injection point')
        fault = 'if(pos>0 && System.IO.File.Exists("repeat.test")){first=pos-1;last=pos;}'
        src.write_text(code.replace(marker, marker+'\n                    '+fault), encoding='utf-8-sig')
        subprocess.run(['pwsh.exe', '-NoProfile', '-File', str(work/'Build.ps1')],
                       check=True, timeout=40, cwd=work, creationflags=subprocess.CREATE_NO_WINDOW)
        exe = work/'build'/'Word标注导航.exe'
        switch = exe.parent/'repeat.test'
        trace = work/'trace.log'
        os.environ['YN_TEST_LOG'] = str(trace)
        sample = work/fixture.name
        shutil.copyfile(fixture, sample)
        smoke = Smoke(exe, out, sample)
        smoke.log('FAULT TEST ONLY, temporary binary, unmodified release excluded')

        def log():
            return trace.read_text(encoding='utf-8-sig') if trace.is_file() else ''

        try:
            smoke.start()
            wait(lambda: 'marks n=6 complete=True' in log(), 'initial success')
            tab = wait(lambda: smoke.form('Tab'), 'fourth tab')
            smoke.click(tab, center(gui.GetWindowRect(tab)))
            listing = wait(lambda: smoke.form('List'), 'list')
            x, y, r, b = gui.GetWindowRect(listing)
            height = (23*smoke.dpi+48)//96
            refresh = (r-round(20*smoke.dpi/96), b-round(12*smoke.dpi/96))
            prefix = len(log())
            switch.touch()
            smoke.click(listing, refresh)
            wait(lambda: 'scan paused' in log()[prefix:], 'bounded failure')
            smoke.restore_minimized(trace)
            time.sleep(5)
            trace_after = log()[prefix:]
            for key, expected in [('scan begin', 3), ('retry find range', 3), ('read error', 3),
                                  ('complete=True', 0), ('scan paused', 1)]:
                require(trace_after.count(key) == expected, 'Unexpected count for '+key)
            image, origin = smoke.snap()
            colors = [tones(image, (x, y+i*height, r, y+(i+1)*height), origin) for i in range(7)]
            require(colors == ['Y', 'YG', 'C', 'Y', 'R', 'C', ''], 'Previous results lost')
            smoke.log('PASS paused after three failures, no retry after minimize and 5 s idle, retained six original rows')
            switch.unlink()
            resume = len(log())
            smoke.click(listing, refresh)
            wait(lambda: 'marks n=6 complete=True' in log()[resume:], 'manual recovery')
            require(log()[resume:].count('scan begin') == 1, 'Unexpected restart')
            smoke.log('PASS one manual refresh restored a successful complete scan')
        finally:
            try:smoke.close()
            finally:
                if trace.exists():shutil.copyfile(trace,out/'fault-trace.log')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('out', type=Path)
    user.SetThreadDpiAwarenessContext(ctypes.c_void_p(-4))
    check(parser.parse_args().out.resolve())
