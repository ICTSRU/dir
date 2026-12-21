#!/usr/bin/env python3
"""Bump VERSION (single digit after the dot: x.9 -> (x+1).0), update files, prepend CHANGELOG entry.
Usage: bump_version.py [--major]   Prints the new version on stdout."""
import re, subprocess, sys, datetime, pathlib
R = pathlib.Path(__file__).resolve().parent.parent
cur = (R/'VERSION').read_text().strip()
maj, mino = map(int, cur.split('.'))
if '--major' in sys.argv: maj, mino = maj+1, 0
elif mino >= 9: maj, mino = maj+1, 0
else: mino += 1
new = f'{maj}.{mino}'

def sub(path, pat, rep, count=0):
    p = R/path; t = p.read_text(encoding='utf8'); p.write_text(re.sub(pat, rep, t, count=count), encoding='utf8')
sub('src/Code.gs', r"(APP_VERSION\s*=\s*')[^']*(')", rf"\g<1>{new}\g<2>")
sub('src/Code.gs', r"Version \d+\.\d+", f"Version {new}", 1)
sub('src/Index.html', r'(id="ver">v)[\d.]+', rf'\g<1>{new}')
sub('src/Index.html', r'(id="fv">v)[\d.]+', rf'\g<1>{new}')
sub('README.md', r'(Current version: \*\*v)[\d.]+', rf'\g<1>{new}')
(R/'VERSION').write_text(new+'\n')

try:
    last = subprocess.check_output(['git','describe','--tags','--abbrev=0'], cwd=R, text=True, stderr=subprocess.DEVNULL).strip(); rng = f'{last}..HEAD'
except Exception:
    rng = 'HEAD'
msgs = subprocess.check_output(['git','log',rng,'--pretty=%s','--no-merges'], cwd=R, text=True).splitlines()
msgs = [m for m in msgs if 'skip ci' not in m.lower() and not m.startswith('release:')] or ['Maintenance update']
entry = f'## v{new} — {datetime.date.today().isoformat()}\n' + ''.join(f'- {m}\n' for m in msgs) + '\n'
cl = (R/'CHANGELOG.md').read_text(encoding='utf8'); head, _, rest = cl.partition('\n')
(R/'CHANGELOG.md').write_text(head+'\n'+entry+rest, encoding='utf8')
print(new)
