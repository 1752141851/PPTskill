"""Console and subprocess encoding contract for Windows command-line helpers."""
import os
import sys


def configure_console():
    os.environ['PYTHONIOENCODING'] = 'utf-8'
    os.environ['PYTHONUTF8'] = '1'
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, 'reconfigure'):
            stream.reconfigure(encoding='utf-8', errors='replace')


def finding_delta(before, after):
    """Compare individual findings, not net totals; keep repeated findings counted."""
    from collections import Counter
    def key(f):
        return (f.get('page'), f.get('shape', f.get('name')), f.get('code'),
                f.get('level'), f.get('detail'))
    old = Counter(key(f) for f in before.get('findings', []))
    new = []
    for finding in after.get('findings', []):
        k = key(finding)
        if old[k]:
            old[k] -= 1
        else:
            new.append(finding)
    return new


def new_work_dir(label):
    """Keep generated test artifacts outside the installed skill; preserve each run."""
    import tempfile
    from pathlib import Path
    configured = os.environ.get('WORKPPT_WORKDIR')
    base = Path(configured).expanduser().resolve() if configured else Path(
        os.environ.get('LOCALAPPDATA') or tempfile.gettempdir()) / 'workPPTskill' / 'runs'
    skill = Path(__file__).resolve().parents[1]
    base = base.resolve()
    if base == skill or skill in base.parents:
        raise ValueError('WORKPPT_WORKDIR must be outside the skill directory')
    base.mkdir(parents=True, exist_ok=True)
    return Path(tempfile.mkdtemp(prefix=label + '-', dir=base))
