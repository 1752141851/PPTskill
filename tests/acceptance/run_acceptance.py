"""Portable structural acceptance. --require-delivery additionally enforces reviewed delivery.
Exit codes: 0 structural success, 1 failure, 77 skipped/incomplete requested gate.
"""
import argparse, json, os, subprocess, sys, tempfile
from pathlib import Path
ROOT=Path(__file__).resolve().parents[2]
sys.path.insert(0,str(ROOT/'scripts'))
from runtime_support import configure_console, new_work_dir

CASES={'A':'acceptance_a_new.py','B':'acceptance_b_portable.py'}

def aggregate(codes):
    if not codes or any(c not in (0,77) for c in codes): return 1
    return 77 if 77 in codes else 0

def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('cases',nargs='*')
    ap.add_argument('--skip-render',action='store_true')
    ap.add_argument('--require-delivery',action='store_true')
    a=ap.parse_args()
    names=[x.upper() for x in a.cases] or list(CASES)
    if any(n not in CASES for n in names): ap.error('cases must be A or B')
    run=new_work_dir('acceptance-suite')
    rows=[]
    for name in names:
        out=run/name
        cmd=[sys.executable,str(Path(__file__).parent/CASES[name]),'--out',str(out)]
        if a.skip_render:cmd.append('--skip-render')
        child=subprocess.run(cmd,cwd=str(ROOT))
        status={}
        if (out/'delivery_status.json').exists():
            status=json.loads((out/'delivery_status.json').read_text(encoding='utf-8'))
        rows.append(dict(case=name,exit_code=child.returncode,
            structural_status='PASS' if child.returncode==0 else 'SKIP' if child.returncode==77 else 'FAIL',
            delivery_status=status.get('delivery_status','NOT_RUN'),output=str(out)))
    rc=aggregate([r['exit_code'] for r in rows])
    if a.require_delivery and rc==0 and any(r['delivery_status']!='PASS' for r in rows): rc=77
    summary=dict(cases=rows,exit_code=rc,scope='structural regression',
        delivery_gate_requested=a.require_delivery,boundary='Structural PASS does not mean animation playback or visual review passed.')
    (run/'summary.json').write_text(json.dumps(summary,ensure_ascii=False,indent=2),encoding='utf-8')
    print(json.dumps(summary,ensure_ascii=False,indent=2))
    return rc

if __name__=='__main__':
    configure_console()
    sys.exit(main())
