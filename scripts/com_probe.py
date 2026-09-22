"""PowerPoint open/render/property checks. These do not verify slideshow playback.

Windows uses a bundled PowerShell COM backend; pywin32 is not required.
Existing PowerPoint sessions are left untouched and reported as BLOCKED.
"""
import argparse
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

HERE = Path(__file__).resolve().parent


def capability():
    if sys.platform != 'win32':
        return dict(ok=False, reason='PowerPoint COM requires Windows')
    shell = shutil.which('powershell.exe') or shutil.which('pwsh.exe')
    if not shell:
        return dict(ok=False, reason='PowerShell is unavailable')
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r'PowerPoint.Application\CLSID'):
            pass
    except OSError:
        return dict(ok=False, reason='PowerPoint desktop COM is not registered')
    return dict(ok=True, shell=shell, reason='PowerPoint COM registered; actual open is checked per file')


def probe(path, export_dir=None, size=(1600,900), timeout=90):
    cap = capability()
    fail = dict(ok=False, open_status='NOT_RUN', render_status='NOT_RUN', playback_status='NOT_RUN')
    if not cap['ok']:
        return dict(fail, reason=cap['reason'])
    path = Path(path).resolve()
    if not path.is_file():
        return dict(fail, reason='Input PPTX does not exist: '+str(path))
    if export_dir and Path(export_dir).exists() and any(Path(export_dir).iterdir()):
        return dict(fail, reason='Export directory must be empty; existing files were left untouched')
    # Private copy prevents automation from reusing a user-open document. ASCII
    # temporary paths avoid export failures on affected Office installations.
    parent = Path(tempfile.gettempdir())
    if not str(parent).isascii():
        parent = Path(os.environ.get('SystemDrive','C:')+'/Temp')
        parent.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='workppt-probe-',dir=parent) as tmp:
        tmp=Path(tmp)
        source=tmp/'input.pptx'; shutil.copyfile(path,source)
        with source.open('rb') as stream:
            digest=hashlib.file_digest(stream,'sha256').hexdigest() if hasattr(hashlib,'file_digest') else _digest(stream)
        report=tmp/'probe.json'; images=tmp/'png'
        cmd=[cap['shell'],'-NoLogo','-NoProfile','-NonInteractive','-ExecutionPolicy','Bypass',
             '-File',str(HERE/'powerpoint_backend.ps1'),'-InputPath',str(source),'-ReportPath',str(report)]
        if export_dir:
            cmd+=['-ExportDir',str(images),'-Width',str(size[0]),'-Height',str(size[1])]
        try:
            result=subprocess.run(cmd,capture_output=True,encoding='utf-8',errors='replace',
                                  timeout=timeout,creationflags=getattr(subprocess,'CREATE_NO_WINDOW',0))
        except subprocess.TimeoutExpired:
            return dict(fail,reason='PowerPoint probe timed out; no user PowerPoint process was killed')
        if not report.exists():
            return dict(fail,reason=(result.stderr or result.stdout or 'COM backend produced no report')[-1000:])
        rep=json.loads(report.read_text(encoding='utf-8-sig'))
        rep['backend']='powershell-com'
        rep['sha256']=digest
        if result.returncode and rep.get('ok'):
            return dict(fail,reason='COM backend exited with code %s' % result.returncode)
        if export_dir and rep.get('ok'):
            files=sorted(images.glob('slide*.png'))
            if len(files)!=rep.get('pages'):
                return dict(fail,reason='PNG count does not match presentation pages')
            dest=Path(export_dir);dest.mkdir(parents=True,exist_ok=True)
            for f in files:
                shutil.copyfile(f,dest/f.name)
            rep['rendered_files']=[str((dest/f.name).resolve()) for f in files]
        return rep


def _digest(stream):
    h=hashlib.sha256()
    for chunk in iter(lambda:stream.read(1024*1024),b''):
        h.update(chunk)
    return h.hexdigest()


def export_media(path, out):
    """Extract embedded AV bytes with original extensions, without re-encoding."""
    dest=Path(out);dest.mkdir(parents=True,exist_ok=True)
    files=[]
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith('ppt/media/') and Path(n).suffix.lower() in ('.mp4','.mp3','.wav','.m4a','.wma','.wmv','.avi','.mov','.aac'):
                file=dest/Path(n).name
                with file.open('xb') as stream:
                    stream.write(z.read(n))
                files.append(str(file))
    return files


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('pptx')
    ap.add_argument('--info',action='store_true')
    ap.add_argument('--list-transitions',action='store_true')
    ap.add_argument('--export-png')
    ap.add_argument('--png-size',default='1600x900')
    ap.add_argument('--dump-timing')
    ap.add_argument('--export-media')
    ap.add_argument('--json',help='Write structured verification report')
    a=ap.parse_args()
    match=re.fullmatch(r'(\d+)[xX](\d+)',a.png_size)
    if not match or min(map(int,match.groups()))<=0:
        ap.error('--png-size must be positive WxH')
    if a.export_media:
        print(json.dumps({'embedded_media':export_media(a.pptx,a.export_media)},ensure_ascii=False))
        if not (a.info or a.list_transitions or a.export_png or a.dump_timing or a.json):
            return 0
    rep=probe(a.pptx,a.export_png,tuple(map(int,match.groups())))
    if a.json:
        Path(a.json).parent.mkdir(parents=True,exist_ok=True)
        Path(a.json).write_text(json.dumps(rep,ensure_ascii=False,indent=2),encoding='utf-8')
    if a.dump_timing and rep.get('ok'):
        dest=Path(a.dump_timing);dest.mkdir(parents=True,exist_ok=True)
        (dest/'timing.json').write_text(json.dumps(rep['slides'],ensure_ascii=False,indent=2),encoding='utf-8')
    print(json.dumps(rep,ensure_ascii=False,indent=2))
    return 0 if rep.get('ok') else 77 if rep.get('open_status') in ('NOT_RUN','BLOCKED') else 2


if __name__=='__main__':
    from runtime_support import configure_console
    configure_console()
    sys.exit(main())
