# -*- coding: utf-8 -*-
"""
safe_write.py — 事务式安全写入（REWORK 的地基）

最高优先级规则
    **绝对禁止直接覆盖用户原始 PPT。原文件始终 READ ONLY。**

流程
    Original (只读)
        ↓  复制出工作副本
    暂存区 _staging/
        ↓  修改（用 pptx_effects.py）
        ↓  ZIP 完整性检查
        ↓  所有 XML/rels 可 parse
        ↓  Pptx.verify()
        ↓  deck_audit()
        ↓  pptx_diff 对比上一版本（预期外改动告警）
      通过 → 提升为 V{n:03d}_{label}.pptx，写 manifest
      失败 → 丢弃暂存，上一版本原封不动

版本链示例
    V000_original.pptx  V001_cleanup.pptx  V002_design.pptx
    V003_animation.pptx  V004_qa.pptx  FINAL.pptx

任何失败都可以 rollback 回上一版本。

用法（库）
    from safe_write import SafeWrite
    sw = SafeWrite('work/proj', original='user_deck.pptx')
    d = sw.stage()                    # 从当前版本载入，准备改
    d.set_text(3, '标题', '新标题')
    rep = sw.commit(d, 'cleanup', expect_slides=3)
    print(rep['ok'], rep['verdict'])

用法（命令行）
    python safe_write.py --validate deck.pptx
    python safe_write.py --init user_deck.pptx --workdir work/proj
    python safe_write.py --workdir work/proj --chain
    python safe_write.py --workdir work/proj --rollback 1
"""
import os
import re
import sys
import json
import shutil
import zipfile
import hashlib
import argparse
import tempfile
import copy
from contextlib import contextmanager
from opc import zip_slide_map
from xml.dom.minidom import parseString

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import pptx_diff  # noqa: E402

MANIFEST = 'versions.json'


# ----------------------------------------------------------------- 基础校验
def check_zip(path):
    """ZIP 完整性 + 所有 XML/rels 良构性。返回问题列表。"""
    issues = []
    try:
        with zipfile.ZipFile(path) as z:
            bad = z.testzip()
            if bad:
                issues.append('ZIP 内损坏成员: %s' % bad)
            for n in z.namelist():
                if not (n.endswith('.xml') or n.endswith('.rels')):
                    continue
                try:
                    parseString(z.read(n))
                except Exception as e:
                    issues.append('XML 不良构 %s: %s' % (n, str(e)[:100]))
    except zipfile.BadZipFile as e:
        issues.append('不是合法 ZIP: %s' % e)
    except FileNotFoundError:
        issues.append('文件不存在: %s' % path)
    return issues


def check_structure(path):
    """Pptx.verify() 的结构自检。返回问题列表。"""
    try:
        from pptx_effects import Pptx
        return Pptx(path).verify()
    except Exception as e:
        return ['verify() 执行失败: %s' % str(e)[:120]]


def check_audit(path):
    """deck_audit 交付审计。返回 (issues, findings)。"""
    try:
        import deck_audit
        rep = deck_audit.audit(path, verbose=False)
        f = rep.get('findings', {})
        issues = []
        if f.get('annotations'):
            hi = [a for a in f['annotations'] if a.get('conf') == 'high']
            if hi:
                issues.append('正文混入疑似客户批注 %d 处（高置信）' % len(hi))
        if f.get('empty_pages'):
            issues.append('存在空白页: %s' % f['empty_pages'][:10])
        if f.get('multi_click_pages'):
            issues.append('页内多个 clickEffect（会要点两次）: %s'
                          % [c['page'] for c in f['multi_click_pages']][:10])
        if f.get('orphan_media', {}).get('count'):
            issues.append('孤儿媒体 %d 个 / %.1f MB'
                          % (f['orphan_media']['count'], f['orphan_media']['mb']))
        return issues, f
    except Exception as e:
        return ['deck_audit 执行失败: %s' % str(e)[:120]], {}


def validate(path, diff_against=None, expect_slides=None, expect_changed=None,
             allow_master=False, allow_theme=False, allow_media=False, run_audit=True):
    """完整校验管线。返回 dict(ok, verdict, errors, warnings, diff, audit)。

    两个容易混淆的参数，这里刻意分开：
        expect_slides  : int，期望的**总页数**（少一页就是事故）
        expect_changed : 可迭代，期望**改动的页号**（交给结构 diff 判断
                         "有没有动到不该动的页"）
    早期版本把两者混用（把页数当页号集合传给 diff），会在调用处直接抛
    TypeError——所以现在参数名分开、含义写死在文档里。
    """
    errors, warnings = [], []
    errors += check_zip(path)
    if not errors:
        errors += check_structure(path)

    # 页数期望：直接数一遍，比 diff 更早、更明确地报出来
    if expect_slides is not None and not errors:
        try:
            got = page_count(path)
            if got != int(expect_slides):
                errors.append('页数不符：期望 %d 页，实际 %d 页'
                              % (int(expect_slides), got))
        except Exception as e:
            errors.append('无法统计页数: %s' % str(e)[:120])

    audit_issues, findings = ([], {})
    if run_audit and not errors:
        audit_issues, findings = check_audit(path)
        warnings += audit_issues
    diff_rep = None
    if diff_against and os.path.exists(diff_against) and not errors:
        diff_rep = pptx_diff.analyze(diff_against, path, expect_changed,
                                     allow_master=allow_master,
                                     allow_theme=allow_theme,
                                     allow_media=allow_media)
        errors += diff_rep['alert']
        warnings += diff_rep['warning']
    ok = not errors
    return dict(ok=ok, verdict=('PASS' if ok and not warnings else
                                ('REVIEW' if ok else 'FAIL')),
                errors=errors, warnings=warnings, diff=diff_rep, audit=findings)


def page_count(path):
    with zipfile.ZipFile(path) as z:
        return len(zip_slide_map(z))


def _parse_pages(spec):
    """'3,7-9' → {3,7,8,9}；空 → None。"""
    if not spec:
        return None
    out = set()
    for part in re.split(r'[,\s]+', str(spec).strip()):
        m = re.match(r'^(\d+)\s*-\s*(\d+)$', part)
        if m:
            out.update(range(int(m.group(1)), int(m.group(2)) + 1))
        elif part.isdigit():
            out.add(int(part))
    return out or None


def is_readonly(path):
    """跨平台的"文件是否只读"判定。

    Windows 下 os.access(W_OK) 不可靠（它看 ACL 而不是只读属性），
    必须读 FILE_ATTRIBUTE_READONLY 位；POSIX 下用 W_OK 即可。
    """
    if os.name == 'nt':
        try:
            import stat as _stat
            return bool(os.stat(path).st_file_attributes
                        & _stat.FILE_ATTRIBUTE_READONLY)
        except Exception:
            return not os.access(path, os.W_OK)
    return not os.access(path, os.W_OK)


def sha1(path):
    h = hashlib.sha1()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(1 << 20), b''):
            h.update(chunk)
    return h.hexdigest()


# ------------------------------------------------------------------- 主类
def same_path(a, b):
    try:
        if os.path.samefile(a, b):
            return True
    except (OSError, ValueError):
        pass
    return os.path.normcase(os.path.realpath(a)) == os.path.normcase(os.path.realpath(b))


def atomic_json(path, data):
    fd, tmp = tempfile.mkstemp(prefix='.manifest-', dir=os.path.dirname(path))
    try:
        with os.fdopen(fd, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=1)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


class SafeWrite:
    """Append-only history; rollback changes a pointer, never version files.

    One writer per workdir. A journal recovers promotion interrupted before
    manifest replacement. Use stage()/commit(); this is not a global filesystem ACL.
    """
    def __init__(self, workdir, original=None):
        self.snapshot_readonly = None
        self.workdir = os.path.realpath(os.path.abspath(workdir))
        self.staging = os.path.join(self.workdir, '_staging')
        os.makedirs(self.staging, exist_ok=True)
        self.mpath = os.path.join(self.workdir, MANIFEST)
        self.journal = os.path.join(self.workdir, '_pending.json')
        with self._lock():
            self._recover()
            self.man = self._load()
            registered = self.man.get('original')
            if original and registered and not same_path(original, registered):
                raise ValueError('工作目录已登记另一份原稿，请使用新的工作目录')
            self.original = registered or (os.path.abspath(original) if original else None)
            if original and not registered:
                self._register_original()
            elif registered:
                self.snapshot_readonly = is_readonly(self.man['versions'][0]['file'])

    @contextmanager
    def _lock(self):
        f = open(os.path.join(self.workdir, '.writer.lock'), 'a+b')
        locked = False
        try:
            if os.path.getsize(f.name) == 0:
                f.write(b'0'); f.flush()
            f.seek(0)
            if os.name == 'nt':
                import msvcrt
                msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(f.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            locked = True
            yield
        finally:
            if locked:
                f.seek(0)
                if os.name == 'nt':
                    import msvcrt
                    msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1)
                else:
                    import fcntl
                    fcntl.flock(f.fileno(), fcntl.LOCK_UN)
            f.close()

    def _load(self):
        if os.path.exists(self.mpath):
            with open(self.mpath, encoding='utf-8') as f:
                man = json.load(f)
            if man.get('schema_version', 1) < 2:
                vs = man.get('versions', [])
                for i, v in enumerate(vs):
                    v.setdefault('parent', vs[i-1]['n'] if i else None)
                man['current'] = vs[-1]['n'] if vs else None
                man['schema_version'] = 2
            return man
        return dict(schema_version=2, original=None, original_sha1=None, versions=[], current=None)

    def _save(self):
        atomic_json(self.mpath, self.man)

    def _recover(self):
        if not os.path.exists(self.journal):
            return
        with open(self.journal, encoding='utf-8') as f:
            pending = json.load(f)
        target = os.path.realpath(pending['file'])
        if os.path.dirname(target) != self.workdir:
            raise ValueError('事务日志目标不在工作目录')
        if os.path.exists(target):
            if sha1(target) != pending['sha1']:
                raise ValueError('中断事务文件校验失败，保留现场: '+target)
            atomic_json(self.mpath, pending['manifest'])
        os.remove(self.journal)

    @staticmethod
    def _publish(tmp, final):
        # Atomic hard-link publication on the same volume, refusing existing names.
        # Unsupported filesystems fail safely instead of falling back to overwrite.
        os.link(tmp, final)
        os.remove(tmp)

    def _register_original(self):
        if not os.path.isfile(self.original):
            raise FileNotFoundError(self.original)
        snap = os.path.join(self.workdir, 'V000_original.pptx')
        if os.path.exists(snap):
            raise FileExistsError('已有未登记快照，不能覆盖: '+snap)
        with open(self.original, 'rb') as source, open(snap, 'xb') as dest:
            shutil.copyfileobj(source, dest)
        os.chmod(snap, 0o444)
        self.snapshot_readonly = is_readonly(snap)
        digest = sha1(snap)
        if digest != sha1(self.original):
            raise ValueError('备份期间原稿发生变化，请重新登记到新的目录')
        self.man.update(original=self.original, original_sha1=digest,
                        versions=[dict(n=0, parent=None, label='original', file=snap,
                                       sha1=digest, note='只读快照，不可修改')], current=0)
        self._save()

    def guard(self, path):
        if not path:
            return
        if self.original and same_path(path, self.original):
            raise PermissionError('拒绝写入原始文件（READ ONLY）: '+str(path))
        for v in self.man.get('versions', []):
            if same_path(path, v['file']):
                raise PermissionError('拒绝覆盖既有版本文件: '+str(path))
        real = os.path.realpath(path)
        if os.path.exists(real) and os.path.dirname(real) == self.workdir and re.match(r'V\d+_', os.path.basename(real), re.I):
            raise PermissionError('拒绝覆盖历史或未登记版本: '+str(path))

    def chain(self):
        return copy.deepcopy(self.man.get('versions', []))

    def current(self):
        for v in self.man.get('versions', []):
            if v['n'] == self.man.get('current'):
                return v['file']
        return self.original

    def current_pptx(self):
        from pptx_effects import Pptx
        d = Pptx(self.current())
        d._write_guard = self.guard
        d._safe_base = self.man.get('current')
        return d

    def stage(self):
        return self.current_pptx()

    def _next_n(self):
        nums = [v['n'] for v in self.man.get('versions', [])]
        nums += [int(m.group(1)) for n in os.listdir(self.workdir)
                 for m in [re.match(r'V(\d+)_', n, re.I)] if m]
        return max(nums or [-1]) + 1

    def commit(self, deck_or_path, label, expect_slides=None, expect_changed=None,
               allow_master=False, allow_theme=False, allow_media=False,
               run_audit=True, note=''):
        with self._lock():
            self._recover()
            old_current = self.man.get('current')
            self.man = self._load()
            base = getattr(deck_or_path, '_safe_base', old_current)
            if base != self.man.get('current'):
                return dict(ok=False, verdict='FAIL', file=None, errors=['当前版本已变化，请重新 stage'], warnings=[], stage='base')
            if not self.assert_original_untouched():
                return dict(ok=False, verdict='FAIL', file=None, errors=[self.describe_original()], warnings=[], stage='original')
            n = self._next_n()
            label = re.sub(r'[^\w\-]+', '_', str(label))[:40] or 'step'
            fd, tmp = tempfile.mkstemp(suffix='.pptx', dir=self.staging)
            os.close(fd)
            prev = self.current()
            try:
                if hasattr(deck_or_path, 'save'):
                    deck_or_path.save(tmp)
                else:
                    shutil.copyfile(deck_or_path, tmp)
                rep = validate(tmp, diff_against=prev, expect_slides=expect_slides,
                               expect_changed=expect_changed, allow_master=allow_master,
                               allow_theme=allow_theme, allow_media=allow_media, run_audit=run_audit)
                rep.update(stage='validate', file=None)
                if not rep['ok']:
                    rep['rolled_back_to'] = prev
                    return rep
                final = os.path.join(self.workdir, 'V%03d_%s.pptx' % (n,label))
                self.guard(final)
                if os.path.exists(final):
                    raise FileExistsError(final)
                newman = copy.deepcopy(self.man)
                digest = sha1(tmp)
                newman['versions'].append(dict(n=n, parent=self.man.get('current'), label=label,
                    file=final, sha1=digest, note=note, slides=page_count(tmp), verdict=rep['verdict']))
                newman['current'] = n
                atomic_json(self.journal, dict(file=final, sha1=digest, manifest=newman))
                self._publish(tmp, final)
                atomic_json(self.mpath, newman)
                self.man = newman
                os.remove(self.journal)
                rep['file'] = final
                return rep
            except Exception as e:
                return dict(ok=False, verdict='FAIL', file=None, errors=[str(e)], warnings=[], stage='transaction')
            finally:
                if os.path.exists(tmp):
                    os.remove(tmp)

    def finalize(self, deck_or_path, name='FINAL'):
        with self._lock():
            self._recover()
            self.man = self._load()
            self.original = self.man.get('original')
            if not self.assert_original_untouched():
                return dict(ok=False, verdict='FAIL', file=None, errors=[self.describe_original()], warnings=[])
            out = os.path.join(self.workdir, '%s.pptx' % (re.sub(r'[^\w\-]+', '_', name) or 'FINAL'))
            self.guard(out)
            if os.path.exists(out):
                raise FileExistsError('终版已存在，请使用新名称: '+out)
            fd, tmp = tempfile.mkstemp(suffix='.pptx', dir=self.staging)
            os.close(fd)
            try:
                if hasattr(deck_or_path, 'save'):
                    deck_or_path.save(tmp)
                else:
                    shutil.copyfile(deck_or_path, tmp)
                rep = validate(tmp)
                rep['file'] = None
                if rep['ok']:
                    self._publish(tmp, out)
                    rep['file'] = out
                return rep
            finally:
                if os.path.exists(tmp):
                    os.remove(tmp)

    def rollback(self, steps=1):
        if not isinstance(steps, int) or steps < 0:
            raise ValueError('steps 必须为非负整数')
        with self._lock():
            self._recover()
            self.man = self._load()
            bynum = {v['n']:v for v in self.man.get('versions', [])}
            current = self.man.get('current')
            for _ in range(steps):
                parent = bynum.get(current, {}).get('parent')
                if parent is None:
                    break
                current = parent
            self.man['current'] = current
            self._save()
            return self.current()

    def original_status(self):
        """详细状态：返回 (是否未被改动, 说明文本)。"""
        if not self.man.get('original_sha1'):
            return True, '未登记原文件'
        cur = sha1(self.original)
        if cur != self.man['original_sha1']:
            return False, '原文件已被改动！期望 %s，实际 %s' % (
                self.man['original_sha1'][:12], cur[:12])
        return True, '原文件未被改动'

    def assert_original_untouched(self):
        """确认原文件自登记以来没被改动过。

        ⚠️ 返回**布尔**而不是 (bool, str) 元组。原实现返回元组，
        而任何非空元组在 `if` 里都为真——调用方写
        `if sw.assert_original_untouched():` 会永远认为"没问题"，
        等于把这道保险做成了摆设。要拿说明文字请用 describe_original()。
        """
        return self.original_status()[0]

    def describe_original(self):
        return self.original_status()[1]


# ---------------------------------------------------------------- 命令行
def main():
    ap = argparse.ArgumentParser(description='事务式安全写入 / 交付校验')
    ap.add_argument('--workdir', default=None)
    ap.add_argument('--init', default=None, help='登记原文件（只读）')
    ap.add_argument('--validate', default=None, help='校验任意 pptx')
    ap.add_argument('--diff-against', default=None)
    ap.add_argument('--expect-slides', type=int, default=None,
                    help='期望的**总页数**（整数）。例：--expect-slides 24')
    ap.add_argument('--expect-changed', default=None,
                    help='期望改动的**页号**，逗号分隔或区间。例：--expect-changed 3,7-9')
    ap.add_argument('--allow-master', action='store_true')
    ap.add_argument('--allow-theme', action='store_true')
    ap.add_argument('--allow-media', action='store_true')
    ap.add_argument('--chain', action='store_true')
    ap.add_argument('--rollback', type=int, default=None)
    ap.add_argument('--json', default=None)
    a = ap.parse_args()

    if a.validate:
        # 注意：--expect-slides 是**总页数**，--expect-changed 是**页号集合**。
        # 早期 CLI 把页号集合塞进了 expect-slides，于是 int(list) 抛异常、
        # 被兜底 except 吞成"无法统计页数"这种看不懂的报错。两者已彻底分开。
        rep = validate(a.validate,
                       diff_against=a.diff_against,
                       expect_slides=a.expect_slides,
                       expect_changed=_parse_pages(a.expect_changed),
                       allow_master=a.allow_master,
                       allow_theme=a.allow_theme,
                       allow_media=a.allow_media)
        print('校验: %s' % a.validate)
        print('结论: %s' % rep['verdict'])
        for e in rep['errors']:
            print('  [FAIL] %s' % e)
        for w in rep['warnings']:
            print('  [WARN] %s' % w)
        if rep['diff']:
            print()
            print(pptx_diff.format_report(rep['diff']))
        if a.json:
            with open(a.json, 'w', encoding='utf-8') as f:
                json.dump(rep, f, ensure_ascii=False, indent=1, default=str)
            print('\nJSON: %s' % a.json)
        return 0 if rep['ok'] else 2

    if not a.workdir:
        print(__doc__)
        return 0

    sw = SafeWrite(a.workdir, original=a.init)
    if a.init:
        print('已登记原文件（只读）: %s' % sw.original)
        print('快照: %s' % sw.chain()[0]['file'])
    if a.rollback is not None:
        p = sw.rollback(a.rollback)
        print('已回退到: %s' % p)
    if a.chain or (not a.init and a.rollback is None):
        print('版本链:')
        for v in sw.chain():
            print('  V%03d %-14s %s' % (v['n'], v['label'], os.path.basename(v['file'])))
        ok, msg = sw.original_status()
        print('原文件状态: %s' % ('OK — ' + msg if ok else '!! ' + msg))
    return 0


if __name__ == '__main__':
    from runtime_support import configure_console
    configure_console()
    sys.exit(main())
