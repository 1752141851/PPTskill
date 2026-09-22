"""Check a visual/motion plan's completeness; never certify aesthetics or PPT playback."""
import argparse
import json
import math
from pathlib import Path


def audit(plan, base=None, ready=False):
    errors, warnings = [], []
    base = Path(base or '.').resolve()
    if not isinstance(plan, dict):
        return {'errors': ['Plan must be an object'], 'warnings': []}
    if not isinstance(plan.get('thesis'), str) or not plan['thesis'].strip():
        errors.append('Missing deck thesis')
    pages = plan.get('pages')
    if not isinstance(pages, list) or not pages:
        return {'errors': errors + ['pages must be a nonempty list'], 'warnings': []}
    seen_pages = set()
    for index, page in enumerate(pages, 1):
        prefix = 'Page %s: ' % index
        if not isinstance(page, dict):
            errors.append(prefix + 'must be an object'); continue
        pid = page.get('id')
        if not isinstance(pid, int) or isinstance(pid, bool) or pid < 1 or pid in seen_pages:
            errors.append(prefix + 'invalid or duplicate id')
        else:
            seen_pages.add(pid)
        for field in ['message', 'link_to_previous']:
            if not isinstance(page.get(field), str) or not page[field].strip():
                errors.append(prefix + 'missing ' + field)
        objects = page.get('objects', [])
        if not isinstance(objects, list) or not objects or any(not isinstance(x, str) or not x.strip() for x in objects):
            errors.append(prefix + 'objects must be nonempty names'); objects = []
        if len(set(objects)) != len(objects):
            errors.append(prefix + 'duplicate object name')
        known = set(objects); covered = set(); groups = set()
        for field in ['groups', 'assets', 'motion']:
            if not isinstance(page.get(field, []), list):
                errors.append(prefix + field + ' must be a list')
        for group in page.get('groups', []) if isinstance(page.get('groups', []), list) else []:
            if not isinstance(group, dict):
                errors.append(prefix + 'group must be an object'); continue
            gid = group.get('id')
            if not isinstance(gid, str) or not gid.strip() or gid in groups:
                errors.append(prefix + 'invalid or duplicate group id'); continue
            groups.add(gid)
            if not isinstance(group.get('purpose'), str) or not group['purpose'].strip():
                errors.append(prefix + 'group has no semantic purpose: ' + gid)
            members = group.get('objects')
            if not isinstance(members, list) or not members or any(not isinstance(x, str) for x in members):
                errors.append(prefix + 'invalid group members: ' + gid); continue
            if set(members) - known:
                errors.append(prefix + 'unknown group objects: ' + gid)
            if covered & set(members):
                errors.append(prefix + 'object assigned to multiple primary groups: ' + gid)
            covered.update(members)
        if known - covered:
            errors.append(prefix + 'ungrouped objects: ' + ', '.join(sorted(known - covered)))
        for asset in page.get('assets', []) if isinstance(page.get('assets', []), list) else []:
            if not isinstance(asset, dict):
                errors.append(prefix + 'asset must be an object'); continue
            if not isinstance(asset.get('object'), str) or asset['object'] not in known:
                errors.append(prefix + 'asset references unknown object')
            if asset.get('role') not in ('evidence', 'illustration', 'background', 'decoration'):
                errors.append(prefix + 'invalid asset role')
            if not isinstance(asset.get('source'), str) or not asset['source'].strip():
                errors.append(prefix + 'asset source missing')
            status = asset.get('status')
            if status not in ('planned', 'ready'):
                errors.append(prefix + 'asset status must be planned or ready')
            if status == 'planned':
                (errors if ready else warnings).append(prefix + 'asset not acquired')
            if status == 'ready':
                path = asset.get('path')
                if not isinstance(path, str) or not path.strip():
                    errors.append(prefix + 'ready asset path missing')
                else:
                    try:
                        with (base / path).open('rb') as stream:
                            if not stream.read(1):
                                errors.append(prefix + 'empty asset file')
                    except (OSError, ValueError):
                        errors.append(prefix + 'asset unreadable: ' + path)
        for motion in page.get('motion', []) if isinstance(page.get('motion', []), list) else []:
            if not isinstance(motion, dict):
                errors.append(prefix + 'motion must be an object'); continue
            if not isinstance(motion.get('group'), str) or motion['group'] not in groups:
                errors.append(prefix + 'motion references unknown group')
            if motion.get('trigger') not in ('click', 'auto', 'with_previous', 'after_previous'):
                errors.append(prefix + 'invalid motion trigger')
            for field in ['duration_ms', 'delay_ms']:
                value = motion.get(field)
                if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value) or value < 0:
                    errors.append(prefix + 'invalid ' + field)
            if not isinstance(motion.get('expected_end'), str) or not motion['expected_end'].strip():
                errors.append(prefix + 'motion expected_end missing')
    return {'errors': errors, 'warnings': warnings,
            'scope': 'plan completeness only; semantic truth, aesthetics and playback require human review'}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('plan'); parser.add_argument('--ready', action='store_true')
    args = parser.parse_args()
    path = Path(args.plan).resolve()
    try:
        result = audit(json.loads(path.read_text(encoding='utf-8-sig')), path.parent, args.ready)
    except (OSError, ValueError) as exc:
        result = {'errors': [str(exc)], 'warnings': []}
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 1 if result['errors'] else 0


if __name__ == '__main__':
    from runtime_support import configure_console
    configure_console()
    raise SystemExit(main())
