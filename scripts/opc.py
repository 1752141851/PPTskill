"""Namespace-aware package relationships, presentation order and part migration.

Public editing APIs use slide part indices; reports use one-based display pages.
No network requests are made for external relationships.
"""
import posixpath
import re
from urllib.parse import unquote, urlsplit
from xml.etree import ElementTree as ET

REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
DOCREL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
CT = 'http://schemas.openxmlformats.org/package/2006/content-types'


def rels_path(part):
    return posixpath.join(posixpath.dirname(part), '_rels', posixpath.basename(part)+'.rels') if part else '_rels/.rels'


def owner_part(path):
    if path == '_rels/.rels':
        return ''
    directory, filename = posixpath.split(path)
    if posixpath.basename(directory) != '_rels' or not filename.endswith('.rels'):
        raise ValueError('非法关系部件路径: '+path)
    return posixpath.join(posixpath.dirname(directory), filename[:-5])


def target_part(owner, target):
    uri = urlsplit(target)
    if uri.scheme or uri.netloc or uri.query:
        raise ValueError('内部关系不是包内路径: '+target)
    path = unquote(uri.path)
    if not path or '\\' in path or '\x00' in path:
        raise ValueError('非法内部关系 Target: '+target)
    out = posixpath.normpath(path.lstrip('/') if path.startswith('/') else posixpath.join(posixpath.dirname(owner), path))
    if out in ('.', '..') or out.startswith('../'):
        raise ValueError('内部关系越出包根: '+target)
    return out


def relationships(parts, owner):
    raw = parts.get(rels_path(owner))
    if not raw:
        return []
    root = ET.fromstring(raw)
    if root.tag != '{%s}Relationships' % REL:
        raise ValueError('关系根节点/命名空间错误: '+rels_path(owner))
    return [dict(e.attrib) for e in root.findall('{%s}Relationship' % REL)]


def write_relationships(parts, owner, rows):
    root = ET.Element('Relationships', xmlns=REL)
    for r in rows:
        attrs = {k:r[k] for k in ('Id','Type','Target','TargetMode') if k in r}
        ET.SubElement(root, 'Relationship', attrs)
    parts[rels_path(owner)] = ET.tostring(root, encoding='utf-8', xml_declaration=True)


def next_rid(rows):
    used = {r.get('Id') for r in rows}
    i=1
    while 'rId%d' % i in used:
        i+=1
    return 'rId%d' % i


def slide_map(parts):
    root = ET.fromstring(parts['ppt/presentation.xml'])
    rows = {r['Id']:r for r in relationships(parts, 'ppt/presentation.xml')}
    out=[]
    for page, elem in enumerate(root.findall('./{%s}sldIdLst/{%s}sldId' % (P,P)),1):
        rid=elem.get('{%s}id' % DOCREL)
        rel=rows.get(rid)
        if not rel or rel.get('TargetMode') == 'External' or not rel.get('Type','').endswith('/slide'):
            raise ValueError('第%d页缺少有效 slide 关系: %s' % (page,rid))
        part=target_part('ppt/presentation.xml',rel['Target'])
        if part not in parts:
            raise ValueError('第%d页 slide 目标不存在: %s' % (page,part))
        m=re.fullmatch(r'ppt/slides/slide(\d+)\.xml',part)
        out.append(dict(page=page,part=part,part_index=int(m.group(1)) if m else None,rid=rid,slide_id=elem.get('id')))
    return out


def zip_slide_map(z):
    parts=dict.fromkeys(z.namelist(),b'')
    for n in ('ppt/presentation.xml','ppt/_rels/presentation.xml.rels'):
        parts[n]=z.read(n)
    return slide_map(parts)


def validate_relationships(parts):
    issues=[]
    for path, data in parts.items():
        if not path.endswith('.rels'):
            continue
        try:
            owner=owner_part(path)
            if owner and owner not in parts:
                issues.append('关系所属 part 不存在: '+owner)
            rows=relationships(parts,owner)
            ids=set()
            for r in rows:
                rid=r.get('Id')
                if not rid or rid in ids:
                    issues.append('关系 Id 缺失或重复: %s %s' % (path,rid))
                ids.add(rid)
                if not r.get('Type') or not r.get('Target'):
                    issues.append('关系缺少 Type/Target: %s %s' % (path,rid));continue
                if r.get('TargetMode') == 'External':
                    continue
                target=target_part(owner,r['Target'])
                if target not in parts or target.endswith('/'):
                    issues.append('关系目标不存在: %s %s -> %s' % (path,rid,target))
        except (ValueError,ET.ParseError) as e:
            issues.append('关系校验失败 %s: %s' % (path,e))
    for path,data in parts.items():
        if not path.endswith('.xml') or path=='[Content_Types].xml':
            continue
        try:
            root=ET.fromstring(data)
            ids={r.get('Id') for r in relationships(parts,path)}
            for elem in root.iter():
                for key,val in elem.attrib.items():
                    if key.startswith('{'+DOCREL+'}') and key.rsplit('}',1)[-1] in ('id','embed','link') and val not in ids:
                        issues.append('XML 引用未声明的关系: %s %s' % (path,val))
        except (ValueError,ET.ParseError):
            pass  # XML/relationship errors are reported by the main validator.
    try:
        pages=slide_map(parts)
        for key in ('rid','part','slide_id'):
            values=[p[key] for p in pages]
            if len(values)!=len(set(values)):
                issues.append('presentation 页面声明重复: '+key)
        declared={p['part'] for p in pages}
        undeclared={n for n in parts if re.fullmatch(r'ppt/slides/slide\d+\.xml',n)}-declared
        if undeclared:
            issues.append('slide 未登记到 presentation: '+', '.join(sorted(undeclared)))
    except (KeyError,ValueError,ET.ParseError) as e:
        issues.append('presentation 页面关系错误: '+str(e))
    return list(dict.fromkeys(issues))


def copy_content_type(source,dest,old,new):
    root=ET.fromstring(source['[Content_Types].xml'])
    kind=next((e.get('ContentType') for e in root if e.tag.endswith('Override') and e.get('PartName')=='/'+old),None)
    if not kind:
        ext=old.rsplit('.',1)[-1]
        kind=next((e.get('ContentType') for e in root if e.tag.endswith('Default') and e.get('Extension')==ext),None)
    if not kind:
        raise ValueError('源 part 缺少 Content Type: '+old)
    target=ET.fromstring(dest['[Content_Types].xml'])
    if any(e.get('PartName')=='/'+new for e in target):
        return
    # Keep the unprefixed spelling expected by older helpers, without serializing slide XML.
    text=dest['[Content_Types].xml'].decode('utf-8')
    entry=ET.tostring(ET.Element('Override',PartName='/'+new,ContentType=kind),encoding='unicode')
    dest['[Content_Types].xml']=text.replace('</Types>',entry+'</Types>').encode('utf-8')


def unique_part(parts,preferred):
    stem,ext=posixpath.splitext(preferred)
    i=1; candidate=preferred
    while candidate in parts:
        candidate='%s_copy%d%s' % (stem,i,ext);i+=1
    return candidate


def copy_part_graph(source,dest,part,mapping=None):
    """Copy dependencies recursively, preserving relationship types and external URLs.

    Reuse identical leaf bytes only. XML with relationships is never reused solely
    because its own bytes match: its dependencies may be different.
    """
    mapping={} if mapping is None else mapping
    if part in mapping:
        return mapping[part]
    if part not in source:
        raise ValueError('源关系目标不存在: '+part)
    leaf=rels_path(part) not in source
    if leaf and part in dest and dest[part]==source[part]:
        mapping[part]=part;return part
    new=unique_part(dest,part)
    mapping[part]=new
    dest[new]=source[part]
    copy_content_type(source,dest,part,new)
    rows=relationships(source,part)
    for r in rows:
        if r.get('TargetMode')=='External':
            continue
        old_target=target_part(part,r['Target'])
        new_target=copy_part_graph(source,dest,old_target,mapping)
        fragment=urlsplit(r['Target']).fragment
        r['Target']=posixpath.relpath(new_target,posixpath.dirname(new)) + ('#'+fragment if fragment else '')
    if rows:
        write_relationships(dest,new,rows)
    return new
