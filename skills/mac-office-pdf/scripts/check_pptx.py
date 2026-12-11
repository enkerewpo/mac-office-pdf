#!/usr/bin/env python3
"""Reject a .pptx that PowerPoint would open with a "repair" dialog.

Checks the zip package itself, not python-pptx's view of it: duplicate part
names, unparsable XML, relationships pointing at missing parts, parts without
a content type, and duplicate shape ids on a slide. Exit 1 on any error.
"""
import posixpath, re, sys, zipfile
from collections import Counter
from lxml import etree

def check(path):
    errs, warns = [], []
    z = zipfile.ZipFile(path)
    names = [i.filename for i in z.infolist()]
    for n, c in Counter(names).items():
        if c > 1: errs.append(f'duplicate part {n} x{c}')
    present = set(names)
    try:
        ct = etree.fromstring(z.read('[Content_Types].xml'))
    except Exception as e:
        return [f'[Content_Types].xml unreadable: {e}'], warns
    ns = '{http://schemas.openxmlformats.org/package/2006/content-types}'
    defaults = {d.get('Extension').lower() for d in ct.iter(ns + 'Default')}
    overrides = {o.get('PartName').lstrip('/') for o in ct.iter(ns + 'Override')}
    for n in present:
        if n.endswith('/'): continue
        ext = n.rsplit('.', 1)[-1].lower()
        if n not in overrides and ext not in defaults and n != '[Content_Types].xml':
            errs.append(f'no content type for {n}')
    for o in overrides:
        if o not in present: errs.append(f'content type override for missing part {o}')
    for n in present:
        if n.endswith('.xml') or n.endswith('.rels'):
            try: etree.fromstring(z.read(n))
            except Exception as e: errs.append(f'bad XML {n}: {e}')
        if n.endswith('.rels'):
            base = posixpath.dirname(posixpath.dirname(n))
            for r in etree.fromstring(z.read(n)):
                if r.get('TargetMode') == 'External': continue
                t = r.get('Target')
                tgt = t.lstrip('/') if t.startswith('/') else posixpath.normpath(posixpath.join(base, t))
                if tgt not in present: errs.append(f'{n}: {r.get("Id")} -> missing {tgt}')
    for n in sorted(present):
        if re.match(r'ppt/slides/slide\d+\.xml$', n):
            ids = [e.get('id') for e in etree.fromstring(z.read(n)).iter('{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr')]
            d = [i for i, c in Counter(ids).items() if c > 1]
            if d: warns.append(f'{n}: duplicate shape ids {d}')
    return errs, warns

if __name__ == '__main__':
    bad = False
    for p in sys.argv[1:]:
        errs, warns = check(p)
        for w in warns: print(f'WARN {p}: {w}')
        for e in errs: print(f'ERROR {p}: {e}')
        bad |= bool(errs)
        if not errs: print(f'OK {p}')
    sys.exit(1 if bad else 0)
