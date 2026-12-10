"""Read-only DOCX baseline and comparison. Stdlib only; does not edit Word files."""
import argparse
import hashlib
import json
import posixpath
import xml.etree.ElementTree as E
from zipfile import ZipFile

NS = {'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
      'a':'http://schemas.openxmlformats.org/drawingml/2006/main',
      'r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
      'v':'urn:schemas-microsoft-com:vml'}


def baseline(path):
    with ZipFile(path) as z:
        hashes = {n: hashlib.sha256(z.read(n)).hexdigest() for n in z.namelist()}
        root = E.fromstring(z.read('word/document.xml'))
        rels = {n.attrib['Id']: posixpath.normpath(posixpath.join('word', n.attrib['Target']))
                for n in E.fromstring(z.read('word/_rels/document.xml.rels'))}
        pictures = []
        for n in root.iter():
            rid = n.get('{%s}embed' % NS['r']) if n.tag == '{%s}blip' % NS['a'] else n.get('{%s}id' % NS['r']) if n.tag == '{%s}imagedata' % NS['v'] else None
            if rid:
                target = rels.get(rid, '')
                pictures.append(hashes.get(target, 'UNRESOLVED:' + rid))
        paragraphs = [''.join(t.text or '' for t in p.findall('.//w:t', NS)) for p in root.findall('.//w:p', NS)]
        fields = [n.text or '' for n in root.findall('.//w:instrText', NS)]
        fields += [n.get('{%s}instr' % NS['w'], '') for n in root.findall('.//w:fldSimple', NS)]
        bookmarks = [n.get('{%s}name' % NS['w']) for n in root.findall('.//w:bookmarkStart', NS)]
        return {'text_paragraphs': [p for p in paragraphs if p.strip()], 'image_sha256_order':pictures,
                'fields':fields, 'bookmarks':bookmarks, 'package_sha256':hashes}


def compare(before, after):
    keys = ('text_paragraphs', 'image_sha256_order', 'fields', 'bookmarks')
    changed = [k for k in keys if before[k] != after[k]]
    package = sorted(n for n in before['package_sha256'].keys() | after['package_sha256'].keys()
                     if before['package_sha256'].get(n) != after['package_sha256'].get(n))
    return {'semantic_equal':not changed, 'changed_categories':changed, 'changed_package_parts':package,
            'limit':'Not a complete protection proof: review all changed XML parts, scoped figure positions, appendix boundaries, floating anchors, rendered pages and user edits.'}


if __name__ == '__main__':
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('before'); p.add_argument('--after')
    args = p.parse_args()
    a = baseline(args.before)
    result = compare(a, baseline(args.after)) if args.after else a
    print(json.dumps(result, ensure_ascii=False, indent=2))
    if args.after and not result['semantic_equal']:
        raise SystemExit(2)
