"""Read-only package checks; these cannot certify clinical accuracy or anonymity."""
import argparse
import hashlib
import json
import re
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET

NS = {'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
      'dc':'http://purl.org/dc/elements/1.1/',
      'cp':'http://schemas.openxmlformats.org/package/2006/metadata/core-properties'}


def check(root, denied=()):
    errors, records = [], []
    required = ['SKILL.md', 'README.md', 'VERSION', 'CHANGELOG.md', 'LICENSE',
                'requirements.txt', 'assets/admission-record-outline.md',
                'references/admission-template-guide.md', 'references/department-modules.md',
                'references/national-guideline.md', 'references/word-format-standard.md',
                'examples/respiratory/input.md', 'examples/respiratory/casework.json',
                'examples/respiratory/output.md', 'examples/respiratory/output.docx',
                'examples/missing-data/input.md', 'examples/missing-data/output.md',
                'docs/PRIVACY.md', 'docs/RIGHTS.md', 'docs/VALIDATION.md']
    for name in required:
        if not (root / name).is_file():
            errors.append({'file':name,'problem':'required_file_missing'})
    skill = (root / 'SKILL.md').read_text(encoding='utf-8')
    if not skill.startswith('---\n') or 'name: medical-student-casework\n' not in skill:
        errors.append({'file':'SKILL.md','problem':'skill_identity'})
    if 'version: "' + (root / 'VERSION').read_text().strip() + '"' not in skill:
        errors.append({'file':'SKILL.md','problem':'version_mismatch'})
    scanners = [
        ('private_windows_path', re.compile(r'(?i)\b[a-z]:[\\/](?:users|documents and settings)[\\/]')),
        ('private_unix_path', re.compile(r'/(?:Users|home)/[A-Za-z0-9_.-]+/')),
        ('possible_mobile_number', re.compile(r'(?<!\d)1[3-9]\d{9}(?!\d)')),
        ('possible_identity_number', re.compile(r'(?<!\d)\d{17}[0-9Xx](?!\d)')),
        ('possible_secret', re.compile(r'(?:gh[pousr]_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{25,}|sk-[A-Za-z0-9]{24,})')),
    ]
    for path in sorted(root.rglob('*')):
        if not path.is_file() or any(s in {'.git','__pycache__'} for s in path.relative_to(root).parts):
            continue
        rel = path.relative_to(root).as_posix()
        records.append({'path':rel,'bytes':path.stat().st_size,'sha256':hashlib.sha256(path.read_bytes()).hexdigest()})
        if path.is_symlink():
            errors.append({'file':rel,'problem':'symlink_not_allowed'})
        if rel.startswith(('private-cases/', 'private-templates/')) or path.name in {'.env', 'hosts.yml'}:
            errors.append({'file':rel,'problem':'private_file'})
        payloads = []
        if path.suffix in {'.md','.json','.py','.txt'} or path.name in {'VERSION','.gitignore','.gitattributes'}:
            payloads.append(path.read_text(encoding='utf-8'))
        if path.suffix == '.md':
            value = payloads[0]
            for match in re.finditer(r'!?\[[^\]]*\]\(([^)]+)\)',value):
                target = match.group(1).strip('<>').split('#',1)[0]
                if not target or re.match(r'[a-z][a-z0-9+.-]*:',target,re.I):
                    continue
                if not (path.parent / target).exists():
                    errors.append({'file':rel,'problem':'broken_local_link','target':target})
        if path.suffix == '.docx':
            with ZipFile(path) as package:
                for member in package.namelist():
                    if member.endswith('.xml') or member.endswith('.rels'):
                        raw = package.read(member).decode('utf-8')
                        payloads.append(raw)
                        if member == 'docProps/core.xml':
                            metadata = ET.fromstring(raw)
                            for tag in ('dc:creator', 'cp:lastModifiedBy'):
                                node = metadata.find(tag, NS)
                                if node is not None and (node.text or '').strip():
                                    errors.append({'file':rel,'problem':'nonempty_author_metadata'})
                        if 'comments' in member or 'embeddings/' in member:
                            errors.append({'file':rel,'problem':'embedded_private_content'})
                        if member.endswith('.rels') and 'TargetMode="External"' in raw:
                            errors.append({'file':rel,'problem':'external_relationship'})
                        if member == 'word/document.xml':
                            node = ET.fromstring(raw)
                            if node.findall('.//w:ins',NS) or node.findall('.//w:del',NS):
                                errors.append({'file':rel,'problem':'tracked_changes'})
        if path.suffix == '.png':
            raw = path.read_bytes()
            position = 8
            while position + 12 <= len(raw):
                size = int.from_bytes(raw[position:position+4], 'big')
                chunk = raw[position+4:position+8]
                if chunk in {b'tEXt',b'zTXt',b'iTXt',b'eXIf'}:
                    errors.append({'file':rel,'problem':'png_metadata_review_required'})
                position += size + 12
        for payload in payloads:
            for label, pattern in scanners:
                if pattern.search(payload):
                    errors.append({'file':rel,'problem':label})
            for term in denied:
                if term and term in payload:
                    errors.append({'file':rel,'problem':'private_denylist_match'})

    source_path = root / 'examples/respiratory/casework.json'
    word_path = root / 'examples/respiratory/output.docx'
    if source_path.exists() and word_path.exists():
        data = json.loads(source_path.read_text(encoding='utf-8'))
        expected = []
        for part in data['documents']:
            expected.append(part['title'])
            for b in part['blocks']:
                if b['type'] == 'signature':
                    expected.append('书写者：__________    带教审核：__________')
                else:
                    prefix = f"{b['number']}、\t" if b['type'] == 'item' else ''
                    expected.append(prefix + b.get('label','') + b['text'])
        with ZipFile(word_path) as package:
            node = ET.fromstring(package.read('word/document.xml'))
            actual = []
            for p in node.findall('.//w:body/w:p',NS):
                chunks = []
                for run in p.findall('w:r',NS):
                    for child in run.iter():
                        if child.tag == '{' + NS['w'] + '}t': chunks.append(child.text or '')
                        if child.tag == '{' + NS['w'] + '}tab': chunks.append('\t')
                actual.append(''.join(chunks))
            if actual != expected:
                errors.append({'file':'examples/respiratory/output.docx','problem':'json_word_text_mismatch'})
            sect = node.find('.//w:sectPr',NS)
            size, margins = sect.find('w:pgSz',NS), sect.find('w:pgMar',NS)
            if abs(int(size.get('{' + NS['w'] + '}w')) - 11906) > 1 or abs(int(size.get('{' + NS['w'] + '}h')) - 16838) > 1:
                errors.append({'file':'examples/respiratory/output.docx','problem':'page_not_a4'})
            for side in ('top','bottom','left','right'):
                if abs(int(margins.get('{' + NS['w'] + '}' + side)) - 1417) > 1:
                    errors.append({'file':'examples/respiratory/output.docx','problem':'margin_not_2_5cm'})
        for part in data['documents'][:2]:
            found = [b['text'] for b in part['blocks'] if b.get('text') == '社区获得性肺炎（右下肺）。']
            if len(found) != 1:
                errors.append({'file':source_path.relative_to(root).as_posix(),'problem':'example_diagnosis_consistency'})
    return {'status':'passed' if not errors else 'failed', 'file_count':len(records),
            'errors':errors, 'files':records,
            'limits':'Static checks and document consistency only; no clinical certification or independent model test.'}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--root',type=Path,default=Path(__file__).resolve().parents[1])
    parser.add_argument('--denylist-file',type=Path,help='Private JSON array outside the public package')
    parser.add_argument('--report',type=Path,help='Optional report outside the public package')
    args = parser.parse_args()
    root = args.root.resolve()
    if args.report and args.report.resolve().is_relative_to(root):
        parser.error('Write verification reports outside the inspected package')
    denied = json.loads(args.denylist_file.read_text(encoding='utf-8')) if args.denylist_file else []
    result = check(root,denied)
    if args.report:
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(result, ensure_ascii=False, indent=2)+'\n',encoding='utf-8')
    print(json.dumps({k:v for k,v in result.items() if k != 'files'},ensure_ascii=False))
    raise SystemExit(0 if result['status'] == 'passed' else 1)


if __name__ == '__main__':
    main()
