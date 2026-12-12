#!/usr/bin/env python3
"""Validate text anchors, with optional independent checks against filtered sources."""
import argparse
from collections import Counter
import gzip
import hashlib
import json
from pathlib import Path
import re
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
ARCHIVE = 'references/SKILL-v0.2.md'
GOLD = 'references/golden-2026-nsfc-finals.md'
CASEBOOK = 'references/casebook.md'
DOCS = {ARCHIVE, GOLD, CASEBOOK, 'SKILL.md', 'README.md', 'CHANGELOG.md',
        'references/sources/corpus-index.md', 'references/voice.md'}
MIN_CLAIMS = 502
LEDGER = 'references/fact_claims.jsonl'
CITE = re.compile(r'\[P\d{2}(?:/|\])')
SOURCE = re.compile(r'P\d{2}(?:/F\d{2}/S\d+/(?:file|document|slide|median|(?:comment|para|media)?\d+))?')
# File names may vary. Only the exact original bytes qualify for the numeric test.
ORIGINALS = {
    'roadmap': '7b46873947161b1902c0076c816f2e464b9fa5832bad8428001044643ed549c7',
    'chapter': '7676a5068f64cbdf4ef86c5c541612721c573d2fc422bab8a8284ffee1cadbfc',
    'roadmap_proof': '7130d4213834b740d2ba51801cef01fd2e3a367c5dcfae98bec76758700d97e5',
    'chapter_proof': 'bc46ebbb2115e05d9da8a801f31859c13b40c2562c5a99a86f73825c2aad28fc',
}


def read_ledger(root):
    return [json.loads(s) for s in (root / LEDGER).read_text(encoding='utf8').splitlines()]


def required(doc, lines):
    """Tagged prose is always indexed. Also require untagged tables in the new source."""
    case = False
    for n, line in enumerate(lines, 1):
        if doc == CASEBOOK and line.startswith('## C25 '):
            case = True
        if (CITE.search(line) or (case and line.startswith('- **')) or
                (doc == GOLD and line and not line.startswith(('#', '---', '|---', '| 幻灯片', '| 改动类别', '>')))):
            yield n


def check(records, documents, known=None):
    errors, counts = [], Counter()
    seen, registered = set(), set()
    for number, item in enumerate(records, 1):
        if not isinstance(item, dict):
            errors.append(f'row {number}: expected an object')
            continue
        token, name, n = (item.get(field) for field in ('id', 'file', 'line'))
        fact_ids = item.get('fact_ids')
        if not isinstance(token, str) or not re.fullmatch(r'FC-\d{4,}', token) or token in seen:
            errors.append(f'row {number}: invalid or duplicate id {token}')
            continue
        seen.add(token)
        if not isinstance(name, str) or name not in documents or type(n) is not int or not 1 <= n <= len(documents[name]):
            errors.append(f'{token}: invalid anchor {name}:{n}')
            continue
        if (name, n) in registered:
            errors.append(f'{token}: duplicate anchor {name}:{n}')
        registered.add((name, n))
        counts[name] += 1
        if not item.get('claim') or documents[name][n-1].strip() != item['claim']:
            errors.append(f'{token}: text mismatch at {name}:{n}')
        if not item.get('type') or not isinstance(fact_ids, list) or not fact_ids:
            errors.append(f'{token}: missing type or fact_ids')
            continue
        for source in fact_ids:
            if not isinstance(source, str) or not SOURCE.fullmatch(source):
                errors.append(f'{token}: invalid fact ID {source}')
            elif known is not None and source not in known and source != 'P31':
                errors.append(f'{token}: absent from filtered facts {source}')
    for doc in sorted(DOCS):
        for n in required(doc, documents[doc]):
            if (doc, n) not in registered:
                errors.append(f'no claim registered at {doc}:{n}')
    if counts[ARCHIVE] != 56:
        errors.append(f'expected 56 frozen main-text records, got {counts[ARCHIVE]}')
    if not all(f'FC-{x:04d}' in seen for x in range(587, 594)):
        errors.append('missing historical changelog records')
    # Cover records without inline citations, including local statements and headers.
    if len(seen) < MIN_CLAIMS:
        errors.append('ledger contains fewer rows than this release')
    return errors


def filtered_ids(directory):
    if directory.name != 'distill_filtered' or not (directory / 'MANIFEST.json').is_file():
        raise ValueError('pass the distill_filtered view, not a raw corpus')
    result = set()
    for table in ('files.jsonl', 'shapes.jsonl.gz', 'slides.jsonl.gz', 'docs.jsonl', 'reuse.jsonl', 'annotations.jsonl.gz'):
        opener = gzip.open if table.endswith('.gz') else open
        with opener(directory / table, 'rt', encoding='utf8') as rows:
            for line in rows:
                row = json.loads(line)
                result.add(row['id'])
                if table == 'files.jsonl':
                    result.add(row['project'])
                elif table == 'slides.jsonl.gz' and 'median_chars' in row:
                    result.add(row['id'].removesuffix('slide') + 'median')
                elif table == 'docs.jsonl':
                    for group in ('media', 'captions', 'comments', 'revisions'):
                        result.update(r['id'] for r in row.get(group, []) if isinstance(r, dict) and 'id' in r)
    return result


def check_finals(directory, lines):
    """Read only user-designated final slide sets and their archived Word proofs."""
    errors, found = [], set()
    for pattern in ('20261205 *最终版*.pptx', '2026-国社科重大图形-2026-12-5-新.pptx',
                    '20261211*/*回测*/*验收册.docx'):
        for path in directory.glob(pattern):
            digest = hashlib.sha256(path.read_bytes()).hexdigest()
            key = next((key for key, sha in ORIGINALS.items() if sha == digest), None)
            if not key:
                continue
            found.add(key)
            with ZipFile(path) as archive:
                if key.endswith('_proof'):
                    root = ET.fromstring(archive.read('word/document.xml'))
                    sizes = [(int(x.get('cx')), int(x.get('cy'))) for x in root.findall('.//{*}extent')]
                    n = 6 if key == 'roadmap_proof' else 13
                    heights = '、'.join(f'{h / 360000:.4f}' for w, h in sizes)
                    if len(sizes) != n or any(w != 5328000 for w, h in sizes) or not any(heights in line for line in lines):
                        errors.append(f'{key}: proof width, count or inserted heights differ')
                    continue
                s = ET.fromstring(archive.read('ppt/presentation.xml')).find('{*}sldSz')
                dims = tuple(round(int(s.get(attr))/360000, 2) for attr in ('cx','cy'))
                route = key == 'roadmap'
                if dims != (27.0, 32.4 if route else 16.2):
                    errors.append(f'{key}: unexpected dimensions {dims}')
                slides = sorted((p for p in archive.namelist() if re.fullmatch(r'ppt/slides/slide\d+.xml', p)),
                                key=lambda p: int(re.search(r'\d+', p)[0]))
                pages = [ET.fromstring(archive.read(p)) for p in slides]
                custom = [len(page.findall('.//{*}custGeom')) for page in pages]
                pics = [len(page.findall('.//{*}pic')) for page in pages]
                if custom != ([0]*6 if route else [0,0,0,0,0,6,1,0,15,7,2,0,3]):
                    errors.append(f'{key}: unexpected freeform counts {custom}')
                if pics != ([0]*6 if route else [0,0,1,1]+[0]*9):
                    errors.append(f'{key}: unexpected pictures {pics}')
    errors.extend(f'missing or changed source: {key}' for key in sorted(set(ORIGINALS) - found))
    return errors


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--facts', type=Path, help='filtered data folder distill_filtered')
    parser.add_argument('--finals', type=Path, help='folder containing original grant decks and proof bundle')
    args = parser.parse_args()
    records = read_ledger(ROOT)
    docs = {f: (ROOT/f).read_text(encoding='utf8').splitlines() for f in DOCS}
    known = filtered_ids(args.facts) if args.facts else None
    errors = check(records, docs, known)
    if args.finals:
        errors += check_finals(args.finals, docs[GOLD])
    print(json.dumps({'status':'FAIL' if errors else 'PASS', 'anchors':len(records),
                      'by_source':dict(Counter(r['file'] for r in records if isinstance(r,dict) and isinstance(r.get('file'),str))),
                      'filtered_ids':'checked' if args.facts else 'not run',
                      'originals':'checked' if args.finals else 'not run', 'errors':errors}, ensure_ascii=False, indent=2))
    return int(bool(errors))


if __name__ == '__main__':
    raise SystemExit(main())
