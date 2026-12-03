#!/usr/bin/env python3
"""Verify publication-level counts and the selected published evidence; no new tests of participants."""
import argparse
import csv
import hashlib
import json
from pathlib import Path
import re
import subprocess
from collections import Counter

ROOT = Path(__file__).resolve().parents[1]
parser = argparse.ArgumentParser()
parser.add_argument('--write-statistics', action='store_true')
args = parser.parse_args()
read = lambda name: (ROOT / name).read_text()
data = json.loads(read('research/family/comparison-data.json'))
rows = data['studies']
ids = [r['source_id'] for r in rows]
assert len(ids) == len(set(ids)) == 6
assert set(ids) == set(data['selection'])
assert data['independence']['unique_persons_total'] is None
with (ROOT / 'research/family/source-reading.csv').open() as f:
    earlier = {r['source_id']: r for r in csv.DictReader(f)}
for row in rows:
    base = earlier[row['source_id']]
    assert row['year'] == int(base['publication_year'])
    assert row['reported_persons'] == (int(base['reported_persons']) if base['reported_persons'] else None)
    assert row['reported_pairs'] == (int(base['reported_complete_pairs']) if base['reported_complete_pairs'] else None)

n = len(rows)
def distribution(field):
    return [{'category': name, 'count': count, 'denominator': n, 'fraction': f'{count}/{n}',
             'percent': round(100 * count / n, 1)} for name, count in sorted(Counter(r[field] for r in rows).items())]
statistics = {'publication_count': n, 'described_study_count': len({r['study_code'] for r in rows}),
              'independence': data['independence']['mutual_independence'],
              'unique_persons_total': None, 'publication_year_min': min(r['year'] for r in rows),
              'publication_year_max': max(r['year'] for r in rows),
              'by_year': distribution('year'), 'by_participation': distribution('participation'),
              'by_satisfaction_measure': distribution('satisfaction_family'),
              'rounding_note': 'Percentages rounded to one decimal; sums of rounded categories may differ from 100.',
              'meaning': 'Counts describe selected publications, not prevalence of family problems.'}
stat_path = ROOT / 'research/family/descriptive-statistics.json'
if args.write_statistics:
    stat_path.write_text(json.dumps(statistics, ensure_ascii=False, indent=2) + '\n')
else:
    assert json.loads(stat_path.read_text()) == statistics

normalize = lambda text: re.sub(r'\s+', ' ', text).strip()
evidence_ids = set()
for item in data['evidence']:
    assert item['id'] not in evidence_ids
    evidence_ids.add(item['id'])
    assert item['source_id'] in ids
    source = read(f"sources/family/fulltexts/{item['source_id']}.txt")
    assert normalize(item['source_fragment']) in normalize(source), item['id']

issue_anchors = 0
for item in data.get('source_issues', []):
    source = normalize(read(f"sources/family/fulltexts/{item['source_id']}.txt"))
    for fragment in item['source_fragments']:
        assert normalize(fragment) in source, item['id']
        issue_anchors += 1

# Published coefficients in the evidence table must remain unchanged.
published = {'E01': '0,65 и 0,35', 'E03': '0,707', 'E04': '0,738', 'E05': '−0,600',
             'E06': 'r = −0,226; p < 0,05 по автору', 'E07': 'r = 0,340; p < 0,01 по автору',
             'E09': 'β = 0,530', 'E10': 'β = 0,381', 'E11': 'β = −0,264', 'E12': 'β = 0,313',
             'E14': 'Rs = 0,46, мужчины', 'E15': 'Rs = 0,48, женщины', 'E16': 'Rs = −0,46, мужчины'}
for item in data['evidence']:
    if item['id'] in published:
        assert item['reported'] == published[item['id']]

hash_failures = []
for row in json.loads(read('research/family/source-downloads.json')):
    if row['saved']:
        p = ROOT / row['file']
        if hashlib.sha256(p.read_bytes()).hexdigest() != row['sha256']:
            hash_failures.append(row['file'])
assert not hash_failures

allowed = {'PLAN.md', 'PROGRESS.md', 'README.md', 'sources/bibliography.md', 'sources/family/bibliography.md',
           'research/family/comparison-plan.md', 'research/README.md', 'appendices/README.md'}
protected = 0
unexpected = []
for name in filter(None, subprocess.check_output(['git', 'ls-tree', '-r', '--name-only', '-z', data['baseline_commit']], cwd=ROOT).decode().split('\0')):
    if name in allowed:
        continue
    if (ROOT / name).read_bytes() != subprocess.check_output(['git', 'show', data['baseline_commit'] + ':' + name], cwd=ROOT):
        unexpected.append(name)
    protected += 1
assert not unexpected, unexpected

check_files = [ROOT / x for x in allowed]
check_files += list((ROOT / 'chapters/family').glob('02-*.md'))
check_files += list((ROOT / 'appendices/family').glob('*.md'))
check_files += [ROOT / 'research/family/analysis.md']
broken = []
links = 0
for p in check_files:
    if not p.exists():
        continue
    for link in re.findall(r'\]\(([^)]+)\)', p.read_text()):
        if '://' in link or link.startswith('#'):
            continue
        links += 1
        if not (p.parent / link.split('#')[0]).exists():
            broken.append([str(p.relative_to(ROOT)), link])
assert not broken, broken

chapters = list((ROOT / 'chapters/family').glob('02-*.md'))
used = set()
if not args.write_statistics:
    assert len(chapters) == 3
for p in chapters:
    text = p.read_text()
    used.update(re.findall(r'FAM-\d{3}', text))
    assert 'корпус' not in text.lower()
    assert 'операционализа' not in text.lower()
assert used <= set(ids)
report = {'checked_on': '2026-12-03', 'scope': 'arithmetic, source text anchors, file hashes, links; not scientific or Word acceptance',
          'baseline_commit': data['baseline_commit'], 'publication_count': n, 'described_study_count': statistics['described_study_count'],
          'source_anchors_checked': len(evidence_ids), 'issue_anchors_checked': issue_anchors, 'source_hash_failures': hash_failures,
          'source_reading_metadata_matches': True, 'protected_tracked_files': protected,
          'unexpected_changes': unexpected, 'local_links_checked': links, 'broken_links': broken,
          'analytical_parts_present': len(chapters), 'chapter_source_ids': sorted(used),
          'unique_persons_total': None, 'new_participant_significance_tests': False,
          'word_pagination_checked': False, 'russia_access_confirmed': False}
(ROOT / 'research/family/stage4-checks.json').write_text(json.dumps(report, ensure_ascii=False, indent=2) + '\n')
print(json.dumps(report, ensure_ascii=False, indent=2))
