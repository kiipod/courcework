#!/usr/bin/env python3
"""Assemble the family coursework reading draft; does not create or validate DOCX."""
from pathlib import Path
import hashlib
import json
import re

ROOT = Path(__file__).resolve().parents[1]
CHAPTERS = ROOT / 'chapters/family'
parts = ['abstract.md', '00-introduction.md', '01-01-family-relations.md',
         '01-02-family-difficulties.md', '01-03-communication-satisfaction.md',
         '02-01-materials.md', '02-02-findings.md', '02-03-discussion.md', '03-conclusion.md']
texts = {name: (CHAPTERS / name).read_text() for name in parts}
registry = (ROOT / 'sources/family/bibliography.md').read_text()
records = dict(re.findall(r'^## (FAM-\d{3})\n\n\*\*(.*?)\*\*', registry, re.M))
used = sorted(set(re.findall(r'FAM-\d{3}', '\n'.join(texts.values()))))
assert set(used) <= records.keys(), 'Missing bibliography records'
assert 'FAM-008' not in used, 'Unavailable book cannot enter bibliography'
intro = texts['00-introduction.md']
conclusion = texts['03-conclusion.md']
assert not re.search(r'\[[^\]]+\]|<!--|https?://', intro + conclusion), 'No citations in introduction/conclusion'
abstract = texts['abstract.md'].split('\n\n', 1)[1].strip()
assert 500 <= len(abstract) <= 1500, len(abstract)
for name, text in texts.items():
    assert not re.search(r'корпус|операционализа|эпистемолог', text, re.I), name

def clean(text, source_dir):
    text = re.sub(r'\s*<!--.*?-->', '', text, flags=re.S)
    def move_link(match):
        target = match.group(1)
        if '://' in target or target.startswith('#'):
            return match.group(0)
        import os
        path, sep, anchor = target.partition('#')
        resolved = (source_dir / path).resolve()
        assert resolved.exists(), resolved
        return '](' + os.path.relpath(resolved, ROOT / 'output') + (sep + anchor if sep else '') + ')'
    return re.sub(r'\]\(([^)]+)\)', move_link, text).strip()

titles = ['Введение', '1. Семейные отношения и трудности совместной жизни']
titles += [texts[n].splitlines()[0].lstrip('# ') for n in parts if n.startswith('01-')]
titles += ['2. Сравнение исследований семейных отношений']
titles += [texts[n].splitlines()[0].lstrip('# ') for n in parts if n.startswith('02-')]
titles += ['Заключение', 'Список использованных источников', 'Приложение 1. Сводная таблица исследований семейных отношений']
blocks = ['# Проблемы отношений мужчин и женщин в семье',
          '# Содержание\n\n' + '\n'.join('- ' + t for t in titles),
          clean(texts['abstract.md'], CHAPTERS), clean(intro, CHAPTERS),
          '# 1. Семейные отношения и трудности совместной жизни']
blocks += [clean(texts[n], CHAPTERS) for n in parts if n.startswith('01-')]
blocks += ['# 2. Сравнение исследований семейных отношений']
blocks += [clean(texts[n], CHAPTERS) for n in parts if n.startswith('02-')]
blocks += [clean(conclusion, CHAPTERS)]
# Keep author-year draft citations; bibliography entries are alphabetical and unnumbered
# until Q-04 is resolved. No mixture with numeric source citations.
bib = sorted((records[s] for s in used), key=str.casefold)
blocks += ['# Список использованных источников\n\n' + '\n\n'.join(bib)]
app_path = ROOT / 'appendices/family/01-study-summary.md'
app = app_path.read_text()
# Preserve the table and source links; remove internal evidence codes from the reading copy.
app = re.sub(r' \(FAM-\d{3}\)', '', app)
app = re.sub(r'; E\d{2}(?:–E\d{2})?', '', app)
app = app.split('\nE01–E17 —')[0]
blocks += [clean(app, app_path.parent)]
output = ROOT / 'output/coursework-family.md'
output.write_text('\n\n'.join(blocks) + '\n')
report = {'status': 'reading draft, not submission-ready', 'abstract_characters': len(abstract),
          'word_counts': {n: len(re.findall(r'\b[\w-]+\b', re.sub(r'<!--.*?-->', '', t), re.S)) for n,t in texts.items()},
          'used_source_ids': used, 'bibliography_count': len(bib),
          'chapter_parts': 6, 'introduction_and_conclusion_without_citations': True,
          'source_sha256': {str((CHAPTERS / n).relative_to(ROOT)): hashlib.sha256((CHAPTERS/n).read_bytes()).hexdigest() for n in parts},
          'output_sha256': hashlib.sha256(output.read_bytes()).hexdigest(),
          'word_pagination_checked': False, 'plagiarism_checked': False,
          'student_readability_confirmed': False, 'russia_access_confirmed': False}
(ROOT / 'research/family/stage5-checks.json').write_text(json.dumps(report, ensure_ascii=False, indent=2)+'\n')
print(json.dumps({k:v for k,v in report.items() if k != 'source_sha256'}, ensure_ascii=False, indent=2))
