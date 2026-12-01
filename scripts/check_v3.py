"""Проверки сохранности, целостности сборки и фактических отчётов Office для v3.

Не заменяют научное рецензирование и визуальную проверку всех страниц.
"""
import hashlib
import json
import math
import re
import subprocess
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
BASE = '59a19eb'
ALLOWED = {'PLAN.md', 'PROGRESS.md', 'README.md', 'STRUCTURE.md',
           'sources/bibliography.md', 'output/README.md'}


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def check():
    paths = subprocess.check_output(['git', 'ls-tree', '-r', '-z', '--name-only', BASE], cwd=ROOT).decode().rstrip('\0').split('\0')
    protected = []
    for name in paths:
        if name in ALLOWED:
            continue
        old = subprocess.check_output(['git', 'show', f'{BASE}:{name}'], cwd=ROOT)
        assert (ROOT/name).read_bytes() == old, f'Изменён защищённый файл: {name}'
        protected.append(name)
    corpus = json.loads((ROOT/'research/v3/corpus.json').read_text())
    assert len(corpus) == 7 and len({x['id'] for x in corpus}) == 7
    assert len({x['series'] for x in corpus}) == 6
    assert Counter(x['role'] for x in corpus) == {'Основная': 4, 'Дополнительная': 3}
    assert corpus[1]['series'] == corpus[2]['series']
    word = json.loads((ROOT/'research/v3/word-check.json').read_text(encoding='utf-8-sig'))
    excel = json.loads((ROOT/'research/v3/excel-check.json').read_text(encoding='utf-8-sig'))
    assert all(t['start'] == t['end'] for t in word['tables'])
    assert word['tocCount'] == 1 and len(word['tables']) == 5
    assert all(math.isclose(word['marginsPoints'][k], v, abs_tol=.05)
               for k,v in dict(left=85.05, right=28.35, top=56.7, bottom=56.7).items())
    assert word['history']['found']
    headings = {h['text']:h['page'] for h in word['headings']}
    intro = headings['Введение']
    conclusion = headings['Заключение']
    bib = headings['Список использованных источников']
    chapter1 = next(v for k,v in headings.items() if k.startswith('Глава 1.'))
    chapter2 = next(v for k,v in headings.items() if k.startswith('Глава 2.'))
    assert 25 <= bib-intro <= 35 and 25 <= bib-1 <= 35
    assert 2 <= chapter1-intro <= 3 and 2 <= bib-conclusion <= 3
    source_files = ['abstract.md','glossary.md','00-introduction.md','01-theoretical.md',
                    '02-empirical.md','03-conclusion.md','04-bibliography.md']
    sources = [ROOT/'chapters/v3'/f for f in source_files]
    sources += [ROOT/'appendices/v3/01-corpus.md', ROOT/'appendices/v3/02-evidence.md']
    joined = '\n\n'.join(p.read_text().strip() for p in sources)+'\n'
    assert (ROOT/'output/coursework-v3.md').read_text() == joined
    paragraphs = []
    for p in sources[2:6]:
        paragraphs += [x.strip() for x in p.read_text().split('\n\n') if len(x)>100 and not x.startswith('|')]
    duplicates = [p for p,n in Counter(paragraphs).items() if n>1]
    assert not duplicates, duplicates
    wn = {'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
    with ZipFile(ROOT/'output/coursework-v3.docx') as z:
        assert z.testzip() is None
        xml = ET.fromstring(z.read('word/document.xml'))
        text = '\n'.join(''.join(n.itertext()) for n in xml.findall('.//w:t',wn))
        assert all(h in text for h in headings)
        assert not re.search(r'(?m)^##? ',text)
        assert xml.find('.//w:titlePg',wn) is not None
    sn = {'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    caches = {}
    with ZipFile(ROOT/'research/v3/comparison.xlsx') as z:
        assert z.testzip() is None
        names = [e.attrib['name'] for e in ET.fromstring(z.read('xl/workbook.xml')).findall('s:sheets/s:sheet',sn)]
        assert len(names)==6
        for i,name in enumerate(names,1):
            for c in ET.fromstring(z.read(f'xl/worksheets/sheet{i}.xml')).findall('.//s:c[s:f]',sn):
                caches[(name,c.attrib['r'])]=float(c.find('s:v',sn).text)
    assert len(caches)==len(excel['formulas'])==33
    for f in excel['formulas']:
        assert isinstance(f['value'],(int,float))
        assert math.isclose(caches[f['sheet'],f['address']],f['value'],rel_tol=1e-12,abs_tol=1e-12)
    bibliography = (ROOT/'chapters/v3/04-bibliography.md').read_text()
    assert len(re.findall(r'^\d+\. ',bibliography,re.M))==12
    result = dict(base=BASE, protected_unchanged=len(protected), protected_files=protected,
                  word=word['word'], pages=word['pages'], main_pages=bib-intro,
                  with_frontmatter_pages=bib-1, introduction_pages=chapter1-intro,
                  conclusion_pages=bib-conclusion, chapter1_pages=chapter2-chapter1,
                  chapter2_pages=conclusion-chapter2,
                  analytical_shares=dict(chapters=(conclusion-chapter2)/(conclusion-chapter1),
                                         main=(conclusion-chapter2)/(bib-intro),
                                         with_frontmatter=(conclusion-chapter2)/(bib-1)),
                  tables_single_page=True, excel=excel['excel'], formulas_checked=33,
                  exact_duplicate_paragraphs=0, corpus_publications=7, report_groups=6,
                  independent_samples='не установлено', unique_participants='не суммируются',
                  bibliography_items=12,
                  artifacts={str(p.relative_to(ROOT)):sha(p) for p in
                             [ROOT/'output/coursework-v3.docx',ROOT/'output/coursework-v3.pdf',
                              ROOT/'output/coursework-v3.md',ROOT/'research/v3/comparison.xlsx']},
                  open_checks=['Независимый этап 5','Реквизиты','Правило доли Q-05',
                               'Согласование оформления','Полная визуальная проверка',
                               'Антиплагиат v3','Чтение студентом','Доступ из РФ к новым источникам'])
    (ROOT/'research/v3/checks.json').write_text(json.dumps(result,ensure_ascii=False,indent=2)+'\n')
    print(json.dumps({k:v for k,v in result.items() if k not in ['protected_files','artifacts']},ensure_ascii=False,indent=2))


if __name__ == '__main__':
    check()
