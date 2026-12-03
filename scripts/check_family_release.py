#!/usr/bin/env python3
"""Check release package structure and Word evidence without asserting readiness."""
from pathlib import Path
from zipfile import ZipFile
import hashlib, json, re, subprocess
from xml.etree import ElementTree as ET
ROOT=Path(__file__).resolve().parents[1]
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
read=lambda p:(ROOT/p).read_text(encoding='utf-8-sig')
word=json.loads(read('research/family/word-checks.json'))
with ZipFile(ROOT/'output/coursework-family.docx') as z:
    assert z.testzip() is None
    for n in z.namelist():
        if n.endswith(('.xml','.rels')): ET.fromstring(z.read(n))
    doc=ET.fromstring(z.read('word/document.xml'))
    styles=ET.fromstring(z.read('word/styles.xml'))
    header=ET.fromstring(z.read('word/header1.xml'))
    text='\n'.join(''.join(p.itertext()) for p in doc.iter(W+'t'))
    assert 'FAM-' not in text and '<!--' not in text
    assert not re.search(r'\bE\d{2}',text)
    assert 'PAGE' in ''.join(header.itertext())
    sect=doc.find('.//'+W+'sectPr')
    assert sect.find(W+'titlePg') is not None
    dims=sect.find(W+'pgMar').attrib
    assert dims[W+'left']=='1701' and dims[W+'right']=='567'
    normal=next(s for s in styles if s.get(W+'type')=='paragraph' and s.get(W+'default')=='1')
    assert normal.find('.//'+W+'sz').get(W+'val')=='28'
    assert normal.find('.//'+W+'spacing').get(W+'line')=='360'
    assert 'TOC ' in ''.join(doc.itertext())
    references=re.findall(r'\[(\d+)(?:, [^\]]+)?(?:; [^\]]+)?\]',text)
    assert set(map(int,references))==set(range(1,10))
assert word['introduction_pages']==word['conclusion_pages']==3
assert 25<=word['main_text_pages']<=35
assert word['toc_start']==word['toc_end']==2
assert all(t['start']==t['end'] for t in word['tables'])
assert word['line_spacing_rule']==1
assert len(word['tables'])==7
# Previous stages remain byte-for-byte unchanged; only current release documentation may change.
allowed={'.gitattributes','PLAN.md','PROGRESS.md','README.md','output/README.md','requirements/formatting-rules.md'}
protected=0
for name in filter(None,subprocess.check_output(['git','ls-tree','-r','--name-only','-z','HEAD'],cwd=ROOT).decode().split('\0')):
    if name in allowed: continue
    assert (ROOT/name).read_bytes()==subprocess.check_output(['git','show','HEAD:'+name],cwd=ROOT), name
    protected+=1
files=['output/coursework-family.docx','output/coursework-family.pdf','output/coursework-family-release.md','research/family/plagiarism-main-text.txt']
report={'checked_on':'2026-12-03','status':'release candidate; unresolved acceptance items',
        'ooxml_valid':True,'bibliography_count':9,'tables_single_page':True,'toc_updated':True,
        'prior_tracked_files_unchanged':protected,'word_pages':word['pages'],'main_text_pages':word['main_text_pages'],
        'including_preliminary_pages':word['including_preliminary_pages'],
        'analytical_share_main':word['analytical_share_main'],'analytical_share_chapters':word['analytical_share_chapters'],
        'sha256':{n:hashlib.sha256((ROOT/n).read_bytes()).hexdigest() for n in files},
        'unresolved':['practical share denominator and threshold Q-05','title-page details','final bibliography and heading choices Q-01 to Q-04 and Q-08',
                      'Russian network access and student reading','verifiable plagiarism report >=90%'],
        'font_substitution':{'font':'Times New Roman','user_confirmed_on':'2026-12-03'},
        'visual_pages_reviewed':[1,2,4,6,7,9,16,26,27,29,30,31,36],
        'plagiarism_check':{'service':'Plagiat.AI','date':'2026-12-03','page':'https://plagiat.ai/',
                            'request':'GET availability only; manuscript not sent',
                            'result':'curl connection timeout after 25 seconds; HTTP 000',
                            'metric':None,'value':None,'threshold_met':None}}
(ROOT/'research/family/release-checks.json').write_text(json.dumps(report,ensure_ascii=False,indent=2)+'\n')
print(json.dumps(report,ensure_ascii=False,indent=2))
