#!/usr/bin/env python3
"""Build the separate family coursework release candidate using stdlib OOXML."""
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from xml.sax.saxutils import escape
import re
import json
from build_coursework_v3 import run, paragraph, style, field, relationships, W, R

ROOT=Path(__file__).resolve().parents[1]
CH=ROOT/'chapters/family'
registry=(ROOT/'sources/family/bibliography.md').read_text()
records=dict(re.findall(r'^## (FAM-\d{3})\n\n\*\*(.*?)\*\*',registry,re.M))
ids=['FAM-001','FAM-002','FAM-003','FAM-004','FAM-005','FAM-006','FAM-009','FAM-010','FAM-011']
ids.sort(key=lambda i:records[i].casefold())
numbers={i:k+1 for k,i in enumerate(ids)}
names={'Адмиральская':'FAM-001','Росина, Козловских':'FAM-002','Кожухарь':'FAM-003','Трошихина':'FAM-004','Гагай, Ефремова':'FAM-005','Тараканов, Беликина':'FAM-006','Холмогорова':'FAM-009','Волкова, Трапезникова':'FAM-010','Медведева, Данилова':'FAM-011'}
def source_text(path):
    s=re.sub(r'\s*<!--.*?-->','',path.read_text(),flags=re.S)
    def cite(m):
        parts=m.group(1).rstrip('.').split('; ')
        changed=[]
        for part in parts:
            found=next(((name,ident) for name,ident in names.items() if part.startswith(name+', ')),None)
            if not found: raise ValueError('Unmapped citation: '+part)
            name,ident=found
            rest=re.sub(r'^'+re.escape(name)+r', \d{4},?\s*','',part)
            changed.append(str(numbers[ident])+(', '+rest if rest else ''))
        return '['+'; '.join(changed)+']'
    s=re.sub(r'\[([^\]\n]+, (?:19|20)\d{2}[^\]\n]*)\]',cite,s)
    return s

def inline(text):
    # Source labels retain their meaning without local file paths in the submitted text.
    text=re.sub(r'\[([^\]]+)\]\([^)]+\)',r'\1',text)
    return ''.join(run(t[2:-2],True) if t.startswith('**') else run(t) for t in re.split(r'(\*\*.*?\*\*)',text) if t)

def tab(rows, widths=None):
    widths=widths or [9638//len(rows[0])]*len(rows[0])
    borders=''.join(f'<w:{e} w:val="single" w:sz="4"/>' for e in ['top','left','bottom','right','insideH','insideV'])
    out=['<w:tbl><w:tblPr><w:tblW w:w="9638" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblBorders>'+borders+'</w:tblBorders></w:tblPr><w:tblGrid>'+''.join(f'<w:gridCol w:w="{v}"/>' for v in widths)+'</w:tblGrid>']
    for i,row in enumerate(rows):
        out.append('<w:tr><w:trPr><w:cantSplit/>'+('<w:tblHeader/>' if i==0 else '')+'</w:trPr>')
        for j,value in enumerate(row):
            out.append(f'<w:tc><w:tcPr><w:tcW w:w="{widths[j]}" w:type="dxa"/></w:tcPr>'+paragraph(inline(value),'Cell')+'</w:tc>')
        out.append('</w:tr>')
    return ''.join(out)+'</w:tbl>'

out=[paragraph(run('Образовательная организация ________________________'),'Center'),paragraph(run('Факультет и кафедра ______________________________'),'Center'),paragraph(run('КУРСОВАЯ РАБОТА',True),'Title'),paragraph(run('по дисциплине ______________________________'),'Center'),paragraph(run('Проблемы отношений мужчин и женщин в семье',True),'Center'),paragraph(run('Выполнил(а) ____________________, 3 курс, группа ______'),'TitleLine'),paragraph(run('Руководитель __________________________________'),'Center'),paragraph(run('____________________, 2027 г.'),'TitleLine'),paragraph(run('СОДЕРЖАНИЕ'),'Contents'),paragraph(field(r'TOC \o "1-2" \h \z \u'),'TOC1')]
release=[]
def render(s):
    lines=s.splitlines(); i=0
    while i<len(lines):
        line=lines[i].strip(); i+=1
        if not line: continue
        if line.startswith('|'):
            group=[line]
            while i<len(lines) and lines[i].startswith('|'): group.append(lines[i]); i+=1
            rows=[[v.strip() for v in v.strip('|').split('|')] for v in group]
            del rows[1]
            out.append(tab(rows)); continue
        if line.startswith('### '): out.append(paragraph(run(line[4:]),'Heading3'))
        elif line.startswith('## '): out.append(paragraph(run(line[3:]),'Heading2'))
        elif line.startswith('# '): out.append(paragraph(run(line[2:].upper()),'Heading1'))
        else: out.append(paragraph(inline(line),'Caption' if line.startswith('**Таблица') else 'Normal'))
    release.append(s)

render(source_text(CH/'abstract.md'))
render(source_text(CH/'release/00-introduction.md'))
render('# 1. Семейные отношения и трудности совместной жизни')
for p in sorted(CH.glob('01-*.md')): render(source_text(p))
render('# 2. Сравнение исследований семейных отношений')
for p in sorted(CH.glob('02-*.md')): render(source_text(p))
render(source_text(CH/'release/03-conclusion.md'))
render('# Список использованных источников')
for ident in ids: render(str(numbers[ident])+'. '+records[ident])
render('# Приложение 1. Сводная таблица исследований семейных отношений')
render('Для удобства чтения сводная таблица разделена на шесть частей — по одному исследованию в каждой. Участники обследованы авторами статей; собственного опроса в курсовой нет. Номера источников соответствуют списку литературы.')
app=(ROOT/'appendices/family/01-study-summary.md').read_text()
rows=[[v.strip() for v in l.strip('|').split('|')] for l in app.splitlines() if l.startswith('|')][2:]
for k,row in enumerate(rows,1):
    ident=re.search(r'FAM-\d{3}',row[0])[0]
    if k>1: out.append(paragraph('', 'AppendixBreak'))
    title=re.sub(r' \(FAM-\d{3}\)',f' [{numbers[ident]}]',row[0])
    caption=f'Таблица П.1.{k}. '+title
    out.append(paragraph(run(caption,True),'Caption'))
    last=re.sub(r'; E\d{2}(?:–E\d{2})?', '',row[4])
    last=re.sub(r'\[(?:Полный текст|PDF)\]\([^)]+\),? ?', '',last)
    cells=[['Сведения','Описание'],['Кто участвовал',row[1]],['Что изучали',row[2]],['Результат',row[3]],['Ограничения и место в источнике',last]]
    out.append(tab(cells,[2550,7088]))
    release.append(caption+'\n\n'+'\n\n'.join(a+': '+b for a,b in cells[1:]))
    if k==1: render('Количество участников разных статей не суммируется: полная взаимная независимость людей не подтверждена. Разные способы оценки отношений не объединяются в общий балл.')

center='<w:ind w:firstLine="0"/><w:jc w:val="center"/>'
major='<w:keepNext/><w:pageBreakBefore/><w:spacing w:before="0" w:after="850"/>'+center
fmt=[style('Normal','<w:spacing w:before="0" w:after="0" w:line="360" w:lineRule="auto"/><w:ind w:firstLine="709"/><w:jc w:val="both"/>'),style('Heading1',major+'<w:outlineLvl w:val="0"/>',16,True),style('Heading2','<w:keepNext/><w:spacing w:before="850" w:after="567"/><w:ind w:firstLine="0"/><w:outlineLvl w:val="1"/>',14,True),style('Heading3','<w:keepNext/><w:spacing w:before="240" w:after="120"/><w:ind w:firstLine="0"/>',14,True),style('Contents',major,16,True),style('Center',center),style('Title','<w:spacing w:before="2000"/>'+center,16,True),style('TitleLine','<w:spacing w:before="1200"/>'+center),style('Cell','<w:spacing w:line="360"/><w:ind w:firstLine="0"/><w:jc w:val="left"/>'),style('Caption','<w:keepNext/><w:ind w:firstLine="0"/>'),style('AppendixBreak','<w:pageBreakBefore/>')]
for level in [1,2]: fmt.append(style(f'TOC{level}',f'<w:spacing w:line="240" w:after="0" w:before="0"/><w:ind w:left="{(level-1)*180}" w:firstLine="0"/>'))
section='<w:sectPr><w:headerReference w:type="default" r:id="header"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="567" w:bottom="1134" w:left="1701" w:header="567" w:footer="567"/><w:titlePg/></w:sectPr>'
root=f'xmlns:w="{W}" xmlns:r="{R}"'
parts={'document':('document.main',f'<w:document {root}><w:body>{"".join(out)}{section}</w:body></w:document>'),'styles':('styles',f'<w:styles {root}>{"".join(fmt)}</w:styles>'),'header1':('header',f'<w:hdr {root}><w:p><w:pPr><w:jc w:val="right"/></w:pPr>{field("PAGE")}</w:p></w:hdr>'),'settings':('settings',f'<w:settings {root}><w:updateFields w:val="true"/></w:settings>')}
mime='application/vnd.openxmlformats-officedocument.wordprocessingml.'
types=''.join(f'<Override PartName="/word/{k}.xml" ContentType="{mime}{v[0]}+xml"/>' for k,v in parts.items())
with ZipFile(ROOT/'output/coursework-family.docx','w',ZIP_DEFLATED) as z:
    z.writestr('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'+types+'</Types>')
    z.writestr('_rels/.rels',relationships([('doc','officeDocument','word/document.xml')]))
    z.writestr('word/_rels/document.xml.rels',relationships([('styles','styles','styles.xml'),('header','header','header1.xml'),('settings','settings','settings.xml')]))
    for k,(_,v) in parts.items(): z.writestr('word/'+k+'.xml',v)
(ROOT/'output/coursework-family-release.md').write_text('\n\n'.join(release)+'\n')
(ROOT/'research/family/release-citation-map.json').write_text(json.dumps(numbers,ensure_ascii=False,indent=2)+'\n')
print('Built output/coursework-family.docx; Word pagination and field update required.')
