"""Книга Excel v3: корпус публикаций и сверка напечатанных чисел, без индивидуальных данных."""
import json
from collections import Counter
from pathlib import Path
from xml.sax.saxutils import escape
from zipfile import ZipFile, ZIP_DEFLATED

ROOT = Path(__file__).resolve().parents[1]
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'


def col(n):
    out = ''
    while n:
        n, i = divmod(n-1, 26)
        out = chr(65+i)+out
    return out


def formula(code, cached, percent=False):
    return (code, cached, 2 if percent else 0)


def sheet(rows):
    out = []
    for i, row in enumerate(rows, 1):
        cells = []
        for j, value in enumerate(row, 1):
            address = f'{col(j)}{i}'
            if isinstance(value, tuple):
                f, cached, style = value
                cells.append(f'<c r="{address}" s="{style}"><f>{escape(f)}</f><v>{cached}</v></c>')
            elif isinstance(value, (int, float)):
                cells.append(f'<c r="{address}"><v>{value}</v></c>')
            else:
                style = 1 if i == 1 else 0
                cells.append(f'<c r="{address}" s="{style}" t="inlineStr"><is><t>{escape(str(value))}</t></is></c>')
        out.append(f'<row r="{i}">{"".join(cells)}</row>')
    widths = ''.join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>'
                     for i, w in enumerate([20, 20, 22, 24, 27, 38, 65, 60, 42, 60], 1))
    return (f'<worksheet xmlns="{NS}"><sheetViews><sheetView workbookViewId="0">'
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
            f'</sheetView></sheetViews><cols>{widths}</cols><sheetData>{"".join(out)}</sheetData></worksheet>')


def build():
    corpus = json.loads((ROOT/'research/v3/corpus.json').read_text())
    series = {}
    for item in corpus:
        series.setdefault(item['series'], item['role'])
    years = Counter(x['year'] for x in corpus)
    roles = Counter(x['role'] for x in corpus)
    sroles = Counter(series.values())
    counts = Counter(x['series'] for x in corpus)
    corpus_rows = [['ID', 'Год публикации', 'Группа отчётов', 'Назначение', 'Коды вопросов',
                    'Объём по публикации', 'Исходная группа', 'Процедура', 'Локатор', 'Зависимость']]
    for x in corpus:
        corpus_rows.append([x['id'], x['year'], x['series'], x['role'], '+'.join(x['codes']),
                            x['n'], x['group'], x['method'], x['locator'], x['dependence']])
    series_rows = [['Группа отчётов', 'Назначение', 'Число публикаций', 'Ограничение']]
    for i, (ident, role) in enumerate(series.items(), 2):
        series_rows.append([ident, role, formula(f'COUNTIF(Corpus!C2:C8,A{i})', counts[ident]),
                            'Отдельное описание серии не гарантирует независимости всех участников'])
    stats = [['Показатель', 'Частота', 'Доля', 'Знаменатель / единица'],
             ['Публикации', formula('COUNTA(Corpus!A2:A8)', len(corpus)), '', 'Публикация'],
             ['Серии', formula('COUNTA(Series!A2:A7)', len(series)), '', 'Группа связанных отчётов'],
             ['Основные публикации', formula('COUNTIF(Corpus!D2:D8,"Основная")', roles['Основная']),
              formula('B4/$B$2', roles['Основная']/len(corpus), True), 'Все публикации'],
             ['Дополнительные публикации', formula('COUNTIF(Corpus!D2:D8,"Дополнительная")', roles['Дополнительная']),
              formula('B5/$B$2', roles['Дополнительная']/len(corpus), True), 'Все публикации'],
             ['Основные серии', formula('COUNTIF(Series!B2:B7,"Основная")', sroles['Основная']),
              formula('B6/$B$3', sroles['Основная']/len(series), True), 'Все серии'],
             ['Дополнительные серии', formula('COUNTIF(Series!B2:B7,"Дополнительная")', sroles['Дополнительная']),
              formula('B7/$B$3', sroles['Дополнительная']/len(series), True), 'Все серии'],
             ['Независимые выборки', 'Не установлено', '', 'Не равно автоматически числу серий'],
             ['Уникальные участники', 'Не суммируются', '', 'Неизвестны пересечения'],
             ['Год публикации', 'Частота', 'Доля публикаций', 'Не год обследования']]
    for i, year in enumerate(sorted(years), 11):
        stats.append([year, formula(f'COUNTIF(Corpus!B2:B8,A{i})', years[year]),
                      formula(f'B{i}/$B$2', years[year]/len(corpus), True), '7 публикаций'])
    stats.append(['Итого', formula('SUM(B11:B16)', 7), formula('SUM(C11:C16)', 1, True),
                  'Сумма округлённых долей 100,1%; точных — 100%'])
    checks = [['Проверка', '1', '2', '3', '4', '5', '6', '7', '8', '9', 'Сумма', 'Локатор / вывод'],
              ['Степанова, юноши, %', 62.39, 16.51, 19.68, 6.42, '', '', '', '', '',
               formula('SUM(B2:E2)', 105), 'SRC-003, с. 69; исходная строка не исправляется'],
              ['Виноградова, категории, %', 32, 22, 19, 9, 13, 11, 10, 8.4, 6.5,
               formula('SUM(B3:J3)', 130.9), 'SRC-011, с. 44; не взаимоисключающие типы'],
              ['Сыроквашина, группы, n', 54, 22, 35, 25, '', '', '', '', '',
               formula('SUM(B4:E4)', 136), 'SRC-012, с. 209; один исходный объём, не наш набор'],
              ['Надёжность, α', .935, .911, .797, '', '', '', '', '', '', '',
               'SRC-010, с. 29, табл. 2; текст с. 27 сообщает нижнюю границу .805'],
              ['Правило', 'Новые p, эффекты, исходные ответы и исправленные проценты не рассчитываются']]
    evidence = [['Пара', 'Коэффициент', 'Авторская отметка', 'Локатор', 'Неизвестно / границы'],
                ['Традиционная — внешность', .156, '*', 'SRC-011, с. 45, табл. 1',
                 'Тип коэффициента, порог *, n полных пар, кодирование и интервалы не установлены'],
                ['Традиционная — мать и жена', .005, 'нет', 'SRC-011, с. 45, табл. 1', 'Не доказательство нулевой связи'],
                ['Маскулинная — мать и жена', -.138, '*', 'SRC-011, с. 45, табл. 1', 'Не причина выбора роли'],
                ['Новая фемининность — мать и жена', -.012, 'нет', 'SRC-011, с. 45, табл. 1', 'Не независимость всех значений'],
                ['Новая фемининность — маскулинность BSRI', .695, '**', 'SRC-010, с. 30, табл. 3',
                 'Содержательная связь, не тождество шкал; другой источник и инструмент']]
    readme = [['Правило', 'Описание'], ['Дата', '01.12.2026'],
              ['Материал', 'Агрегированные сведения публикаций, не индивидуальные ответы'],
              ['Подсчёт', 'Corpus: публикации; Series: связанные отчёты; неизвестная независимость сохранена'],
              ['Проценты', 'Доля = частота / явный знаменатель. Формулы сохранены, кэш значений заполнен'],
              ['Пересечения', 'SRC-003/004 совместно; фазы SRC-010 и SRC-010/011 могут пересекаться'],
              ['Источник истины', 'corpus.json и локаторы публикаций; содержательные извлечения — приложение 2'],
              ['Воспроизведение', 'python3 scripts/build_comparison_v3.py'],
              ['Границы', 'Нет индивидуальных данных, общего эффекта, новых p или статистической гипотезы']]
    sheets = dict(Readme=readme, Corpus=corpus_rows, Series=series_rows, Stats=stats, Checks=checks, Evidence=evidence)
    types = ['<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
             '<Default Extension="xml" ContentType="application/xml"/>',
             '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
             '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>']
    rels = []
    names = []
    path = ROOT/'research/v3/comparison.xlsx'
    with ZipFile(path, 'w', ZIP_DEFLATED) as z:
        for i, (name, rows) in enumerate(sheets.items(), 1):
            names.append(f'<sheet name="{name}" sheetId="{i}" r:id="rId{i}"/>')
            rels.append(f'<Relationship Id="rId{i}" Type="{REL}/worksheet" Target="worksheets/sheet{i}.xml"/>')
            types.append(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
            z.writestr(f'xl/worksheets/sheet{i}.xml', sheet(rows))
        rels.append(f'<Relationship Id="styles" Type="{REL}/styles" Target="styles.xml"/>')
        z.writestr('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'+''.join(types)+'</Types>')
        z.writestr('_rels/.rels', f'<Relationships xmlns="{PKG}"><Relationship Id="book" Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr('xl/_rels/workbook.xml.rels', f'<Relationships xmlns="{PKG}">{"".join(rels)}</Relationships>')
        z.writestr('xl/workbook.xml', f'<workbook xmlns="{NS}" xmlns:r="{REL}"><sheets>{"".join(names)}</sheets><calcPr calcId="0" fullCalcOnLoad="1"/></workbook>')
        z.writestr('xl/styles.xml', f'<styleSheet xmlns="{NS}"><numFmts count="1"><numFmt numFmtId="164" formatCode="0.0%"/></numFmts>'
                   '<fonts count="2"><font><sz val="12"/><name val="Calibri"/></font><font><b/><sz val="12"/><name val="Calibri"/></font></fonts>'
                   '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
                   '<borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
                   '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"><alignment vertical="top" wrapText="1"/></xf>'
                   '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0"><alignment wrapText="1"/></xf>'
                   '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>'
                   '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')
    print(path.relative_to(ROOT))


if __name__ == '__main__':
    build()
