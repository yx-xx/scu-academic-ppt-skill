#!/usr/bin/env python3
"""Finalize and check the fixed paper-outline XLSX contract using stdlib OOXML."""
from __future__ import annotations
import argparse
import json
from pathlib import Path, PurePosixPath
import re
import sys
from zipfile import ZipFile, ZIP_DEFLATED
import xml.etree.ElementTree as ET

M = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
P = '{http://schemas.openxmlformats.org/package/2006/relationships}'
ET.register_namespace('', M[1:-1])
ET.register_namespace('r', R[1:-1])
LAYOUT = json.loads((Path(__file__).resolve().parents[1] / 'assets/excel-layout.json').read_text())


def read_parts(path):
    with ZipFile(path) as archive:
        return {name: archive.read(name) for name in archive.namelist()}


def xml(data):
    return ET.fromstring(data)


def encoded(root):
    return ET.tostring(root, encoding='utf-8', xml_declaration=True)


def sheets(parts):
    book = xml(parts['xl/workbook.xml'])
    rels = {x.get('Id'): x.get('Target') for x in xml(parts['xl/_rels/workbook.xml.rels'])}
    found = []
    for sheet in book.find(M + 'sheets'):
        target = rels[sheet.get(R + 'id')]
        filename = target.lstrip('/') if target.startswith('/') else str(PurePosixPath('xl') / target)
        found.append((sheet.get('name'), filename, xml(parts[filename])))
    return book, found


def ensure(root, tag):
    node = root.find(M + tag)
    if node is None:
        node = ET.SubElement(root, M + tag)
    return node


def cells(root):
    return {node.get('r'): node for node in root.findall('.//' + M + 'c')}


def text(cell, strings):
    if cell is None:
        return None
    if cell.get('t') == 'inlineStr':
        return ''.join(node.text or '' for node in cell.findall('.//' + M + 't'))
    value = cell.findtext(M + 'v')
    if cell.get('t') == 's':
        return strings[int(value)] if value is not None else ''
    return value


def col_num(name):
    result = 0
    for ch in name:
        result = result * 26 + ord(ch) - 64
    return result


def col_name(number):
    result = ''
    while number:
        number, digit = divmod(number - 1, 26)
        result = chr(65 + digit) + result
    return result


def merged_coordinates(ref):
    a, b = ref.split(':') if ':' in ref else (ref, ref)
    ac, ar = re.fullmatch(r'([A-Z]+)(\d+)', a).groups()
    bc, br = re.fullmatch(r'([A-Z]+)(\d+)', b).groups()
    return a, [f'{col_name(c)}{r}' for r in range(int(ar), int(br)+1)
               for c in range(col_num(ac), col_num(bc)+1)]


def finalize(path, data):
    parts = read_parts(path)
    book, found = sheets(parts)
    calc = ensure(book, 'calcPr')
    calc.attrib.update(calcMode='autoNoTable', iterate='1', iterateCount='100', iterateDelta='0.001')
    names = book.find(M + 'definedNames')
    if names is None:
        names = ET.Element(M + 'definedNames')
        book.insert(list(book).index(calc), names)
    for node in list(names):
        if node.get('name') in ('_xlnm.Print_Titles', '_xlnm.Print_Area'):
            names.remove(node)
    for i, (name, _, _) in enumerate(found):
        scope = "'" + name.replace("'", "''") + "'!"
        node = ET.SubElement(names, M + 'definedName', {'name':'_xlnm.Print_Titles','localSheetId':str(i)})
        node.text = scope + ('$B:$B,' + scope + '$7:$7' if i == 0 else '$1:$8')
        if i == 1:
            ET.SubElement(names,M+'definedName',{'name':'_xlnm.Print_Area','localSheetId':'1'}).text=scope+'$B$2:$F$16'
    parts['xl/workbook.xml'] = encoded(book)
    styles = xml(parts['xl/styles.xml'])
    for font in styles.find(M + 'fonts'):
        node = font.find(M + 'name')
        if node is None: node = ET.SubElement(font, M + 'name')
        node.set('val', LAYOUT['font'])
    first_font = styles.find(M+'fonts')[0]
    size = first_font.find(M+'sz')
    if size is None: size = ET.SubElement(first_font,M+'sz')
    size.set('val','10')
    for name in list(parts):
        if name.startswith('xl/theme/') and name.endswith('.xml'):
            theme=xml(parts[name])
            for latin in theme.findall('.//{http://schemas.openxmlformats.org/drawingml/2006/main}latin'):
                latin.set('typeface',LAYOUT['font'])
            parts[name]=encoded(theme)
    for xf in styles.find(M + 'cellXfs'):
        align = xf.find(M + 'alignment')
        if align is None: align = ET.SubElement(xf, M + 'alignment')
        align.set('vertical','center')
    parts['xl/styles.xml'] = encoded(styles)
    for i, (_, filename, root) in enumerate(found):
        lookup = cells(root)
        # Artifact range assignment can broadcast into merged children: keep only anchors.
        for merged in root.findall(M + 'mergeCells/' + M + 'mergeCell'):
            anchor, refs = merged_coordinates(merged.get('ref'))
            for ref in refs:
                if ref == anchor or ref not in lookup: continue
                cell = lookup[ref]
                for node in list(cell):
                    if node.tag in (M+'v', M+'is', M+'f'): cell.remove(node)
                cell.attrib.pop('t', None)
        ensure(root,'pageMargins').attrib.update(left='0.25',right='0.25',top='0.25',bottom='0.25',header='0.1',footer='0.1')
        setup = ensure(root,'pageSetup')
        setup.set('orientation','landscape')
        if i == 0:
            setup.attrib.update(scale='100')
        else:
            setup.attrib.update(fitToWidth='1',fitToHeight='0')
            props = root.find(M+'sheetPr')
            if props is None:
                props = ET.Element(M+'sheetPr'); root.insert(0,props)
            ensure(props,'pageSetUpPr').set('fitToPage','1')
        if i == 0 and data['source'].get('url'):
            links = root.find(M+'hyperlinks')
            if links is None:
                links=ET.Element(M+'hyperlinks')
                root.insert(list(root).index(root.find(M+'pageMargins')),links)
            source_ref = 'C'+str(9+len(data['points']))
            for link in list(links):
                if link.get('ref') == source_ref: links.remove(link)
            ET.SubElement(links,M+'hyperlink',{'ref':source_ref,R+'id':'rIdPaperSource'})
            relpath = str(PurePosixPath(filename).parent / '_rels' / (PurePosixPath(filename).name + '.rels'))
            relroot = xml(parts[relpath]) if relpath in parts else ET.Element(P+'Relationships')
            for node in list(relroot):
                if node.get('Id') == 'rIdPaperSource': relroot.remove(node)
            ET.SubElement(relroot,P+'Relationship',{'Id':'rIdPaperSource','Type':R[1:-1]+'/hyperlink','Target':data['source']['url'],'TargetMode':'External'})
            parts[relpath]=encoded(relroot)
        parts[filename] = encoded(root)
    # Save to a sibling first so a failed write cannot damage a delivered workbook.
    stage = path.with_name(path.name + '.tmp')
    try:
        with ZipFile(stage,'w',ZIP_DEFLATED) as archive:
            for name, value in parts.items(): archive.writestr(name, value)
        stage.replace(path)
    finally:
        stage.unlink(missing_ok=True)


def validate(path, data):
    parts = read_parts(path)
    book, found = sheets(parts)
    errors = []
    def check(condition, message):
        if not condition: errors.append(message)
    strings = []
    if 'xl/sharedStrings.xml' in parts:
        strings = [''.join(x.text or '' for x in item.iter(M+'t')) for item in xml(parts['xl/sharedStrings.xml'])]
    check([x[0] for x in found] == [LAYOUT['main']['name'],LAYOUT['story']['name']], '工作表名称或顺序不符')
    if len(found) != 2: return errors
    main, story = found[0][2], found[1][2]
    a, b = cells(main), cells(story)
    value = lambda lookup, ref: text(lookup.get(ref),strings)
    check([value(a,f'{c}7') for c in LAYOUT['main']['columns']] == LAYOUT['main']['headers'], '原栏目名称或顺序不符')
    n = len(data['points']); last = 7+n
    check(n == data.get('point_count',3), '研究点数量与约定不符')
    check([m['name'] for m in data['modules']] == LAYOUT['story']['modules'], '内容源六部分名称或顺序不符')
    check(value(a,'E8') == data['goal'], '唯一总体研究目标与内容源不符')
    expected_merge = f'E8:E{last}'
    check(expected_merge in [x.get('ref') for x in main.findall(M+'mergeCells/'+M+'mergeCell')], '总体目标未跨研究点合并')
    for i, point in enumerate(data['points'],8):
        expected = [point['id']+'\n'+point['name'],point['problem'],point['prior'],None,point['content'],point['route'],point['experiment']+'\n依据：'+point['refs'],point['innovation']]
        for col, actual in zip(LAYOUT['main']['columns'],expected):
            if col != 'E': check(value(a,f'{col}{i}') == actual, f'{col}{i} 与本研究点内容不对应')
        if i != 8: check(value(a,f'E{i}') in (None,''), f'E{i} 不应另设研究目标')
    check(value(a,f'B{last+1}') in (None,''), '存在多余的研究点行')
    check([value(b,f'{c}8') for c in LAYOUT['story']['columns']] == LAYOUT['story']['headers'], '六部分观点表栏目不符')
    for i, module in enumerate(data['modules'],9):
        expected = [module['name'],module['claim'],module['detail'],LAYOUT['story']['mapping'][i-9],module.get('pages') or '待编排']
        check([value(b,f'{c}{i}') for c in LAYOUT['story']['columns']] == expected, f'六部分观点第 {i} 行与内容源不符')
    check(b.get('C6') is not None and b['C6'].findtext(M+'f') == "'论文梳理'!E8", '总体目标必须直接引用主表 E8')
    check(value(b,'C6') == data['goal'], '引用目标的已保存计算值不符')
    check(value(a,'B3') == LAYOUT['main']['name'] and value(b,'B3') == LAYOUT['story']['name'], '工作表标签不符')
    styles = xml(parts['xl/styles.xml'])
    xfs = list(styles.find(M+'cellXfs')); fonts = list(styles.find(M+'fonts'))
    fills=list(styles.find(M+'fills')); borders=list(styles.find(M+'borders'))
    def fill(cell):
        xf=xfs[int(cell.get('s','0'))]
        fg=fills[int(xf.get('fillId','0'))].find(M+'patternFill/'+M+'fgColor')
        return fg.get('rgb','')[-6:].upper() if fg is not None else ''
    for lookup, cols, row in [(a,LAYOUT['main']['columns'],7),(b,LAYOUT['story']['columns'],8)]:
        check(all(fill(lookup[c+str(row)]) == LAYOUT['style']['header'][1:].upper() for c in cols), '表头颜色不符')
    check(fill(a['E8']) == LAYOUT['style']['goal'][1:].upper() and fill(b['C6']) == LAYOUT['style']['goal'][1:].upper(), '共有目标底色不符')
    for lookup in (a,b):
        xf=xfs[int(lookup['B2'].get('s','0'))]
        border=borders[int(xf.get('borderId','0'))]
        bottom=border.find(M+'bottom')
        check(bottom is not None and bottom.get('style')=='thin', '标题下方细线缺失')
    calc=book.find(M+'calcPr')
    check(calc is not None and calc.get('calcMode')=='autoNoTable', '计算模式不符')
    for i, (name, _, root) in enumerate(found):
        layout = LAYOUT['main'] if i == 0 else LAYOUT['story']
        check(root.find(M+'sheetViews/'+M+'sheetView').get('showGridLines') in ('0','false'), name+' 应隐藏网格线')
        pane = root.find(M+'sheetViews/'+M+'sheetView/'+M+'pane')
        check(pane is not None and pane.get('xSplit') == '2' and pane.get('ySplit') == str(7 if i==0 else 8), name+' 冻结窗格不符')
        for col, width in zip(layout['columns'],layout['widths']):
            number = col_num(col)
            dim = next((x for x in root.findall(M+'cols/'+M+'col') if int(x.get('min'))<=number<=int(x.get('max'))),None)
            check(dim is not None and abs(float(dim.get('width','0'))-width)<0.01, name+'!'+col+' 列宽不符')
        for ref, cell in cells(root).items():
            if cell.get('t') == 'e': errors.append(name+'!'+ref+' 存在 Excel 错误值')
            if text(cell,strings) is None: continue
            xf=xfs[int(cell.get('s','0'))]; font=fonts[int(xf.get('fontId','0'))]
            check(font.find(M+'name').get('val') == LAYOUT['font'], name+'!'+ref+' 字体不符')
            size=float(font.find(M+'sz').get('val'))
            check(size == (14 if re.fullmatch(r'[B-I]2',ref) else 10), name+'!'+ref+' 字号不符')
            align=xf.find(M+'alignment')
            check(align is not None and align.get('vertical')=='center' and align.get('wrapText') in ('1','true'), name+'!'+ref+' 自动换行或垂直居中不符')
    if data['source'].get('url'):
        ref = 'C'+str(9+n)
        link = next((x for x in main.findall(M+'hyperlinks/'+M+'hyperlink') if x.get('ref')==ref),None)
        check(link is not None,'论文来源缺少原生超链接')
        if link is not None:
            filename = found[0][1]
            relpath = str(PurePosixPath(filename).parent / '_rels' / (PurePosixPath(filename).name+'.rels'))
            relationships = list(xml(parts[relpath])) if relpath in parts else []
            check(any(x.get('Id')==link.get(R+'id') and x.get('Target')==data['source']['url'] and x.get('TargetMode')=='External' for x in relationships),'论文来源链接目标不符')
    return errors


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('mode',choices=('finalize','validate'))
    parser.add_argument('workbook',type=Path)
    parser.add_argument('--content',type=Path,required=True)
    args=parser.parse_args()
    data=json.loads(args.content.read_text(encoding='utf-8'))
    if args.mode=='finalize': finalize(args.workbook,data)
    errors=validate(args.workbook,data)
    if errors:
        print('\n'.join(errors),file=sys.stderr)
        return 1
    print('Excel 格式与内容对应检查通过')
    return 0


if __name__=='__main__':
    sys.exit(main())
