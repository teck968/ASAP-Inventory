from pathlib import Path
import hashlib
import json
import zipfile
import xml.etree.ElementTree as E
from copy import deepcopy
import argparse

root = Path(__file__).resolve().parents[2] / '.inventory-dev-work' / 'updater-prototype'
parser = argparse.ArgumentParser(description='Compare saved workbook contents and resolved formatting after a code-only change.')
parser.add_argument('--run-report', type=Path, default=root / 'latest-report.json')
parser.add_argument('--output', type=Path, default=root / 'preservation-report.json')
args = parser.parse_args()
report = json.loads(args.run_report.read_text(encoding='utf-8-sig'))
assert report['Success']
source, target = Path(report['SourcePath']), Path(report['TargetPath'])
n = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}

def read(path):
    z = zipfile.ZipFile(path)
    shared = [''.join(item.itertext()) for item in E.fromstring(z.read('xl/sharedStrings.xml'))]
    rels = {item.attrib['Id']: item.attrib['Target'] for item in E.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    workbook = E.fromstring(z.read('xl/workbook.xml'))
    sheets = {item.attrib['name']: E.fromstring(z.read('xl/' + rels[item.attrib['{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id']])) for item in workbook.find('s:sheets', n)}
    return z, shared, workbook, sheets

def style_info(package):
    styles = E.fromstring(package.read('xl/styles.xml'))
    return {'root': styles, 'xfs': list(styles.find('s:cellXfs', n)), 'bases': list(styles.find('s:cellStyleXfs', n)), 'dxfs': list(styles.find('s:dxfs', n))}

def cache_info(package, workbook):
    rels = {item.attrib['Id']: item.attrib['Target'] for item in E.fromstring(package.read('xl/_rels/workbook.xml.rels'))}
    return {item.attrib['cacheId']: rels[item.attrib['{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id']] for item in workbook.find('s:pivotCaches', n)}

def style_signature(index, info):
    xf = deepcopy(info['xfs'][int(index)])
    base = info['bases'][int(xf.attrib.get('xfId', '0'))]
    # An explicit application of the same number format as the base style is
    # equivalent to inheritance. Excel removed one such duplicate style on save.
    if xf.attrib.get('numFmtId', '0') == base.attrib.get('numFmtId', '0'):
        xf.attrib.pop('applyNumberFormat', None)
    return canonical(xf)

def contents(sheet, shared, info):
    result = {}
    anchors = {f.attrib['si']: f.text for cell in sheet.findall('.//s:sheetData/s:row/s:c', n) if (f := cell.find('s:f', n)) is not None and f.attrib.get('t') == 'shared' and f.text}
    for cell in sheet.findall('.//s:sheetData/s:row/s:c', n):
        address = cell.attrib['r']; formula = cell.find('s:f', n); value = cell.find('s:v', n)
        if formula is not None:
            text = formula.text
            if formula.attrib.get('t') == 'shared' and not text: text = ('shared', anchors[formula.attrib['si']], address)
            result[address] = ('formula', text, style_signature(cell.attrib.get('s', '0'), info))
        elif value is not None:
            kind = cell.attrib.get('t', 'n')
            result[address] = ('text' if kind == 's' else kind, shared[int(value.text)] if kind == 's' else value.text, style_signature(cell.attrib.get('s', '0'), info))
    return result

def canonical(item, info=None, caches=None):
    if item is None: return None
    attrs = dict(item.attrib)
    if info is not None:
        for key, value in list(attrs.items()):
            if key.lower().endswith('dxfid'):
                attrs[key] = canonical(info['dxfs'][int(value)])
            elif key == 's' and item.tag.rsplit('}', 1)[-1] in ('c', 'row'):
                attrs[key] = style_signature(value, info)
            elif key == 'style' and item.tag.rsplit('}', 1)[-1] == 'col':
                attrs[key] = style_signature(value, info)
    if caches is not None and 'cacheId' in attrs:
        attrs['cacheId'] = caches[attrs['cacheId']]
    return (item.tag, tuple(sorted(attrs.items())), item.text, tuple(canonical(child, info, caches) for child in item))

old_z, old_shared, old_book, old_sheets = read(source)
new_z, new_shared, new_book, new_sheets = read(target)
old_info, new_info = style_info(old_z), style_info(new_z)
old_caches, new_caches = cache_info(old_z, old_book), cache_info(new_z, new_book)
checks = []
def check(name, passed): checks.append({'Name': name, 'Passed': bool(passed)})
check('Accepted source snapshot unchanged', hashlib.sha256(source.read_bytes()).hexdigest().upper() == report['AcceptedSourceSHA256'])
check('Upgraded workbook package intact', new_z.testzip() is None)
check('All worksheet names and order preserved', list(old_sheets) == list(new_sheets))
for name, sheet in old_sheets.items():
    check(f'{name}: all values formulas and resolved cell formats preserved', contents(sheet, old_shared, old_info) == contents(new_sheets[name], new_shared, new_info))
    old_cell_styles = {cell.attrib['r']: style_signature(cell.attrib.get('s', '0'), old_info) for cell in sheet.findall('.//s:sheetData/s:row/s:c', n)}
    new_cell_styles = {cell.attrib['r']: style_signature(cell.attrib.get('s', '0'), new_info) for cell in new_sheets[name].findall('.//s:sheetData/s:row/s:c', n)}
    check(f'{name}: formatting of populated and blank cells preserved', old_cell_styles == new_cell_styles)
    for element in ('cols', 'sheetProtection', 'dataValidations', 'conditionalFormatting', 'mergeCells'):
        check(f'{name}: {element} preserved', [canonical(x, old_info) for x in sheet.findall('s:' + element, n)] == [canonical(x, new_info) for x in new_sheets[name].findall('s:' + element, n)])
for prefix in ('xl/tables/', 'xl/pivotTables/', 'xl/pivotCache/', 'xl/drawings/', 'xl/media/'):
    if prefix in ('xl/tables/', 'xl/pivotTables/'):
        old_parts = {name: canonical(E.fromstring(old_z.read(name)), old_info, old_caches if prefix == 'xl/pivotTables/' else None) for name in old_z.namelist() if name.startswith(prefix)}
        new_parts = {name: canonical(E.fromstring(new_z.read(name)), new_info, new_caches if prefix == 'xl/pivotTables/' else None) for name in new_z.namelist() if name.startswith(prefix)}
        check(f'{prefix} definitions and resolved references preserved', old_parts == new_parts)
    else:
        old_parts = {name: old_z.read(name) for name in old_z.namelist() if name.startswith(prefix)}
        new_parts = {name: new_z.read(name) for name in new_z.namelist() if name.startswith(prefix)}
        check(f'{prefix} parts preserved byte-for-byte', old_parts == new_parts)
check('Workbook named ranges preserved', canonical(old_book.find('s:definedNames', n)) == canonical(new_book.find('s:definedNames', n)))
for section in ('numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellStyles', 'tableStyles'):
    check(f'Styles {section} definitions preserved', canonical(old_info['root'].find('s:' + section, n)) == canonical(new_info['root'].find('s:' + section, n)))
check('Cell formats preserved after duplicate-style deduplication', {style_signature(i, old_info) for i in range(len(old_info['xfs']))} == {style_signature(i, new_info) for i in range(len(new_info['xfs']))})
check('Differential formats preserved after reference renumbering', {canonical(item) for item in old_info['dxfs']} == {canonical(item) for item in new_info['dxfs']})
check('VBA project changed as expected', old_z.read('xl/vbaProject.bin') != new_z.read('xl/vbaProject.bin'))
result = {'Success': all(item['Passed'] for item in checks), 'Checks': checks, 'SourceSHA256': report['AcceptedSourceSHA256'], 'UpgradedSHA256': hashlib.sha256(target.read_bytes()).hexdigest().upper(), 'DataUploaded': False}
args.output.write_text(json.dumps(result, indent=2) + '\n')
print(json.dumps({'Success': result['Success'], 'Checks': len(checks), 'Failed': [item['Name'] for item in checks if not item['Passed']]}, indent=2))
raise SystemExit(0 if result['Success'] else 1)
