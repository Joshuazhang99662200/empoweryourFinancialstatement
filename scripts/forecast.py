#!/usr/bin/env python3
"""Fill a driver-based model, recalculate in Excel, and reconcile statements."""
import argparse
import copy
import hashlib
import json
import math
import os
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / 'assets' / 'model-template.xlsx'
TEMPLATE_SHA256 = '4526d24bdf04017b1e4d85462127dd4aa31ab32a780a10473a1a61a06e60955c'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
ET.register_namespace('', NS)
ET.register_namespace('r', REL)
Q = lambda tag: '{' + NS + '}' + tag
PL = '假设参数表（标的公司填报）-利润表'
BS = '假设参数表（标的公司填报）-资产负债表'
OUT_PL = '简式利润表推演'
OUT_BS = '简式资产负债表推演'
OUT_CF = '简式现金流量表推演（间接法）'
H_PL = '历史利润表（模型自动识别）'
H_BS = '历史资产负债表（模型自动识别）'
H_CF = '历史现金流量表（模型自动识别）'
MODES = {
    'manufacturing': [29, 30, 31, 33, 35],
    'technology': [40, 42, 44, 45, 47, 48, 50, 51],
    'services': [57, 58, 61],
    'resale': [66, 68, 70],
    'gross_margin': [75],
}
PL_COMMON = [5, 6, 8, 9, 11, 12, 83, 84, 86, 87, 89, 90, 96, 98, 99, 101, 102,
             104, 105, 106, 107, 109, 110, 111, 112, 113, 115, 116, 117,
             126, 127, 128, 129, 130, 132, 133, 134, 136, 137, 138, 139, 141, 142,
             149, 153, 166, 167, 168, 174, 175]
PL_ROWS = sorted(set(PL_COMMON + sum(MODES.values(), [])))
BS_ROWS = [9, 17, 26, 27, 28, 30, 31, 32, 39, 40, 41, 43, 44, 45,
           53, 54, 55, 57, 58, 59, 60, 74, 75, 76, 79, 80, 81, 84, 85, 86,
           89, 90, 93, 94, 108, 129, 132, 133, 142, 143, 144, 146, 148, 157, 185]
H_PL_ROWS = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 14, 15, 17]
H_ASSET_ROWS = [2, 3, 5, 6, 7, 9, 10, 11, 12, 14, 16, 17, 18, 19, 20, 21]
H_LIAB_ROWS = [2, 3, 5, 6, 7, 8, 9, 14, 15, 20, 21, 22]
H_CF_ROWS = [6, 7, 8, 10, 11, 12, 13, 17, 18, 19, 20, 21, 23, 24, 25, 26,
             30, 31, 32, 34, 35, 36, 39, 41]
H_GROUPS = {'pl': H_PL_ROWS, 'assets': H_ASSET_ROWS, 'liabilities': H_LIAB_ROWS, 'cf': H_CF_ROWS}
COLS = 'CDEFGH'
RATES_PL = {51, 68, 75, 96, 149, 153, 174, 175}
RATES_BS = {75, 80, 85, 157}


def dump(path, obj):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, ensure_ascii=False, indent=2, allow_nan=False), encoding='utf-8')


def colnum(address):
    n = 0
    for letter in re.match('[A-Z]+', address).group():
        n = n * 26 + ord(letter) - 64
    return n


def letters(number):
    result = ''
    while number:
        number, rem = divmod(number - 1, 26)
        result = chr(65 + rem) + result
    return result


def translate_formula(expression, origin, destination):
    dc = colnum(destination) - colnum(origin)
    dr = int(re.search(r'\d+', destination).group()) - int(re.search(r'\d+', origin).group())
    def replace(match):
        ca, column, ra, row = match.groups()
        shifted_col = colnum(column + '1') + (0 if ca else dc)
        shifted_row = int(row) + (0 if ra else dr)
        if shifted_col < 1 or shifted_row < 1:
            raise ValueError('共享公式相对引用越界')
        return ca + letters(shifted_col) + ra + str(shifted_row)
    parts = re.split(r'("(?:[^"]|"")*"|\'(?:[^\']|\'\')*\')', expression)
    for i in range(0, len(parts), 2):
        parts[i] = re.sub(r'(?<![A-Za-z0-9_])(\$?)([A-Z]{1,3})(\$?)([0-9]+)(?![A-Za-z0-9_])', replace, parts[i])
    return ''.join(parts)


class Package:
    def __init__(self, path):
        self.path = Path(path)
        with zipfile.ZipFile(path) as z:
            self.infos = z.infolist()
            self.files = {i.filename: z.read(i.filename) for i in self.infos}
        rels = ET.fromstring(self.files['xl/_rels/workbook.xml.rels'])
        targets = {r.attrib['Id']: r.attrib['Target'] for r in rels}
        self.book = ET.fromstring(self.files['xl/workbook.xml'])
        self.styles = ET.fromstring(self.files['xl/styles.xml'])
        self.style_cache = {}
        self.styles_changed = False
        self.paths = {}
        for s in self.book.find(Q('sheets')):
            target = targets[s.attrib['{' + REL + '}id']]
            self.paths[s.attrib['name']] = target.lstrip('/') if target.startswith('/') else 'xl/' + target
        self.sheets = {n: ET.fromstring(self.files[p]) for n, p in self.paths.items()}
        # A shared master may be replaced by an input or patched formula. Expand
        # its followers first so partial edits cannot leave orphan shared ranges.
        self.expanded_shared_formulas = 0
        for sheet in self.sheets.values():
            masters = {}
            for cell in sheet.findall('.//' + Q('c')):
                formula = cell.find(Q('f'))
                if formula is not None and formula.get('t') == 'shared' and formula.text:
                    masters[formula.get('si')] = (cell.get('r'), formula.text)
            for cell in sheet.findall('.//' + Q('c')):
                formula = cell.find(Q('f'))
                if formula is not None and formula.get('t') == 'shared':
                    master = masters.get(formula.get('si'))
                    if master is None:
                        raise ValueError('原文件存在缺失主公式的共享公式')
                    formula.text = translate_formula(master[1], master[0], cell.get('r'))
                    formula.attrib.clear()
                    self.expanded_shared_formulas += 1
        self.shared = []
        if 'xl/sharedStrings.xml' in self.files:
            ss = ET.fromstring(self.files['xl/sharedStrings.xml'])
            self.shared = [''.join(x.itertext()) for x in ss.findall(Q('si'))]
        self.changes = []

    def cell(self, sheet, address, create=False):
        data = self.sheets[sheet].find(Q('sheetData'))
        row_number = int(re.search(r'\d+', address).group())
        row = data.find(f"{Q('row')}[@r='{row_number}']")
        if row is None and create:
            row = ET.Element(Q('row'), {'r': str(row_number)})
            index = next((i for i, x in enumerate(data) if int(x.attrib['r']) > row_number), len(data))
            data.insert(index, row)
        if row is None:
            return None
        cell = row.find(f"{Q('c')}[@r='{address}']")
        if cell is None and create:
            cell = ET.Element(Q('c'), {'r': address})
            index = next((i for i, x in enumerate(row) if colnum(x.attrib['r']) > colnum(address)), len(row))
            if len(row) and 's' in row[max(0, index - 1)].attrib:
                cell.set('s', row[max(0, index - 1)].attrib['s'])
            row.insert(index, cell)
        return cell

    def value(self, sheet, address, formula=False):
        cell = self.cell(sheet, address)
        if cell is None:
            return None
        f = cell.find(Q('f'))
        if formula and f is not None:
            return '=' + (f.text or '')
        typ = cell.get('t')
        if typ == 'inlineStr':
            return ''.join(cell.find(Q('is')).itertext())
        value = cell.find(Q('v'))
        if value is None:
            return None
        text = value.text or ''
        if typ == 's':
            return self.shared[int(text)]
        if typ in ('str', 'e'):
            return text
        if typ == 'b':
            return text == '1'
        try:
            return float(text) if text else None
        except ValueError:
            return text

    def put(self, sheet, address, value, reason='三表联动及原公式修正'):
        before = self.value(sheet, address, formula=True)
        if before == value:
            return
        cell = self.cell(sheet, address, True)
        for tag in ('f', 'v', 'is'):
            for child in list(cell.findall(Q(tag))):
                cell.remove(child)
        cell.attrib.pop('t', None)
        if isinstance(value, str) and value.startswith('='):
            ET.SubElement(cell, Q('f')).text = value[1:]
        elif isinstance(value, str):
            cell.set('t', 'inlineStr')
            ET.SubElement(ET.SubElement(cell, Q('is')), Q('t')).text = value
        elif value is not None:
            ET.SubElement(cell, Q('v')).text = str(value)
        self.changes.append({'sheet': sheet, 'cell': address, 'before': before, 'after': value, 'reason': reason})

    def format(self, sheet, address, number_format=None, black_left=False):
        cell = self.cell(sheet, address, True)
        old = int(cell.get('s', '0'))
        key = (old, number_format, black_left)
        xfs = self.styles.find(Q('cellXfs'))
        if key not in self.style_cache:
            style = copy.deepcopy(xfs[old])
            if number_format is not None:
                style.set('numFmtId', str(number_format))
                style.set('applyNumberFormat', '1')
            if black_left:
                fonts = self.styles.find(Q('fonts'))
                font = copy.deepcopy(fonts[int(style.get('fontId', '0'))])
                for color in list(font.findall(Q('color'))):
                    font.remove(color)
                ET.SubElement(font, Q('color'), {'rgb': 'FF000000'})
                style.set('fontId', str(len(fonts)))
                style.set('applyFont', '1')
                fonts.append(font)
                fonts.set('count', str(len(fonts)))
                alignment = style.find(Q('alignment'))
                if alignment is None:
                    alignment = ET.SubElement(style, Q('alignment'))
                alignment.set('horizontal', 'left')
                style.set('applyAlignment', '1')
            self.style_cache[key] = len(xfs)
            xfs.append(style)
            xfs.set('count', str(len(xfs)))
        cell.set('s', str(self.style_cache[key]))
        self.styles_changed = True

    @staticmethod
    def serialize(element, original):
        # Keep namespace declarations referenced by mc:Ignorable on original Office XML.
        text = ET.tostring(element, encoding='unicode')
        root_end = text.index('>')
        root_text = text[:root_end]
        for prefix, uri in re.findall(r'xmlns(?::([\w]+))?="([^"]+)"', original.decode('utf-8')):
            attr = 'xmlns' + (':' + prefix if prefix else '')
            if not re.search(r'\b' + re.escape(attr) + '=', root_text):
                root_text += ' ' + attr + '="' + uri + '"'
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + root_text + text[root_end:]).encode('utf-8')

    def save(self, path):
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        changed_sheets = {c['sheet'] for c in self.changes}
        for name in changed_sheets:
            sheet = self.sheets[name]
            cells = sheet.findall('.//' + Q('c'))
            maxrow = max(int(re.search(r'\d+', c.attrib['r']).group()) for c in cells)
            maxcol = max(colnum(c.attrib['r']) for c in cells)
            dim = sheet.find(Q('dimension'))
            if dim is not None:
                dim.set('ref', f'A1:{chr(64 + maxcol)}{maxrow}')
            part = self.paths[name]
            self.files[part] = self.serialize(sheet, self.files[part])
        calc = self.book.find(Q('calcPr'))
        if calc is None:
            calc = ET.SubElement(self.book, Q('calcPr'))
        calc.attrib.update({'calcMode': 'auto', 'fullCalcOnLoad': '1', 'forceFullCalc': '1', 'iterate': '0'})
        self.files['xl/workbook.xml'] = self.serialize(self.book, self.files['xl/workbook.xml'])
        if self.styles_changed:
            self.files['xl/styles.xml'] = self.serialize(self.styles, self.files['xl/styles.xml'])
        with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
            for info in self.infos:
                # Original files are byte-preserved unless deliberately touched.
                z.writestr(info, self.files[info.filename])


def catalog():
    p = Package(TEMPLATE)
    result = {}
    for group, sheet, rows, labelcol, unitcol in [
        ('pl', PL, PL_ROWS, 'A', 'B'), ('bs', BS, BS_ROWS, 'A', 'B'),
        ('history_pl', H_PL, H_PL_ROWS, 'A', 'B'),
        ('history_assets', H_BS, H_ASSET_ROWS, 'A', 'B'),
        ('history_liabilities', H_BS, H_LIAB_ROWS, 'F', 'G'),
        ('history_cf', H_CF, H_CF_ROWS, 'A', None),
    ]:
        result[group] = {str(r): {'label': p.value(sheet, labelcol + str(r)),
                                   'unit': p.value(sheet, unitcol + str(r)) if unitcol else '万元（写入时统一）'} for r in rows}
    return result


def make_form(base, years):
    if not 1 <= years <= 5:
        raise ValueError('预测年数需为 1 至 5')
    return {
        'company': None, 'purpose': 'company_forecast', 'base_year': base, 'baseline_kind': None,
        'cost_links': {'manufacturing': 'A', 'technology': 'B', 'services': 'C', 'resale': None, 'gross_margin': None},
        'working_capital': {'receivables': True, 'inventory': True, 'payables': True},
        'other_balances_policy': None,
        'zero_rows': {'pl': [], 'bs': []},
        'history_zero_rows': {k: [] for k in H_GROUPS},
        'history': [{'year': y, 'source': None, **{k: {str(r): None for r in rows} for k, rows in H_GROUPS.items()}} for y in range(base - 2, base + 1)],
        'forecast': [{'year': y, 'source': None, 'pl': {str(r): None for r in PL_ROWS},
                      'bs': {str(r): None for r in BS_ROWS}} for y in range(base + 1, base + years + 1)],
        'field_catalog': catalog(),
    }


def number(value, label):
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
        raise ValueError(f'{label}: 缺失或不是有限数值（缺失不能当作 0）')
    return value


def resolve(item, group, row, zeros):
    values = item.get(group, {})
    key = str(row)
    if key in values:
        return number(values[key], f'{item["year"]}.{group}.{row}')
    if row in {int(x) for x in zeros.get(group, [])}:
        return 0
    raise ValueError(f'{item["year"]}.{group}.{row}: 缺失参数；不适用项目需明确列入 zero_rows')


def validate(data):
    data = copy.deepcopy(data)
    data.setdefault('baseline_kind', 'historical_actual')
    if data['baseline_kind'] not in ('historical_actual', 'opening_plan'):
        raise ValueError('baseline_kind 需明确为 historical_actual（历史实际）或 opening_plan（期初计划）')
    base = data.get('base_year')
    if isinstance(base, bool) or not isinstance(base, int) or not 1900 <= base <= 2200:
        raise ValueError('base_year 需为有效整数年份')
    if not isinstance(data.get('company'), str) or not data['company'].strip():
        raise ValueError('company 缺失')
    if data.get('purpose') not in ('illustrative', 'company_forecast'):
        raise ValueError('purpose 需为 illustrative 或 company_forecast')
    if data.get('other_balances_policy') != 'carry_forward':
        raise ValueError('需要明确 other_balances_policy=carry_forward；其他资产负债项目默认不新增变动')
    links = data.get('cost_links', {})
    if set(links) != set(MODES):
        raise ValueError('cost_links 需列明五种原模型成本模式（停用填 null）')
    enabled_products = [x for x in links.values() if x is not None]
    if any(x not in ('A', 'B', 'C') for x in enabled_products):
        raise ValueError('成本模式关联产品只能为 A、B、C 或 null')
    if len(set(enabled_products)) != len(enabled_products):
        raise ValueError('同一产品重复关联成本模式，可能重复计算成本')
    working = data.get('working_capital', {})
    if set(working) != {'receivables', 'inventory', 'payables'} or any(type(x) is not bool for x in working.values()):
        raise ValueError('working_capital 需明确应收、存货和应付是否启用')
    forecasts = data.get('forecast', [])
    if not 1 <= len(forecasts) <= 5 or [x.get('year') for x in forecasts] != list(range(base + 1, base + 1 + len(forecasts))):
        raise ValueError('forecast 需为基年之后连续 1 至 5 年')
    for item in forecasts:
        if not item.get('source'):
            raise ValueError(f'{item["year"]}.source 需说明材料来源或经确认的假设')
        for group, allowed in [('pl', PL_ROWS), ('bs', BS_ROWS)]:
            if any(str(x) not in {str(r) for r in allowed} for x in item.get(group, {})):
                raise ValueError(f'{item["year"]}.{group}: 存在目录之外的参数行，不允许覆盖公式')
        active_mode_rows = sum((MODES[m] for m, product in links.items() if product), [])
        for group, rows in [('pl', PL_ROWS), ('bs', BS_ROWS)]:
            normalized = {}
            for row in rows:
                if group == 'pl' and row not in PL_COMMON and row not in active_mode_rows:
                    val = 0
                    if str(row) in item.get(group, {}) and item[group][str(row)] not in (0, None):
                        raise ValueError(f'{item["year"]}.pl.{row}: 停用成本模式不能有非零参数')
                elif group == 'bs' and row in (9, 17, 108) and not working[{9: 'receivables', 17: 'inventory', 108: 'payables'}[row]]:
                    val = 0
                else:
                    val = resolve(item, group, row, data.get('zero_rows', {}))
                if val < 0 and not (group == 'bs' and row in (54, 55)):
                    raise ValueError(f'{item["year"]}.{group}.{row}: 此参数不能为负数')
                if row in (RATES_PL if group == 'pl' else RATES_BS) and not 0 <= val <= 1:
                    raise ValueError(f'{item["year"]}.{group}.{row}: 比率用 0 到 1 的小数')
                normalized[str(row)] = val
            item[group] = normalized
        for product, qrow in [('A', 5), ('B', 8), ('C', 11)]:
            if item['pl'][str(qrow)] > 0 and product not in enabled_products:
                raise ValueError(f'{item["year"]}: 产品 {product} 有交付数量但没有关联成本模式（免费产品仍有成本）')
        for row, enabled in [(9, working['receivables']), (17, working['inventory']), (108, working['payables'])]:
            if enabled and item['bs'][str(row)] <= 0:
                raise ValueError(f'{item["year"]}.bs.{row}: 启用周转预测时周转率必须大于 0')
        for basis, life in [(74, 76), (79, 81), (84, 86), (89, 90), (93, 94)]:
            if item['bs'][str(basis)] > 0 and item['bs'][str(life)] <= 0:
                raise ValueError(f'{item["year"]}.bs.{life}: 有折旧/摊销基数时年限必须大于 0')
        if item['pl']['166'] != 0:
            raise ValueError(f'{item["year"]}.pl.166: 减值需要指定对应资产及滚动；默认模型仅支持 bs.59 的长期股权投资减值')
        depreciation = sum(item['bs'][str(b)] * (1 - item['bs'][str(r)]) / item['bs'][str(l)]
                           for b, r, l in [(74, 75, 76), (79, 80, 81), (84, 85, 86)] if item['bs'][str(b)])
        amortization = sum(item['bs'][str(b)] / item['bs'][str(l)] for b, l in [(89, 90), (93, 94)] if item['bs'][str(b)])
        allocated = sum(item['pl'][str(r)] for r in [115, 116, 117, 141, 142])
        if allocated > depreciation + amortization + 1e-6:
            raise ValueError(f'{item["year"]}: 分配至管理、研发费用的非现金费用超过 D&A 总额，需明确对应资产并扩展模型')
    history = data.get('history', [])
    years = [x.get('year') for x in history]
    if len(set(years)) != len(years) or base not in years or any(y not in range(base - 2, base + 1) for y in years):
        raise ValueError('history 需包含基年，可补充此前两年，不允许年份重复')
    for item in history:
        if not item.get('source'):
            raise ValueError(f'{item["year"]}.source 缺失')
        for group, rows in H_GROUPS.items():
            if group == 'cf' and not item.get('cf'):
                continue
            if any(str(x) not in {str(r) for r in rows} for x in item.get(group, {})):
                raise ValueError(f'{item["year"]}.{group}: 不支持的历史报表行')
            item[group] = {str(r): resolve(item, group, r, data.get('history_zero_rows', {})) for r in rows}
        a, l = item['assets'], item['liabilities']
        assets = sum(a[str(r)] for r in [2, 3, 5, 6, 7, 9, 10, 11, 12, 14, 18, 19, 20, 21]) + a['16'] - a['17']
        liabilities_equity = sum(l[str(r)] for r in H_LIAB_ROWS)
        if abs(assets - liabilities_equity) > 1e-6:
            raise ValueError(f'{item["year"]}: 历史资产负债表不平衡，差额 {assets - liabilities_equity:.8f} 万元')
        if a['17'] > a['16']:
            raise ValueError(f'{item["year"]}: 累计折旧大于固定资产原值')
    return data


def ref(sheet, address):
    return "'" + sheet.replace("'", "''") + "'!" + address


def prepare(data, output):
    data = validate(data)
    output = Path(output).resolve()
    if output == TEMPLATE.resolve():
        raise ValueError('不得覆盖原始模板')
    actual_hash = hashlib.sha256(TEMPLATE.read_bytes()).hexdigest()
    if actual_hash != TEMPLATE_SHA256:
        raise ValueError('原始模板哈希不匹配；需重新核查版本和参数映射')
    if output.exists():
        raise ValueError('输出文件已存在；请选择新文件名，避免覆盖已交付预测')
    p = Package(TEMPLATE)
    f = lambda sheet, cell, expr: p.put(sheet, cell, '=' + expr)
    n = len(data['forecast'])
    base = data['base_year']
    for name in p.sheets:
        for cell in list(p.sheets[name].findall('.//' + Q('c'))):
            addr = cell.attrib['r']
            value = p.value(name, addr, formula=True)
            if isinstance(value, str) and re.fullmatch(r'20X[4-9]', value):
                p.put(name, addr, base + int(value[-1]) - 4, '年份标签')
    for item in data['history']:
        offset = item['year'] - base + 2
        ac = 'CDE'[offset]
        lc = 'HIJ'[offset]
        cc = 'BCD'[offset]
        for group, sheet, col in [('pl', H_PL, ac), ('assets', H_BS, ac), ('liabilities', H_BS, lc), ('cf', H_CF, cc)]:
            for row, value in item.get(group, {}).items():
                p.put(sheet, col + row, value, '历史材料：' + item['source'])
    for i, y in enumerate(range(base - 2, base + 1)):
        p.put(H_PL, 'CDE'[i] + '1', y, '年份标签')
        p.put(H_BS, 'CDE'[i] + '1', y, '年份标签')
        p.put(H_BS, 'HIJ'[i] + '1', y, '年份标签')
        p.put(H_CF, 'BCD'[i] + '4', y, '年份标签')
    # A single monetary basis for all three statements and historical sheets.
    p.put(H_CF, 'D3', '单位：万元')
    for sheet in (H_PL, OUT_PL):
        p.put(sheet, 'B1', '单位：万元')
    # Historical totals and ratios: signs and undefined ratios are explicit.
    for c in 'CDE':
        for row, expr in {13: f'{c}2-SUM({c}3:{c}9)+SUM({c}10:{c}12)',
                          16: f'{c}13+{c}14-{c}15', 18: f'{c}16-{c}17',
                          21: f'IF({c}2=0,"",({c}2-{c}3)/{c}2)',
                          22: f'IF({c}2=0,"",{c}18/{c}2)',
                          23: f'IF({c}2=0,"",{c}5/{c}2)',
                          24: f'IF({c}2=0,"",{c}6/{c}2)',
                          25: f'IF({c}2=0,"",{c}7/{c}2)'}.items():
            f(H_PL, c + str(row), expr)
        for row, expr in {15: f'{c}16-{c}17', 13: f'SUM({c}2:{c}3,{c}5:{c}7,{c}9:{c}12)',
                          22: f'SUM({c}14:{c}15,{c}18:{c}21)', 23: f'{c}22',
                          24: f'{c}13+{c}23'}.items():
            f(H_BS, c + str(row), expr)
    for c in 'HIJ':
        for row, expr in {13: f'SUM({c}2:{c}3,{c}5:{c}9)', 17: f'SUM({c}14:{c}15)',
                          19: f'{c}13+{c}17', 23: f'SUM({c}20:{c}22)', 24: f'{c}19+{c}23'}.items():
            f(H_BS, c + str(row), expr)
    for c in 'BCD':
        for row, expr in {9: f'SUM({c}6:{c}8)', 14: f'SUM({c}10:{c}13)', 15: f'{c}9-{c}14',
                          22: f'SUM({c}17:{c}21)', 27: f'SUM({c}23:{c}26)', 28: f'{c}22-{c}27',
                          33: f'SUM({c}30:{c}32)', 37: f'SUM({c}34:{c}36)', 38: f'{c}33-{c}37',
                          40: f'SUM({c}15,{c}28,{c}38,{c}39)', 42: f'{c}40+{c}41'}.items():
            f(H_CF, c + str(row), expr)
    # Relabel the original simplified balance sheet's unused detail rows.
    for r in [2, 3, 5, 6, 7, 9, 10, 11, 12, 14, 15, 16, 17, 18, 19, 20, 21, 23, 24]:
        p.put(OUT_BS, 'A' + str(r), p.value(H_BS, 'A' + str(r)))
    for r in H_LIAB_ROWS + [13, 17, 19, 23, 24]:
        p.put(OUT_BS, 'I' + str(r), p.value(H_BS, 'F' + str(r)))
    p.put(OUT_BS, 'A13', '流动资产合计')
    p.put(OUT_BS, 'B13', '万元')
    # The original simplified BS placed inventory on row 8. The completed
    # statement uses the historical template's row 10; remove the old duplicate.
    for c in 'ABCDEFGH':
        p.put(OUT_BS, c + '8', None, '移除旧存货展示行，统一到历史报表对应行 10')
    p.put(OUT_CF, 'A20', '筹资性现金流（含经营性短期借款）')
    p.put(OUT_CF, 'A21', '取得借款（长期及短期）')
    p.put(OUT_CF, 'A22', '偿还借款（长期及短期）')
    p.put(OUT_CF, 'A23', '新增股权融资及 ESOP 行权')
    for r, label in {28: '现金净增加额', 29: '期初现金余额', 30: '期末现金余额', 31: '其中：短期借款净变动'}.items():
        p.put(OUT_CF, 'A' + str(r), label)
    p.put(BS, 'A139', '期初实收资本及资本公积')
    p.put(BS, 'A149', '股本注销（权益内转列，不重复减少权益）')
    p.put(BS, 'A151', '期末实收资本及资本公积')
    p.put(BS, 'A204', '期末短期借款余额')
    p.put(BS, 'B9', '次/年')
    p.put(BS, 'B17', '次/年')
    p.put(BS, 'B108', '次/年')
    # Replace the empty instruction page with an actionable handoff.
    for r, text in enumerate([
        '参数驱动三表财务预测',
        '公司：' + data['company'],
        '用途：' + ('纯示例数据，仅用于演示与测试' if data['purpose'] == 'illustrative' else '公司财务预测'),
        '金额统一万元；单价、单位材料和人工时薪为元，收入和制造成本公式换算一次。',
        '预测期：' + str(base + 1) + '—' + str(base + n),
        '填写参数后由 Microsoft Excel 重算；原模板保存在 Skill 资产目录，不覆盖。',
        '先看简式利润表、资产负债表和现金流量表；audit.json 通过后才作为完整预测交付。',
        '沿用平均余额周转率；利息按期初借款；其余资产负债按已明确选择的 carry_forward。',
        '资本性支出先用长期授信覆盖，缺口由股权融资补足；短借覆盖最低现金缺口。',
        '新增股权融资及 ESOP 先列资本公积；准确股本拆分需要公司另行提供。',
        '损失年度所得税取零；不建递延所得税和亏损结转。复杂交易需扩展模型。',
        '修改记录见同名 changes.json；输入事实、预测假设和不适用零值均来自输入文件。',
        '基准口径：' + ('开业前期初计划，非历史实际' if data['baseline_kind'] == 'opening_plan' else '历史实际报表'),
    ], 1):
        p.put('填写说明', 'A' + str(r), text, '模型填写说明')
    # Base-year statements always show actuals; assumption base cells reconcile to actuals.
    actual = next(x for x in data['history'] if x['year'] == base)
    for r in range(2, 26):
        if p.value(H_PL, 'A' + str(r)) is not None:
            f(OUT_PL, 'C' + str(r), ref(H_PL, 'E' + str(r)))
    for r in [2, 3, 5, 6, 7, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 23, 24]:
        f(OUT_BS, 'C' + str(r), ref(H_BS, 'E' + str(r)))
    for r in H_LIAB_ROWS + [13, 17, 19, 23, 24]:
        f(OUT_BS, 'K' + str(r), ref(H_BS, 'J' + str(r)))
    base_bs = {8: ref(H_PL, 'E2'), 10: f'SUM({ref(H_BS,"D5:D6")})',
               11: f'SUM({ref(H_BS,"E5:E6")})', 16: ref(H_PL, 'E3'),
               18: ref(H_BS, 'D10'), 19: ref(H_BS, 'E10'), 24: ref(H_BS, 'D15'),
               36: ref(H_BS, 'E15'), 37: ref(H_BS, 'D19'), 49: ref(H_BS, 'E19'),
               51: ref(H_BS, 'D14'), 63: ref(H_BS, 'E14'), 107: ref(H_PL, 'E3'),
               109: ref(H_BS, 'I3'), 110: ref(H_BS, 'J3'), 116: ref(H_BS, 'J5'),
               123: ref(H_BS, 'J6'), 127: ref(H_BS, 'I14'), 135: ref(H_BS, 'J14'),
               139: f'SUM({ref(H_BS,"I20:I21")})', 151: f'SUM({ref(H_BS,"J20:J21")})',
               155: ref(H_BS, 'I22'), 156: ref(H_PL, 'E18'), 160: ref(H_BS, 'J22'),
               190: ref(H_BS, 'D2'), 197: ref(H_BS, 'E2'), 201: ref(H_BS, 'I2'),
               204: ref(H_BS, 'J2')}
    for r, expr in base_bs.items():
        f(BS, 'C' + str(r), expr)
    for r, numerator, opening, closing in [(9, 8, 10, 11), (17, 16, 18, 19), (108, 107, 109, 110)]:
        f(BS, 'C' + str(r), f'IF(SUM(C{opening},C{closing})=0,"",C{numerator}/AVERAGE(C{opening},C{closing}))')
    for r in (3, 19):
        f(PL, 'C' + str(r), ref(H_PL, 'E' + ('2' if r == 3 else '3')))
    # Remove known orphan invalid references and unsafe denominator formulas in the base schedule.
    for r in (77, 82, 87, 91, 95):
        p.put(BS, 'C' + str(r), 0, '基年折旧明细未提供，不以空值计算预测')
    f(BS, 'C56', 'SUM(C58:C60)')
    for r in (191, 192, 193):
        p.put(BS, 'C' + str(r), 0)
    p.put(PL, 'C198', 0)
    p.put(PL, 'C199', 0)
    if actual.get('cf'):
        for row, expr in {8: ref(H_CF, 'D15'), 17: ref(H_CF, 'D28'), 26: ref(H_CF, 'D38'),
                          28: ref(H_CF, 'D40'), 29: ref(H_CF, 'D41'), 30: ref(H_CF, 'D42'),
                          31: ref(H_BS, 'J2') + '-' + ref(H_BS, 'I2')}.items():
            f(OUT_CF, 'C' + str(row), expr)
    else:
        for row in [3, 4, 5, 6, 7, 8, 13, 14, 15, 16, 17, 21, 22, 23, 24, 25, 26, 28, 29, 30, 31]:
            p.put(OUT_CF, 'C' + str(row), None, '历史现金流未提供，保持缺失')
    # The historical input is a direct-method CF. Do not invent indirect-method
    # components from base-year forecasting assumptions; show sourced totals only.
    for row in [3, 4, 5, 6, 7, 13, 14, 15, 16, 21, 22, 23, 24, 25]:
        p.put(OUT_CF, 'C' + str(row), None, '历史现金流仅列已提供的实际汇总，不伪造间接法拆分')
    # Base-year operating balances feed the first forecast's cash-flow changes.
    for r, expr in {165: 'C11', 166: 'C19', 167: 'SUM(C165:C166)', 169: 'C110',
                    170: 'C116', 171: 'C123', 172: 'SUM(C169:C171)'}.items():
        f(BS, 'C' + str(r), expr)
    qrows = {'A': 5, 'B': 8, 'C': 11}
    revenue_rows = {'A': 4, 'B': 7, 'C': 10}
    active = data['cost_links']
    for index, item in enumerate(data['forecast'], 1):
        c, prev, lc, lp = COLS[index], COLS[index - 1], 'KLMNOP'[index], 'KLMNOP'[index - 1]
        for group, sheet in [('pl', PL), ('bs', BS)]:
            for r, val in item[group].items():
                p.put(sheet, c + r, val, '填参：' + item['source'])
        P = lambda r: ref(PL, c + str(r))
        B = lambda r: ref(BS, c + str(r))
        FP = lambda r, expr: f(PL, c + str(r), expr)
        FB = lambda r, expr: f(BS, c + str(r), expr)
        FPL = lambda r, expr: f(OUT_PL, c + str(r), expr)
        FCF = lambda r, expr: f(OUT_CF, c + str(r), expr)
        for qr, rr in [(5, 4), (8, 7), (11, 10)]:
            FP(rr, f'{c}{qr}*{c}{qr+1}/10000')
        FP(3, f'SUM({c}4,{c}7,{c}10)')
        # Each original cost schedule is connected to at most one product.
        for mode, rows in MODES.items():
            product = active[mode]
            qr = qrows.get(product, 5)
            rr = revenue_rows.get(product, 4)
            if mode == 'manufacturing':
                exprs = {32: f'{c}30*{c}{qr}*{c}31/10000',
                         34: f'({c}29+{c}33)*{c}{qr}/10000+{c}32', 28: f'SUM({c}34:{c}35)'}
            elif mode == 'technology':
                exprs = {41: f'{c}40*{c}{qr}', 43: f'{c}42*{c}{qr}', 46: f'{c}44*{c}{qr}*{c}45',
                         49: f'{c}47*{c}48', 52: f'{c}51*{c}{rr}',
                         39: f'SUM({c}41,{c}43,{c}46,{c}49:{c}50,{c}52)'}
            elif mode == 'services':
                exprs = {59: f'{c}57*{c}{qr}', 60: f'{c}59*{c}58', 56: f'SUM({c}60:{c}61)'}
            elif mode == 'resale':
                exprs = {67: f'{c}66*{c}{qr}', 69: f'{c}68*{c}{rr}', 65: f'SUM({c}67,{c}69:{c}70)'}
            else:
                exprs = {76: f'(1-{c}75)*{c}{rr}', 74: f'{c}76'}
            for r, expr in exprs.items():
                FP(r, expr if product else '0')
        for r, total in [(20, 28), (21, 39), (22, 56), (23, 65), (24, 74)]:
            FP(r, c + str(total))
        FP(19, f'SUM({c}20:{c}24)')
        FP(95, f'SUM({c}103,{c}119)')
        FP(100, f'{c}83*{c}99')
        FP(114, f'SUM({c}104:{c}106,{c}108:{c}113)')
        FP(143, '0')  # Capitalized R&D requires a separate capitalization policy.
        FP(148, B(201)); FP(152, B(127))
        for r, expr in {150: f'{c}148*{c}149', 154: f'{c}152*{c}153', 156: f'SUM({c}150,{c}154)',
                        159: f'SUM({c}82,{c}103)', 160: f'SUM({c}85,{c}119)',
                        161: f'SUM({c}88,{c}124)', 162: f'{c}156'}.items():
            FP(r, expr)
        FB(8, P(3)); FB(16, ref(OUT_PL, c + '3')); FB(107, ref(OUT_PL, c + '3'))
        FB(10, prev + '11'); FB(18, prev + '19'); FB(109, prev + '110')
        for row, opening, amount, turns, enabled in [
            (11, 10, 8, 9, data['working_capital']['receivables']),
            (19, 18, 16, 17, data['working_capital']['inventory']),
            (110, 109, 107, 108, data['working_capital']['payables']),
        ]:
            FB(row, f'2*{c}{amount}/{c}{turns}-{c}{opening}' if enabled else '0')
        for basis, residual, life, amount in [(74, 75, 76, 77), (79, 80, 81, 82), (84, 85, 86, 87)]:
            FB(amount, f'IF({c}{basis}=0,0,{c}{basis}*(1-{c}{residual})/{c}{life})')
        for basis, life, amount in [(89, 90, 91), (93, 94, 95)]:
            FB(amount, f'IF({c}{basis}=0,0,{c}{basis}/{c}{life})')
        FB(35, c + '97'); FB(48, c + '98')
        for r, expr in {
            24: prev + '36', 34: f'{c}30-{c}33', 37: prev + '49', 47: f'{c}43-{c}46',
            51: prev + '63', 56: f'SUM({c}58:{c}60)', 61: c + '58', 62: f'{c}57-{c}58',
            63: f'{c}51+{c}52-{c}56', 114: P(81), 115: '12', 116: f'{c}114/{c}115',
            120: ref(OUT_PL, c + '4'), 121: ref(OUT_PL, c + '17'), 122: '12',
            123: f'SUM({c}120:{c}121)/{c}122', 127: prev + '135', 128: f'SUM({c}25,{c}38)',
            130: f'MAX(0,{c}129-{c}127+{c}132+{c}133)',
            131: f'MIN({c}128,{c}130)', 134: f'SUM({c}132:{c}133)',
            135: f'{c}127+{c}131-{c}134', 139: prev + '151', 140: f'MAX(0,{c}128-{c}131)',
            141: f'SUM({c}142:{c}144)', 145: f'{c}140+{c}141', 147: f'SUM({c}145:{c}146)',
            149: '0', 150: c + '148', 151: f'{c}139+{c}147-{c}150',
            155: prev + '160', 156: ref(OUT_PL, c + '18'), 158: f'MAX(0,{c}156)*{c}157',
            159: f'{c}156-{c}158', 160: f'{c}155+{c}159',
            165: c + '11', 166: c + '19', 167: f'SUM({c}165:{c}166)',
            168: f'{c}167-{prev}167', 169: c + '110', 170: c + '116', 171: c + '123',
            172: f'SUM({c}169:{c}171)', 173: f'{c}172-{prev}172', 174: f'{c}173-{c}168',
            178: f'AVERAGE({c}109:{c}110)', 179: c + '108', 180: '12',
            181: f'{c}107/12', 182: c + '116', 183: c + '123', 184: P(154) + '/12',
            186: f'SUM({c}181:{c}184)*{c}185', 190: prev + '197',
            191: ref(OUT_CF, c + '8'), 192: ref(OUT_CF, c + '17'),
            193: f'{c}131-{c}134+{c}145+{c}146-{c}148-{c}158',
            194: f'SUM({c}191:{c}193)', 195: f'{c}190+{c}194', 196: f'{c}186-{c}195',
            197: f'{c}195+{c}202-{c}203', 201: prev + '204',
            202: f'MAX(0,{c}196)', 203: f'MIN({c}201,MAX(0,-{c}196))',
            204: f'{c}201+{c}202-{c}203',
        }.items():
            FB(r, expr)
        # Completed income statement: depreciation included once in COGS.
        for r, expr in {
            2: P(3), 3: P(19) + '+' + B(99) + '-' + P(118) + '-' + P(140), 4: f'{c}2*{P(174)}',
            5: P(159), 6: P(160), 7: P(161), 8: P(162), 9: P(166) + '+' + B(59),
            10: '0', 11: B(54) + '+' + B(55), 12: B(34) + '+' + B(47) + '+' + B(62),
            13: f'{c}2-SUM({c}3:{c}9)+SUM({c}10:{c}12)',
            14: P(167), 15: P(168), 16: f'{c}13+{c}14-{c}15',
            17: f'MAX(0,{c}16)*{P(175)}', 18: f'{c}16-{c}17',
            21: f'IF({c}2=0,"",({c}2-{c}3)/{c}2)', 22: f'IF({c}2=0,"",{c}18/{c}2)',
            23: f'IF({c}2=0,"",{c}5/{c}2)', 24: f'IF({c}2=0,"",{c}6/{c}2)',
            25: f'IF({c}2=0,"",{c}7/{c}2)',
        }.items():
            FPL(r, expr)
        # Complete the BS's carried balances and stock roll-forwards.
        for r in [3, 7, 9, 11, 12, 18, 20, 21]:
            f(OUT_BS, c + str(r), prev + str(r))
        for r in [7, 8, 9, 15, 20]:
            f(OUT_BS, lc + str(r), lp + str(r))
        for r, expr in {
            2: B(197), 5: '0', 6: B(11), 10: B(19), 14: B(63),
            16: f'{prev}16+{B(25)}-{B(31)}', 17: f'{prev}17+{B(35)}-{B(32)}',
            15: f'{c}16-{c}17', 19: B(49),
            13: f'SUM({c}2:{c}3,{c}5:{c}7,{c}9:{c}12)',
            23: f'SUM({c}14:{c}15,{c}18:{c}21)', 24: f'{c}13+{c}23',
        }.items():
            f(OUT_BS, c + str(r), expr)
        for r, expr in {
            2: B(204), 3: B(110), 5: B(116), 6: B(123), 14: B(135),
            21: B(151) + '-' + lc + '20', 22: B(160),
            13: f'SUM({lc}2:{lc}3,{lc}5:{lc}9)', 17: f'SUM({lc}14:{lc}15)',
            19: f'{lc}13+{lc}17', 23: f'SUM({lc}20:{lc}22)', 24: f'{lc}19+{lc}23',
        }.items():
            f(OUT_BS, lc + str(r), expr)
        # Indirect cash-flow statement. The pre-short-debt cash bridge avoids circularity.
        for r, expr in {
            3: ref(OUT_PL, c + '18'), 4: B(99),
            5: B(174), 6: ref(OUT_PL, c + '11') + '+' + ref(OUT_PL, c + '12'),
            7: ref(OUT_PL, c + '9'), 8: f'SUM({c}3:{c}5)-{c}6+{c}7',
            13: B(25) + '+' + B(38), 14: B(30) + '+' + B(43), 15: B(53),
            16: B(57) + '+' + B(60), 17: f'{c}14+{c}16-{c}13-{c}15',
            21: B(131) + '+' + B(202), 22: B(134) + '+' + B(203),
            23: B(145) + '+' + B(146), 24: B(148), 25: B(158),
            26: f'{c}21-{c}22+{c}23-{c}24-{c}25',
            28: f'SUM({c}8,{c}17,{c}26)', 29: B(190), 30: f'{c}29+{c}28',
            31: B(202) + '-' + B(203),
        }.items():
            FCF(r, expr)
        FP(198, B(131) + '+' + B(202) + '+' + B(145) + '+' + B(146))
        FP(199, B(134) + '+' + B(203) + '+' + B(148) + '+' + B(158))
    # Blank unused forecast periods, rather than manufacturing extra assumptions.
    for sheet, columns in [(PL, COLS), (BS, COLS), (OUT_PL, COLS), (OUT_BS, COLS),
                           (OUT_BS, 'KLMNOP'), (OUT_CF, COLS)]:
        for c in columns[n + 1:]:
            for r in range(1, max(31, max(int(re.search(r'\d+', x.attrib['r']).group()) for x in p.sheets[sheet].findall('.//' + Q('c')))) + 1):
                if p.cell(sheet, c + str(r)) is not None:
                    p.put(sheet, c + str(r), None, '未请求的预测年份留空')
    # Keep the supplied layout/fonts; fix inherited percentage formats on the
    # added cash totals and give financial amounts consistent readable precision.
    for c in COLS[:n + 1]:
        for r in range(2, 19):
            p.format(OUT_PL, c + str(r), 4)
        for r in range(21, 26):
            p.format(OUT_PL, c + str(r), 10)
        for r in range(2, 25):
            p.format(OUT_BS, c + str(r), 4)
        for r in [3, 4, 5, 6, 7, 8, 13, 14, 15, 16, 17, 21, 22, 23, 24, 25, 26, 28, 29, 30, 31]:
            p.format(OUT_CF, c + str(r), 4)
    for c in 'KLMNOP'[:n + 1]:
        for r in range(2, 25):
            p.format(OUT_BS, c + str(r), 4)
    for r in [1, 11, 20]:
        p.format(OUT_CF, 'A' + str(r), black_left=True)
    if data['baseline_kind'] == 'opening_plan':
        for sheet, cell in [(OUT_PL, 'C1'), (OUT_BS, 'C1'), (OUT_BS, 'K1'), (OUT_CF, 'C2'), (OUT_CF, 'C12')]:
            p.put(sheet, cell, '期初计划', '筹备项目使用期初计划，避免误标为历史实际')
        p.put(H_PL, 'A26', '本页基准数据为开业前期初计划，非历史实际。')
        p.put(H_BS, 'A27', '本页基准数据为开业前期初计划，非历史实际。')
    p.save(output)
    metadata = {'template_sha256': actual_hash, 'company': data['company'], 'purpose': data['purpose'],
                'base_year': base, 'baseline_kind': data['baseline_kind'], 'years': [x['year'] for x in data['forecast']],
                'has_base_cf': bool(actual.get('cf')), 'expanded_shared_formulas': p.expanded_shared_formulas,
                'changes': p.changes}
    dump(output.with_suffix('.changes.json'), metadata)
    return metadata


def audit(path, metadata=None):
    path = Path(path)
    if metadata is None:
        metadata = json.loads(path.with_suffix('.changes.json').read_text(encoding='utf-8'))
    p = Package(path)
    errors, missing_caches, checks, summary = [], [], [], []
    for name, sheet in p.sheets.items():
        for cell in sheet.findall('.//' + Q('c')):
            if cell.get('t') == 'e':
                errors.append({'sheet': name, 'cell': cell.get('r'), 'error': p.value(name, cell.get('r'))})
            if cell.find(Q('f')) is not None and cell.find(Q('v')) is None:
                missing_caches.append({'sheet': name, 'cell': cell.get('r')})
    def get(sheet, address):
        value = p.value(sheet, address)
        if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
            raise ValueError(f'重算后关键输出缺失或非数值：{sheet}!{address}={value!r}')
        return value
    def check(label, delta, year):
        checks.append({'year': year, 'check': label, 'difference_wan': delta, 'pass': abs(delta) <= 1e-6})
    try:
        for i, year in enumerate(metadata['years'], 1):
            c, prev, lc, lp = COLS[i], COLS[i - 1], 'KLMNOP'[i], 'KLMNOP'[i - 1]
            ni = get(OUT_PL, c + '18')
            cash = get(OUT_BS, c + '2')
            check('资产=负债+权益', get(OUT_BS, c + '24') - get(OUT_BS, lc + '24'), year)
            check('BS现金=CF期末现金', cash - get(OUT_CF, c + '30'), year)
            check('现金滚动', cash - get(OUT_BS, prev + '2') - get(OUT_CF, c + '28'), year)
            check('未分配利润滚动', get(OUT_BS, lc + '22') - get(OUT_BS, lp + '22') - ni + get(BS, c + '158'), year)
            check('短期借款滚动', get(OUT_BS, lc + '2') - get(OUT_BS, lp + '2') - get(BS, c + '202') + get(BS, c + '203'), year)
            check('长期借款滚动', get(OUT_BS, lc + '14') - get(OUT_BS, lp + '14') - get(BS, c + '131') + get(BS, c + '134'), year)
            check('固定资产净值', get(OUT_BS, c + '15') - get(OUT_BS, c + '16') + get(OUT_BS, c + '17'), year)
            for sheet, addr in [(OUT_BS, c + str(r)) for r in [2, 6, 10, 14, 15, 19]] + [(OUT_BS, lc + str(r)) for r in [2, 3, 14]] + [(OUT_PL, c + '3')]:
                value = get(sheet, addr)
                checks.append({'year': year, 'check': sheet + '!' + addr + '余额非负', 'value_wan': value, 'pass': value >= -1e-6})
            summary.append({'year': year, 'revenue_wan': get(OUT_PL, c + '2'), 'cogs_wan': get(OUT_PL, c + '3'),
                            'net_income_wan': ni, 'assets_wan': get(OUT_BS, c + '24'), 'cash_wan': cash,
                            'cfo_wan': get(OUT_CF, c + '8'), 'cfi_wan': get(OUT_CF, c + '17'), 'cff_wan': get(OUT_CF, c + '26')})
    except ValueError as exc:
        checks.append({'check': str(exc), 'pass': False})
    passed = not errors and not missing_caches and all(c['pass'] for c in checks) and bool(summary)
    result = {'status': 'passed' if passed else 'failed', 'company': metadata['company'],
              'baseline_kind': metadata.get('baseline_kind', 'historical_actual'),
              'purpose': metadata['purpose'], 'unit': '万元', 'recalculated_formula_caches': not missing_caches,
              'formula_errors': errors, 'missing_formula_caches': missing_caches,
              'checks': checks, 'forecast_summary': summary,
              'warnings': [] if metadata.get('has_base_cf') else ['基年现金流量表未提供；未伪造历史现金流']}
    dump(path.with_suffix('.audit.json'), result)
    return result


def recalc(path):
    if os.name != 'nt':
        raise ValueError('此原模板运行器需要 Windows + Microsoft Excel；其他环境可 prepare，但不能声称已重算')
    ps = shutil.which('powershell.exe')
    if not ps:
        raise ValueError('未找到 Windows PowerShell')
    receipt = Path(path).with_suffix('.engine.json')
    args = [ps, '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File',
            str(ROOT / 'scripts' / 'recalculate.ps1'), '-WorkbookPath', str(Path(path).resolve()),
            '-ReceiptPath', str(receipt.resolve())]
    result = subprocess.run(args, capture_output=True, text=True, encoding='utf-8', errors='replace', timeout=240)
    if result.returncode:
        raise ValueError('Excel 重算失败：' + result.stderr.strip())
    return json.loads(receipt.read_text(encoding='utf-8-sig'))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest='command', required=True)
    form = sub.add_parser('form')
    form.add_argument('--output', required=True)
    form.add_argument('--base-year', type=int, default=2024)
    form.add_argument('--years', type=int, default=5)
    cat = sub.add_parser('catalog')
    cat.add_argument('--output', required=True)
    for name in ('validate-input', 'prepare', 'run'):
        cmd = sub.add_parser(name)
        cmd.add_argument('--input', required=True)
        if name in ('prepare', 'run'):
            cmd.add_argument('--output', required=True)
    check = sub.add_parser('audit')
    check.add_argument('--workbook', required=True)
    args = parser.parse_args()
    try:
        if args.command == 'form':
            if Path(args.output).exists():
                raise ValueError('参数文件已存在；请使用新文件名，避免覆盖已填写内容')
            dump(args.output, make_form(args.base_year, args.years))
        elif args.command == 'catalog':
            dump(args.output, catalog())
        elif args.command == 'audit':
            result = audit(args.workbook)
            print(json.dumps({'status': result['status'], 'summary': result['forecast_summary']}, ensure_ascii=False))
            return 0 if result['status'] == 'passed' else 2
        else:
            data = json.loads(Path(args.input).read_text(encoding='utf-8-sig'))
            if args.command == 'validate-input':
                validate(data)
                print('输入校验通过')
            else:
                metadata = prepare(data, args.output)
                if args.command == 'run':
                    recalc(args.output)
                    result = audit(args.output, metadata)
                    print(json.dumps({'status': result['status'], 'summary': result['forecast_summary']}, ensure_ascii=False))
                    return 0 if result['status'] == 'passed' else 2
        return 0
    except (ValueError, KeyError, OSError, subprocess.TimeoutExpired) as exc:
        print(str(exc), file=sys.stderr)
        return 2


if __name__ == '__main__':
    raise SystemExit(main())
