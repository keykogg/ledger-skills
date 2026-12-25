"""CIMS receipt ledger with person/day/category grouping. Vision extraction is performed by the calling AI.

Only Pillow and lxml are required. Existing XLSX package parts are preserved.
"""
from __future__ import annotations

import argparse
import copy
from contextlib import contextmanager
from datetime import date, datetime, timezone
from decimal import Decimal, InvalidOperation
import hashlib
import io
import json
import math
import os
from pathlib import Path
import posixpath
import re
import shutil
import sys
import tempfile
import uuid
import zipfile

from lxml import etree as ET
from PIL import Image, ImageOps

S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
P = 'http://schemas.openxmlformats.org/package/2006/relationships'
X = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
NS = {'s': S, 'r': R, 'x': X, 'a': A}
CATEGORIES = ('出差', '项目耗材报销', '软件会员')
KINDS = ('payment', 'invoice', 'order', 'refund', 'income', 'other')
XML_PARSER = ET.XMLParser(resolve_entities=False, no_network=True)


def xml(data):
    return ET.fromstring(data, parser=XML_PARSER)


def dump_xml(tree):
    return ET.tostring(tree, xml_declaration=True, encoding='UTF-8', standalone=True)


def sha(data):
    return hashlib.sha256(data).hexdigest()


def load_json(path):
    return json.loads(Path(path).read_text(encoding='utf-8-sig'))


def atomic(path, data):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=path.parent, prefix='.' + path.name)
    try:
        with os.fdopen(fd, 'wb') as f:
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def json_bytes(data):
    return (json.dumps(data, ensure_ascii=False, indent=2) + '\n').encode('utf-8')


def money(value):
    if isinstance(value, bool):
        raise ValueError('金额不能是布尔值')
    try:
        n = Decimal(str(value))
    except (InvalidOperation, ValueError):
        raise ValueError('金额无法解析') from None
    if not n.is_finite() or n < 0 or n != n.quantize(Decimal('.01')):
        raise ValueError('金额需为非负数，最多两位小数')
    return n


def number(value):
    return format(value, '.2f')


def norm(value):
    return re.sub(r'\s+', '', str(value or '')).casefold()


def classify(text):
    text = text.casefold()
    for category, words in [
        ('软件会员', ['会员', '软件', '订阅', '腾讯会议', 'chatgpt', 'adobe', 'subscription']),
        ('项目耗材报销', ['耗材', '办公用品', '打印纸', '硒鼓', '墨盒', '文具']),
        ('出差', ['出差', '机票', '火车', '高铁', '酒店', '住宿', '打车', '出租车']),
    ]:
        if any(word in text for word in words):
            return category
    return None


def package_info(data):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        wb = xml(z.read('xl/workbook.xml'))
        first = wb.find('s:sheets/s:sheet', NS)
        rid = first.get('{' + R + '}id')
        rels = xml(z.read('xl/_rels/workbook.xml.rels'))
        target = next(r.get('Target') for r in rels if r.get('Id') == rid)
        part = target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/' + target)
        sheet = xml(z.read(part))
        strings = []
        if 'xl/sharedStrings.xml' in z.namelist():
            strings = [''.join(si.itertext()) for si in xml(z.read('xl/sharedStrings.xml'))]
        return wb, first.get('name'), part, sheet, strings


def read_cell(cell, strings):
    if cell is None:
        return None
    if cell.find('s:f', NS) is not None:
        return '=' + (cell.find('s:f', NS).text or '')
    if cell.get('t') == 'inlineStr':
        return ''.join(cell.find('s:is', NS).itertext())
    val = cell.findtext('s:v', namespaces=NS)
    if cell.get('t') == 's':
        return strings[int(val)] if val is not None else None
    return val


def history_warnings(state):
    warnings = []
    missing = [str(r['row']) for r in state['legacy'] if r['income'] is None and r['expense'] is None]
    if missing:
        warnings.append('历史第' + '、'.join(missing) + '行未录入金额，余额待核对')
    warnings.extend(state.get('notes', []))
    if state['pending']:
        warnings.append(f"另有{len(state['pending'])}张图片待核对，未计入收支")
    return warnings


def init(root, template):
    root.mkdir(parents=True, exist_ok=True)
    if (root / 'state.json').exists():
        raise ValueError('账本已初始化，不覆盖现有数据')
    data = Path(template).read_bytes()
    _, name, part, sheet, strings = package_info(data)
    cells = {c.get('r'): c for c in sheet.findall('s:sheetData/s:row/s:c', NS)}
    actual = [read_cell(cells.get(c + '1'), strings) for c in ['A', 'B', 'C', 'E', 'F', 'G', 'H']]
    if actual != ['日期', '使用说明', '描述', '收入', '支出', '余额', '备注']:
        raise ValueError('模板首行需为日期、使用说明、描述、收入、支出、余额、备注，描述占C:D')
    occupied, total = [], None
    for row in sheet.findall('s:sheetData/s:row', NS):
        n = int(row.get('r'))
        if n == 1:
            continue
        vals = {c: read_cell(cells.get(c + str(n)), strings) for c in 'ABCEFH'}
        if '合计' in str(vals['B'] or ''):
            total = n
            continue
        if any(vals[c] not in (None, '') for c in 'ABCEF'):
            for c in 'EF':
                if vals[c] and str(vals[c]).startswith('='):
                    raise ValueError('历史收入支出含公式，需先核实导入口径')
            occupied.append({'row': n, 'date': vals['A'], 'purpose': vals['B'] or '',
                             'category': classify(str(vals['B'] or '')),
                             'income': number(money(vals['E'])) if vals['E'] is not None else None,
                             'expense': number(money(vals['F'])) if vals['F'] is not None else None,
                             'note': vals['H'] or ''})
    if total is None:
        raise ValueError('模板缺少合计行')
    if occupied:
        raise ValueError('CIMS初始化需要空白模板。历史账目须先识别报销人、日期和凭证，再以结构化增量导入')
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        if any(p.startswith('xl/media/') for p in z.namelist()):
            raise ValueError('CIMS初始化模板应无历史凭证图片，请使用随包空白模板')
    last = max([r['row'] for r in occupied] or [1])
    if total <= last:
        raise ValueError('合计行必须位于历史记录之后')
    state = {'version': 1, 'revision': 0, 'sheet': name, 'sheet_part': part,
             'base_hash': sha(data), 'base_total_row': total, 'legacy_last': last,
             'legacy': occupied, 'records': [], 'documents': {}, 'pending': {}, 'notes': [],
             'last_export_hash': None}
    # Register images already embedded in the user's workbook without sending them through vision again.
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        for p in z.namelist():
            if p.startswith('xl/media/'):
                state['documents'][sha(z.read(p))] = {'legacy': True, 'source': p}
    atomic(root / 'base.xlsx', data)
    atomic(root / 'state.json', json_bytes(state))
    return state


def recover(root):
    journal = root / '.commit.json'
    if not journal.exists():
        return
    state = load_json(journal)
    staged = root / '.next.xlsx'
    output = root / '自动收支账本.xlsx'
    if staged.exists() and sha(staged.read_bytes()) == state['last_export_hash']:
        current_hash = sha(output.read_bytes()) if output.exists() else None
        old = load_json(root / 'state.json').get('last_export_hash')
        if current_hash not in (old, state['last_export_hash'], None):
            raise ValueError('恢复时发现Excel被外部修改，已保留文件，请先核对')
        os.replace(staged, output)
    if not output.exists() or sha(output.read_bytes()) != state['last_export_hash']:
        raise ValueError('提交恢复文件不完整，请保留当前目录并核对记录与暂存文件')
    atomic(root / 'state.json', json_bytes(state))
    journal.unlink()


@contextmanager
def locked(root):
    root.mkdir(parents=True, exist_ok=True)
    lock = root / '.lock'
    try:
        fd = os.open(lock, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
    except FileExistsError:
        raise ValueError('已有更新任务或上次进程异常退出，请确认没有任务运行后检查.lock文件') from None
    try:
        os.write(fd, str(os.getpid()).encode())
        os.close(fd)
        recover(root)
        yield
    finally:
        lock.unlink(missing_ok=True)


def load_state(root):
    state = load_json(root / 'state.json')
    if sha((root / 'base.xlsx').read_bytes()) != state['base_hash']:
        raise ValueError('基准账本已被外部修改，请先核对')
    output = root / '自动收支账本.xlsx'
    if state['last_export_hash'] and output.exists() and sha(output.read_bytes()) != state['last_export_hash']:
        raise ValueError('导出Excel已被手工修改，已停止覆盖。请先将改动合并到记录中')
    return state


def all_charges(state):
    return [(record, charge) for record in state['records'] for charge in record['charges']]


def charge_view(record, charge):
    return {'record_id': record['id'], 'charge_id': charge['id'], 'date': charge['date'],
            'amount': charge['amount'], 'merchant': charge['merchant'], 'category': record['category'],
            'purpose': record['purpose'], 'kind': charge['kind'],
            'claimant': charge.get('claimant', record.get('claimant')),
            'sequence': record.get('sequence'), 'excel_row': record.get('excel_row')}


def candidates(state, d):
    result = []
    for record, charge in all_charges(state):
        if norm(record.get('claimant')) != norm(d.get('claimant')):
            continue
        if not same_direction(d['kind'], charge['kind']):
            continue
        if charge['amount'] != d.get('amount') or not d.get('merchant'):
            continue
        if norm(charge['merchant']) != norm(d['merchant']):
            continue
        old_ids = {doc.get('transaction_id') for doc in charge['documents'] if doc.get('transaction_id')}
        if d['kind'] == charge['kind'] and d.get('transaction_id') and old_ids and d['transaction_id'] not in old_ids:
            continue
        delta = abs((date.fromisoformat(charge['date']) - date.fromisoformat(d['date'])).days)
        opposite = (d['kind'] == 'invoice') != (charge['kind'] == 'invoice')
        if delta <= (90 if opposite else 0):
            result.append(charge_view(record, charge))
    return result


def normalize_document(raw, batch_dir):
    d = copy.deepcopy(raw)
    p = Path(d['path'])
    if not p.is_absolute():
        p = batch_dir / p
    p = p.resolve(strict=True)
    raw_bytes = p.read_bytes()
    with Image.open(io.BytesIO(raw_bytes)) as im:
        im.verify()
    d['path'] = str(p)
    d['hash'] = sha(raw_bytes)
    d['kind'] = d.get('kind', 'other')
    d['currency'] = str(d.get('currency') or '').upper()
    d['merchant'] = str(d.get('merchant') or '').strip()
    d['purpose'] = str(d.get('purpose') or '').strip()
    d['category'] = d.get('category') or classify(d['purpose'] + ' ' + d['merchant'])
    d['category'] = {'项目耗材': '项目耗材报销', '耗材报销': '项目耗材报销'}.get(d['category'], d['category'])
    d['claimant'] = re.sub(r'\s+', '', str(d.get('claimant') or ''))
    d['time'] = str(d.get('time') or '')
    d['evidence_type'] = d.get('evidence_type') or d['kind']
    # AI-supplied activity names and row references cannot override CIMS grouping.
    d.pop('record_id', None)
    d.pop('group', None)
    for field in ('transaction_id', 'order_id', 'invoice_id'):
        d[field] = str(d.get(field) or '').strip()
    problems = list(d.get('issues') or [])
    if d['time'] and not re.fullmatch(r'(?:[01]\d|2[0-3]):[0-5]\d(?::[0-5]\d)?', d['time']):
        problems.append('时间格式需为HH:MM或HH:MM:SS')
    if d['evidence_type'] not in KINDS:
        problems.append('凭证类型待确认')
    if d['kind'] not in KINDS or d['kind'] == 'other':
        problems.append('图片用途待确认')
    if d.get('status') != 'completed':
        problems.append('支付、退款或开票状态待确认')
    try:
        d['date'] = date.fromisoformat(d['date']).isoformat()
    except (KeyError, ValueError, TypeError):
        problems.append('缺少明确年月日')
    try:
        d['amount'] = number(money(d.get('amount')))
    except ValueError as e:
        problems.append(str(e))
    if d['currency'] != 'CNY':
        problems.append('币种需核实，当前账本按人民币记账')
    if d['category'] not in CATEGORIES:
        problems.append('分类待确认')
    return d, problems


def archive(root, d):
    suffix = Path(d['path']).suffix.lower()
    path = Path('receipts') / (d['hash'] + suffix)
    target = root / path
    if not target.exists():
        atomic(target, Path(d['path']).read_bytes())
    d['original_name'] = Path(d['path']).name
    d['path'] = path.as_posix()


def same_direction(a, b):
    return (a in ('refund', 'income')) == (b in ('refund', 'income'))


def process_batch(root, state, batch, batch_dir):
    report = {'added_charges': 0, 'attached_images': 0, 'skipped': 0, 'pending': []}
    for change in batch.get('legacy_updates', []):
        row = next((r for r in state['legacy'] if r['row'] == change['row']), None)
        if row is None:
            raise ValueError('指定历史行不存在')
        for field in ('income', 'expense'):
            if field in change:
                row[field] = number(money(change[field])) if change[field] is not None else None
        if 'category' in change:
            if change['category'] not in CATEGORIES:
                raise ValueError('历史分类无效')
            row['category'] = change['category']
        if 'note' in change:
            row['note'] = str(change['note'])
    if state['legacy'] or batch.get('legacy_updates'):
        raise ValueError('CIMS使用结构化记录排序，历史行请先转换为按报销人归属的记录')
    local_ids = {}
    seen_ids = set()
    for raw in batch.get('documents', []):
        d, problems = normalize_document(raw, batch_dir)
        key = d['hash']
        if raw.get('id'):
            if raw['id'] in seen_ids:
                raise ValueError('批次图片id重复')
            seen_ids.add(raw['id'])
        old = state['documents'].get(key)
        if old:
            existing = next(((r, c) for r, c in all_charges(state) if c['id'] == old.get('charge_id')), None)
            if existing and d['claimant'] and norm(d['claimant']) != norm(existing[0]['claimant']):
                raise ValueError('同一图片已记在其他报销人名下，请核对归属')
            report['skipped'] += 1
            if raw.get('id') and old.get('charge_id'):
                local_ids[raw['id']] = old['charge_id']
            continue
        explicit = d.get('match_charge_id')
        if d.get('match_input'):
            explicit = local_ids.get(d['match_input'])
            if not explicit:
                problems.append('match_input需引用本批次前面已入账的图片')
        matched = []
        for record, charge in all_charges(state):
            if explicit:
                if charge['id'] == explicit:
                    matched.append((record, charge))
                continue
            # A transaction/order/invoice number is strong only within its own named field.
            if not same_direction(d['kind'], charge['kind']):
                continue
            fields = ('transaction_id', 'order_id', 'invoice_id') if d['kind'] in ('payment', 'invoice', 'order') else ('transaction_id',)
            if any(d.get(f) and any(doc.get(f) == d[f] for doc in charge['documents']) for f in fields):
                matched.append((record, charge))
        if explicit and not matched:
            problems.append('匹配的支出记录不存在')
        if len(matched) > 1:
            problems.append('编号匹配到多笔记录')
        target = matched[0] if len(matched) == 1 else None
        if target:
            record, charge = target
            if not d['claimant']:
                d['claimant'] = charge.get('claimant') or record.get('claimant', '')
            if norm(d['claimant']) != norm(record.get('claimant')):
                problems.append('补图报销人与原记录不同，不能合并')
            if charge['kind'] == 'payment' and d['kind'] == 'payment' and charge['date'] != d.get('date'):
                problems.append('同笔支付日期冲突，需核对实际付款日期')
            if not same_direction(d['kind'], charge['kind']):
                problems.append('收支方向不同，退款应单独记收入')
            if d.get('amount') != charge['amount']:
                problems.append('支付与票据金额不同，需核对折扣、部分开票或退款')
            if d.get('category') != record['category']:
                problems.append('补图分类与原记录不同')
        elif d['kind'] == 'order':
            problems.append('订单图须匹配已入账支付。仅凭订单不能确认付款')
        elif d['kind'] == 'invoice' and not d.get('payment_confirmed'):
            problems.append('仅有发票，尚未确认已付款')
        if not d['claimant']:
            problems.append('缺少报销人，请补充姓名或用户明确的项目公共归属')
        if d['kind'] == 'invoice' and not target:
            try:
                d['payment_date'] = date.fromisoformat(d['payment_date']).isoformat()
            except (KeyError, TypeError, ValueError):
                problems.append('仅发票入账需用户确认实际付款日期，不能用开票日期代替')
        d['group'] = group_key(d.get('payment_date') if d['kind'] == 'invoice' and not target else d.get('date'),
                               d['claimant'], d['category'])
        if not target and not problems and not d.get('confirmed_distinct'):
            legacy_near = []
            for entry in state['legacy']:
                old_date = str(entry.get('date') or '').replace('.', '-').replace('/', '-')
                if (old_date == d['date'] and entry.get('category') == d['category']
                    and (entry['expense'] is None or entry['expense'] == d['amount'])
                    and d['kind'] in ('payment', 'invoice')):
                    legacy_near.append(entry['row'])
            if legacy_near:
                problems.append('可能属于历史第' + '、'.join(map(str, legacy_near)) + '行，请核对是否已记账')
        if not target and not problems and not d.get('confirmed_distinct'):
            near = candidates(state, d)
            if near:
                problems.append('存在同商户同金额记录，需判断补图还是另一笔消费')
                d['candidates'] = near
        record = None
        if not target:
            if d.get('record_id'):
                record = next((r for r in state['records'] if r['id'] == d['record_id']), None)
                if record is None:
                    problems.append('归组记录不存在')
            elif d.get('group'):
                record = next((r for r in state['records'] if r.get('group') == d['group']), None)
            if record and record['category'] != d['category']:
                problems.append('同一行只能属于一种分类')
        archive(root, d)
        if problems:
            d['issues'] = sorted(set(problems))
            state['pending'][key] = d
            report['pending'].append({'hash': key, 'issues': d['issues'], 'candidates': d.get('candidates', [])})
            continue
        state['pending'].pop(key, None)
        d.pop('candidates', None)
        d.pop('issues', None)
        if target:
            record, charge = target
            charge['documents'].append(d)
            # A payment establishes the cash date. Invoice issue date remains in document metadata.
            if charge['kind'] == 'invoice' and d['kind'] == 'payment':
                charge['date'], charge['kind'] = d['date'], d['kind']
                charge['merchant'] = d['merchant'] or charge['merchant']
                charge['time'] = d['time']
            report['attached_images'] += 1
        else:
            if record is None:
                record = {'id': 'r-' + uuid.uuid4().hex[:12], 'group': d.get('group'),
                          'category': d['category'], 'claimant': d['claimant'], 'purpose': d['purpose'], 'charges': []}
                state['records'].append(record)
            charge = {'id': 'c-' + uuid.uuid4().hex[:12],
                      'date': d['payment_date'] if d['kind'] == 'invoice' else d['date'],
                      'claimant': d['claimant'], 'time': d['time'], 'amount': d['amount'],
                      'kind': d['kind'], 'merchant': d['merchant'], 'documents': [d]}
            record['charges'].append(charge)
            report['added_charges'] += 1
        state['documents'][key] = {'charge_id': charge['id'], 'record_id': record['id']}
        if raw.get('id'):
            local_ids[raw['id']] = charge['id']
    regroup(state)
    return report


def group_key(day, claimant, category):
    return json.dumps([day, norm(claimant), category], ensure_ascii=False, separators=(',', ':'))


def regroup(state):
    grouped = {}
    for old, charge in all_charges(state):
        claimant = charge.get('claimant') or old['claimant']
        key = group_key(charge['date'], claimant, old['category'])
        record = grouped.setdefault(key, {'id': 'r-' + sha(key.encode())[:20], 'group': key,
                                         'date': charge['date'], 'claimant': claimant,
                                         'category': old['category'], 'purpose': '', 'charges': []})
        charge['claimant'] = claimant
        rank = {'payment': 0, 'refund': 0, 'income': 0, 'order': 1, 'invoice': 2}
        charge['documents'].sort(key=lambda d: (rank.get(d.get('evidence_type', d['kind']), 3), d.get('date', ''), d['hash']))
        record['charges'].append(charge)
    state['records'] = sorted(grouped.values(), key=lambda r: (r['date'], norm(r['claimant']), CATEGORIES.index(r['category'])))
    for i, record in enumerate(state['records'], 1):
        record['sequence'], record['excel_row'] = i, i + 1
        record['charges'].sort(key=lambda c: (c.get('time') or '99:99', c['id']))
        for charge in record['charges']:
            for d in charge['documents']:
                state['documents'][d['hash']] = {'charge_id': charge['id'], 'record_id': record['id']}


def display_label(record):
    return record['claimant'] + '出差' if record['category'] == '出差' else record['category']


def put(cell, value=None, formula=None, cache=None):
    for child in list(cell):
        cell.remove(child)
    cell.attrib.pop('t', None)
    if formula is not None:
        ET.SubElement(cell, '{' + S + '}f').text = formula.lstrip('=')
        if isinstance(cache, str):
            cell.set('t', 'str')
        if cache is not None:
            ET.SubElement(cell, '{' + S + '}v').text = str(cache)
    elif value is not None:
        if isinstance(value, (Decimal, int, float)):
            ET.SubElement(cell, '{' + S + '}v').text = str(value)
        else:
            cell.set('t', 'inlineStr')
            t = ET.SubElement(ET.SubElement(cell, '{' + S + '}is'), '{' + S + '}t')
            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            t.text = str(value)


def get_cell(row, col):
    ref = col + row.get('r')
    for c in row:
        if c.get('r') == ref:
            return c
    c = ET.Element('{' + S + '}c', r=ref)
    row.append(c)
    row[:] = sorted(row, key=lambda e: (len(re.sub(r'\d+', '', e.get('r', ''))), e.get('r', '')))
    return c


def rename_row(row, num):
    row.set('r', str(num))
    for c in row:
        c.set('r', re.sub(r'\d+$', str(num), c.get('r')))


def extend_style(styles, template_id, **overrides):
    xfs = styles.find('s:cellXfs', NS)
    xf = copy.deepcopy(xfs[int(template_id or 0)])
    for k, v in overrides.items():
        xf.set(k, str(v))
    if 'numFmtId' in overrides:
        xf.set('applyNumberFormat', '1')
    xfs.append(xf)
    xfs.set('count', str(len(xfs)))
    return str(len(xfs) - 1)


def picture_bytes(path):
    with Image.open(path) as original:
        im = ImageOps.exif_transpose(original).convert('RGB')
        # Workbook previews are resized. The untouched original stays in receipts/.
        im.thumbnail((1600, 2200), Image.Resampling.LANCZOS)
        buf = io.BytesIO()
        im.save(buf, 'PNG', optimize=True)
        return buf.getvalue(), im.width / im.height


def add_picture(drawing, rels, package, blob, label, row, x, y, width, height, pic_id):
    name = 'xl/media/ledger-' + sha(blob) + '.png'
    package[name] = blob
    rid = 'rIdLedger' + str(pic_id)
    ET.SubElement(rels, '{' + P + '}Relationship', Id=rid, Type=R + '/image', Target='../media/' + name.split('/')[-1])
    anchor = ET.SubElement(drawing, '{' + X + '}oneCellAnchor')
    fr = ET.SubElement(anchor, '{' + X + '}from')
    # Column C:D is a single description cell. Normalize offsets across its real columns.
    for tag, value in [('col', 2 + int(x // 450)), ('colOff', round((x % 450) * 9525)),
                       ('row', row - 1), ('rowOff', round(y * 9525))]:
        ET.SubElement(fr, '{' + X + '}' + tag).text = str(value)
    ET.SubElement(anchor, '{' + X + '}ext', cx=str(round(width * 9525)), cy=str(round(height * 9525)))
    pic = ET.SubElement(anchor, '{' + X + '}pic')
    nv = ET.SubElement(pic, '{' + X + '}nvPicPr')
    ET.SubElement(nv, '{' + X + '}cNvPr', id=str(pic_id), name=label[:180])
    locks = ET.SubElement(nv, '{' + X + '}cNvPicPr')
    ET.SubElement(locks, '{' + A + '}picLocks', noChangeAspect='1')
    fill = ET.SubElement(pic, '{' + X + '}blipFill')
    ET.SubElement(fill, '{' + A + '}blip', {'{' + R + '}embed': rid})
    ET.SubElement(ET.SubElement(fill, '{' + A + '}stretch'), '{' + A + '}fillRect')
    props = ET.SubElement(pic, '{' + X + '}spPr')
    transform = ET.SubElement(props, '{' + A + '}xfrm')
    ET.SubElement(transform, '{' + A + '}off', x='0', y='0')
    ET.SubElement(transform, '{' + A + '}ext', cx=str(round(width * 9525)), cy=str(round(height * 9525)))
    geom = ET.SubElement(props, '{' + A + '}prstGeom', prst='rect')
    ET.SubElement(geom, '{' + A + '}avLst')
    ET.SubElement(anchor, '{' + X + '}clientData')


def export_bytes(root, state):
    regroup(state)
    with zipfile.ZipFile(root / 'base.xlsx') as z:
        package = {name: z.read(name) for name in z.namelist()}
    wb = xml(package['xl/workbook.xml'])
    sheet = xml(package[state['sheet_part']])
    sd = sheet.find('s:sheetData', NS)
    rows = {int(r.get('r')): r for r in sd}
    template = copy.deepcopy(rows[state['legacy_last'] + 1])
    old_total = state['base_total_row']
    total = copy.deepcopy(rows[old_total])
    sd.remove(rows[old_total])
    styles = xml(package['xl/styles.xml'])
    # User's styled description columns each have 450px width.
    fmt = styles.find('s:numFmts', NS)
    if fmt is None:
        fmt = ET.Element('{' + S + '}numFmts')
        styles.insert(0, fmt)
    fmt_id = max([163] + [int(e.get('numFmtId')) for e in fmt]) + 1
    ET.SubElement(fmt, '{' + S + '}numFmt', numFmtId=str(fmt_id), formatCode='yyyy-mm-dd')
    fmt.set('count', str(len(fmt)))
    date_style = extend_style(styles, get_cell(template, 'A').get('s'), numFmtId=fmt_id)
    legacy_income = Decimal('0')
    legacy_expense = Decimal('0')
    missing_rows = []
    for entry in state['legacy']:
        row = rows[entry['row']]
        if entry.get('category'):
            put(get_cell(row, 'B'), entry['category'])
            note = '\n'.join(dict.fromkeys(v for v in [entry['purpose'], entry['note']] if v))
            put(get_cell(row, 'H'), note)
        for col, field in [('E', 'income'), ('F', 'expense')]:
            put(get_cell(row, col), Decimal(entry[field]) if entry[field] is not None else None)
        legacy_income += Decimal(entry['income'] or '0')
        legacy_expense += Decimal(entry['expense'] or '0')
        balance_cell = get_cell(row, 'G')
        original_formula = balance_cell.findtext('s:f', namespaces=NS)
        if original_formula and (original_formula == 'E2-F2' or '$G$2+SUM($E$3:E' in original_formula):
            cache = legacy_income - legacy_expense if entry['income'] is not None or entry['expense'] is not None else ''
            put(balance_cell, formula=original_formula, cache=cache)
        if entry['income'] is None and entry['expense'] is None:
            missing_rows.append(entry['row'])
    relpath = posixpath.dirname(state['sheet_part']) + '/_rels/' + posixpath.basename(state['sheet_part']) + '.rels'
    sheet_rels = xml(package.get(relpath, ('<Relationships xmlns="' + P + '"/>').encode()))
    drawing_el = sheet.find('s:drawing', NS)
    if drawing_el is None:
        drawing_part = 'xl/drawings/ledgerDrawing.xml'
        draw_rid = 'rIdLedgerDrawing'
        ET.SubElement(sheet_rels, '{' + P + '}Relationship', Id=draw_rid, Type=R + '/drawing', Target='../drawings/ledgerDrawing.xml')
        drawing_el = ET.Element('{' + S + '}drawing', {'{' + R + '}id': draw_rid})
        # drawing must precede legacyDrawing, controls and extLst.
        later = {'legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'}
        index = next((i for i, e in enumerate(sheet) if ET.QName(e).localname in later), len(sheet))
        sheet.insert(index, drawing_el)
        drawing = ET.Element('{' + X + '}wsDr', nsmap={'xdr': X, 'a': A})
    else:
        target = next(e.get('Target') for e in sheet_rels if e.get('Id') == drawing_el.get('{' + R + '}id'))
        drawing_part = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.dirname(state['sheet_part']) + '/' + target)
        drawing = xml(package[drawing_part])
    draw_rels_path = posixpath.dirname(drawing_part) + '/_rels/' + posixpath.basename(drawing_part) + '.rels'
    drawing_rels = xml(package.get(draw_rels_path, ('<Relationships xmlns="' + P + '"/>').encode()))
    pic_id = max([0] + [int(e.get('id', 0)) for e in drawing.findall('.//x:cNvPr', NS)]) + 1
    merges = sheet.find('s:mergeCells', NS)
    if merges is None:
        raise ValueError('模板缺少描述列合并单元格')
    income, expense = legacy_income, legacy_expense
    last = state['legacy_last']
    epoch = date(1899, 12, 30)
    for i, record in enumerate(state['records']):
        n = state['legacy_last'] + 1 + i
        last = n
        row = rows.get(n) if n < old_total else None
        if row is None:
            row = copy.deepcopy(template)
            rename_row(row, n)
            sd.append(row)
        for col in 'ABCDEFGH':
            put(get_cell(row, col))
        docs = evidence_documents(record)
        row_income = sum((Decimal(c['amount']) for c in record['charges'] if c['kind'] in ('income', 'refund')), Decimal(0))
        row_expense = sum((Decimal(c['amount']) for c in record['charges'] if c['kind'] not in ('income', 'refund')), Decimal(0))
        income += row_income
        expense += row_expense
        dates = sorted(c['date'] for c in record['charges'])
        put(get_cell(row, 'A'), (date.fromisoformat(dates[0]) - epoch).days)
        get_cell(row, 'A').set('s', date_style)
        put(get_cell(row, 'B'), display_label(record))
        put(get_cell(row, 'E'), row_income if any(c['kind'] in ('income', 'refund') for c in record['charges']) else None)
        put(get_cell(row, 'F'), row_expense if any(c['kind'] not in ('income', 'refund') for c in record['charges']) else None)
        warning = '历史金额待补，余额待核对' if missing_rows else None
        formula = f'SUM($E$2:E{n})-SUM($F$2:F{n})'
        if missing_rows:
            incomplete = ','.join(f'COUNT(E{k}:F{k})=0' for k in missing_rows)
            formula = f'IF(OR({incomplete}),"待核对",{formula})'
        put(get_cell(row, 'G'), formula=formula, cache='待核对' if warning else income - expense)
        put(get_cell(row, 'H'))
        # All evidence is visible in this one row. Many attachments use a compact grid.
        count = len(docs)
        cols = max(1, math.ceil(math.sqrt(count * 1.5)))
        lines = math.ceil(count / cols)
        gap, padding = 10, 12
        cell_w = (900 - padding * 2 - gap * (cols - 1)) / cols
        cell_h = min(270, (520 - padding * 2 - gap * (lines - 1)) / lines)
        row_h = max(100, lines * (cell_h + gap) - gap + 2 * padding)
        row.set('ht', str(round(row_h * .75, 2)))
        row.set('customHeight', '1')
        if f'C{n}:D{n}' not in {e.get('ref') for e in merges}:
            ET.SubElement(merges, '{' + S + '}mergeCell', ref=f'C{n}:D{n}')
        for j, d in enumerate(docs):
            blob, ratio = picture_bytes(root / d['path'])
            height = min(cell_h, cell_w / ratio)
            width = height * ratio
            x = padding + (j % cols) * (cell_w + gap) + (cell_w - width) / 2
            y = padding + (j // cols) * (cell_h + gap) + (cell_h - height) / 2
            add_picture(drawing, drawing_rels, package, blob, d['original_name'], n, x, y, width, height, pic_id)
            pic_id += 1
    total_n = max(old_total, last + 1)
    rename_row(total, total_n)
    put(get_cell(total, 'E'), formula=f'SUM(E2:E{total_n-1})', cache=income)
    put(get_cell(total, 'F'), formula=f'SUM(F2:F{total_n-1})', cache=expense)
    total_formula = f'E{total_n}-F{total_n}'
    if missing_rows:
        incomplete = ','.join(f'COUNT(E{k}:F{k})=0' for k in missing_rows)
        total_formula = f'IF(OR({incomplete}),"待核对",{total_formula})'
    put(get_cell(total, 'G'), formula=total_formula, cache='待核对' if missing_rows else income - expense)
    warnings = history_warnings(state)
    put(get_cell(total, 'H'))
    total.set('ht', str(min(180, max(30, len(''.join(warnings)) / 12 * 16))))
    sd.append(total)
    sd[:] = sorted(sd, key=lambda e: int(e.get('r')))
    for row in sd:
        if int(row.get('r')) > 1:
            put(get_cell(row, 'H'))
    merges.set('count', str(len(merges)))
    dimension = sheet.find('s:dimension', NS)
    if dimension is None:
        dimension = ET.Element('{' + S + '}dimension')
        sheet_properties = sheet.find('s:sheetPr', NS)
        sheet.insert(sheet.index(sheet_properties) + 1 if sheet_properties is not None else 0, dimension)
    dimension.set('ref', f'A1:H{total_n}')
    names = wb.find('s:definedNames', NS)
    if names is not None:
        for name in names:
            if name.get('name') == '_xlnm.Print_Area' and name.get('localSheetId') == '0':
                name.text = "'" + state['sheet'].replace("'", "''") + f"'!$A$1:$H${total_n}"
    calc = wb.find('s:calcPr', NS)
    if calc is None:
        calc = ET.SubElement(wb, '{' + S + '}calcPr')
    calc.attrib.update({'calcMode': 'autoNoTable', 'fullCalcOnLoad': '1', 'forceFullCalc': '1',
                        'iterate': '1', 'iterateCount': '100', 'iterateDelta': '0.001'})
    types = xml(package['[Content_Types].xml'])
    if not any(e.get('Extension') == 'png' for e in types):
        ET.SubElement(types, '{' + CT + '}Default', Extension='png', ContentType='image/png')
    if not any(e.get('PartName') == '/' + drawing_part for e in types):
        ET.SubElement(types, '{' + CT + '}Override', PartName='/' + drawing_part, ContentType='application/vnd.openxmlformats-officedocument.drawing+xml')
    package.update({'xl/workbook.xml': dump_xml(wb), state['sheet_part']: dump_xml(sheet),
                    'xl/styles.xml': dump_xml(styles), relpath: dump_xml(sheet_rels),
                    drawing_part: dump_xml(drawing), draw_rels_path: dump_xml(drawing_rels),
                    '[Content_Types].xml': dump_xml(types)})
    # Existing source cells/images/WPS parts are preserved. A stale calcChain cannot describe new formulas.
    if 'xl/calcChain.xml' in package:
        del package['xl/calcChain.xml']
        book_rels = xml(package['xl/_rels/workbook.xml.rels'])
        for rel in list(book_rels):
            if rel.get('Type', '').endswith('/calcChain'):
                book_rels.remove(rel)
        package['xl/_rels/workbook.xml.rels'] = dump_xml(book_rels)
        for typ in list(types):
            if typ.get('PartName') == '/xl/calcChain.xml':
                types.remove(typ)
        package['[Content_Types].xml'] = dump_xml(types)
    result = io.BytesIO()
    with zipfile.ZipFile(result, 'w', zipfile.ZIP_DEFLATED) as out:
        for p, data in package.items():
            out.writestr(p, data)
    return result.getvalue()


def commit(root, state):
    output = export_bytes(root, state)
    with zipfile.ZipFile(io.BytesIO(output)) as z:
        if z.testzip() is not None:
            raise ValueError('Excel压缩包校验失败')
        for p in z.namelist():
            if p.endswith('.xml') or p.endswith('.rels'):
                xml(z.read(p))
    state['last_export_hash'] = sha(output)
    state['revision'] += 1
    state['updated_at'] = datetime.now(timezone.utc).isoformat()
    atomic(root / '.next.xlsx', output)
    atomic(root / '.commit.json', json_bytes(state))
    recover(root)


def status(state, limit=6):
    income = sum((Decimal(r['income'] or '0') for r in state['legacy']), Decimal(0))
    expense = sum((Decimal(r['expense'] or '0') for r in state['legacy']), Decimal(0))
    for _, c in all_charges(state):
        if c['kind'] in ('refund', 'income'):
            income += Decimal(c['amount'])
        else:
            expense += Decimal(c['amount'])
    incomplete = any(r['income'] is None and r['expense'] is None for r in state['legacy'])
    return {'revision': state['revision'], 'new_records': len(state['records']),
            'charges': len(all_charges(state)), 'known_income': number(income),
            'known_expense': number(expense), 'balance': None if incomplete else number(income - expense),
            'warnings': history_warnings(state),
            'recent': [charge_view(r, c) for r, c in all_charges(state)[-limit:]],
            'pending': [{'hash': k, 'path': d['path'], 'issues': d['issues'], 'candidates': d.get('candidates', [])}
                        for k, d in list(state['pending'].items())[-limit:]],
            'pending_total': len(state['pending'])}


def main():
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8')
        sys.stderr.reconfigure(encoding='utf-8')
    parser = argparse.ArgumentParser(description='支付截图增量记账。图片识别由调用此脚本的AI完成。')
    parser.add_argument('--root', type=Path, required=True)
    sub = parser.add_subparsers(dest='command', required=True)
    p = sub.add_parser('init')
    p.add_argument('--template', type=Path, required=True)
    sub.add_parser('status')
    p = sub.add_parser('scan')
    p.add_argument('paths', nargs='+', type=Path)
    p = sub.add_parser('lookup')
    p.add_argument('--amount')
    p.add_argument('--merchant')
    p = sub.add_parser('apply')
    p.add_argument('batch', type=Path)
    sub.add_parser('export')
    args = parser.parse_args()
    root = args.root.resolve()
    try:
        with locked(root):
            if args.command == 'init':
                state = init(root, args.template)
                commit(root, state)
                result = status(state)
            else:
                state = load_state(root)
                if args.command == 'status':
                    result = status(state)
                elif args.command == 'scan':
                    result = []
                    for p in args.paths:
                        key = sha(p.read_bytes())
                        existing = state['documents'].get(key)
                        pending = state['pending'].get(key)
                        result.append({'path': str(p.resolve()), 'hash': key,
                                       'state': 'recorded' if existing else 'pending' if pending else 'new',
                                       'existing': existing, 'extraction': pending})
                elif args.command == 'lookup':
                    result = [charge_view(r, c) for r, c in all_charges(state)
                              if (not args.amount or c['amount'] == number(money(args.amount)))
                              and (not args.merchant or norm(args.merchant) in norm(c['merchant']))]
                elif args.command == 'apply':
                    result = process_batch(root, state, load_json(args.batch), args.batch.resolve().parent)
                    if result['added_charges'] or result['attached_images'] or result['pending'] or load_json(args.batch).get('legacy_updates'):
                        commit(root, state)
                    result['ledger'] = status(state)
                else:
                    commit(root, state)
                    result = status(state)
            print(json.dumps(result, ensure_ascii=False, indent=2))
    except (ValueError, FileNotFoundError, PermissionError, KeyError) as error:
        print(json.dumps({'error': str(error)}, ensure_ascii=False), file=sys.stderr)
        return 1
    return 0


# The runtime is loaded by path so importlib-based callers need no sys.path changes.
import importlib.util as _import_util
_runtime_path = Path(__file__).with_name('cross_agent.py')
_runtime_spec = _import_util.spec_from_file_location('ledger_cross_agent_' + __name__, _runtime_path)
_runtime_module = _import_util.module_from_spec(_runtime_spec)
_runtime_spec.loader.exec_module(_runtime_module)
_runtime_module.install(globals(), 'cims')


if __name__ == '__main__':
    raise SystemExit(main())
