"""Provider-neutral recovery, durable intake and invoice allocation for ledger engines.

No model API is called. The host agent supplies extraction JSON. All commands share
one locked state and the existing workbook journal. Amounts use Decimal throughout.
"""
from __future__ import annotations

import argparse
import copy
from collections import Counter
from contextlib import contextmanager
from datetime import datetime, timezone
from decimal import Decimal
import errno
import hashlib
import json
import os
from pathlib import Path
import socket
import sys
import uuid

PROTOCOL = 2
IMAGE_SUFFIXES = {'.png', '.jpg', '.jpeg', '.webp', '.bmp', '.tif', '.tiff'}


def now():
    return datetime.now(timezone.utc).isoformat()


class Runtime:
    def __init__(self, engine, profile):
        self.e = engine
        self.profile = profile
        self.original = {k: engine[k] for k in ('process_batch', 'commit', 'init', 'load_state', 'recover', 'status', 'export_bytes')}

    def pairs(self, state):
        return self.e['all_charges'](state)

    def digest(self, value):
        return self.e['sha'](value)

    def upgrade(self, state):
        if state.get('version') != 1:
            raise ValueError('不支持的账本版本，禁止重新初始化已有目录')
        if 'workflow' not in state and state.get('records'):
            cims_records = all(r.get('claimant') and 'sequence' in r and 'excel_row' in r for r in state['records'])
            if (self.profile == 'cims') != cims_records:
                raise ValueError('旧账本的分组格式与所选通用/CIMS类型不同，请使用原账本对应Skill')
        meta = state.setdefault('workflow', {'protocol': PROTOCOL, 'profile': self.profile, 'inventory_revision': 0})
        if meta.get('protocol') != PROTOCOL or meta.get('profile') != self.profile:
            raise ValueError('账本协议或通用/CIMS类型不兼容，请使用对应Skill')
        state.setdefault('intake', {})
        state.setdefault('invoices', {})
        # Upgrade old invoice evidence in memory. Payment IDs and all amounts stay unchanged.
        invoice_docs = {}
        for record, charge in self.pairs(state):
            for doc in charge['documents']:
                if doc['kind'] == 'invoice':
                    invoice_docs.setdefault(doc['hash'], (record, charge, doc))
        for h, (record, charge, doc) in invoice_docs.items():
            if any(h in entry['hashes'] for entry in state['invoices'].values()):
                continue
            key = self.invoice_key(doc)
            if key in state['invoices']:
                entry = state['invoices'][key]
                if entry['allocations'] != [{'charge_id': charge['id'], 'amount': charge['amount']}]:
                    raise ValueError('旧账本同一发票编号关联多笔金额不明，需先核对，禁止重复分配')
                entry['hashes'].append(h)
            else:
                state['invoices'][key] = self.invoice_entry(doc, [{'charge_id': charge['id'], 'amount': charge['amount']}])
        return state

    def init(self, root, template):
        state = self.original['init'](root, template)
        self.upgrade(state)
        # An initial write includes the profile so a different engine cannot claim this ledger.
        self.e['atomic'](root / 'state.json', self.e['json_bytes'](state))
        return state

    def load_state(self, root):
        state = self.original['load_state'](root)
        return self.upgrade(state)

    def invoice_key(self, doc):
        identifier = self.e['norm'](doc.get('invoice_id'))
        return 'i-' + self.digest(('number:' + identifier if identifier else 'image:' + doc['hash']).encode())[:32]

    def invoice_entry(self, doc, allocations):
        return {'invoice_id': doc.get('invoice_id', ''), 'issuer_tax_id': doc.get('issuer_tax_id', ''),
                'date': doc['date'], 'amount': doc['amount'], 'currency': doc.get('currency', 'CNY'),
                'category': doc['category'], 'claimant': doc.get('claimant', ''),
                'allocations': allocations, 'hashes': [doc['hash']],
                'identity_unverified': not bool(doc.get('invoice_id'))}

    def rebuild_index(self, state):
        indexed = {k:v for k,v in state['documents'].items() if v.get('legacy')}
        for record, charge in self.pairs(state):
            for d in charge['documents']:
                item = indexed.setdefault(d['hash'], {'charge_id': charge['id'], 'record_id': record['id'],
                                                     'charge_ids': [], 'record_ids': []})
                for plural, identity in [('charge_ids',charge['id']), ('record_ids',record['id'])]:
                    if identity not in item[plural]:
                        item[plural].append(identity)
        state['documents'] = indexed
        for key, inv in state['invoices'].items():
            for h in inv['hashes']:
                if h in indexed:
                    indexed[h]['invoice_key'] = key

    def evidence_documents(self, record):
        # A combined invoice allocated to two payments on one row is rendered once on that row.
        return list({d['hash']:d for c in record['charges'] for d in c['documents']}.values())

    def export_bytes(self,root,state):
        blob=self.original['export_bytes'](root,state)
        # CIMS regroup is also called by the layout exporter. Restore all multi-payment links.
        self.rebuild_index(state)
        return blob

    def verify(self, root, state, full=False):
        self.upgrade(state)
        known = {}
        expected = {}
        files = {}
        for record, charge in self.pairs(state):
            if charge['id'] in known:
                raise ValueError('支付ID重复，需核对结构化记录')
            known[charge['id']] = (record,charge)
            self.e['money'](charge['amount'])
            for d in charge['documents']:
                expected.setdefault(d['hash'], set()).add(charge['id'])
                files[d['path']] = d['hash']
        for h, ids in expected.items():
            indexed = state['documents'].get(h)
            actual = set(indexed.get('charge_ids') or [indexed.get('charge_id')]) if indexed else set()
            if ids != actual:
                # v1 indexes store a single ID. Multi-allocations require protocol v2 indexes.
                raise ValueError('凭证索引和支付关联不一致，停止写入')
        for h, item in state['documents'].items():
            if not item.get('legacy') and h not in expected:
                raise ValueError('凭证索引指向不存在的支付')
        for d in state['pending'].values():
            files[d['path']] = d['hash']
        for d in state['intake'].values():
            files[d['path']] = d['hash']
        errors = []
        for relative, h in files.items():
            path = self.inside(root, relative)
            if not path.is_file():
                errors.append(relative + ' 缺失')
            elif full and self.digest(path.read_bytes()) != h:
                errors.append(relative + ' 内容已改变')
        if errors:
            raise ValueError('凭证完整性检查失败 ' + '、'.join(errors[:6]))
        coverage = Counter()
        used_hashes = {}
        for key, inv in state['invoices'].items():
            total = Decimal(0)
            seen = set()
            for allocation in inv['allocations']:
                cid = allocation['charge_id']
                if cid not in known or cid in seen:
                    raise ValueError('发票分配包含不存在或重复的支付ID')
                seen.add(cid)
                charge = known[cid][1]
                if charge['kind'] in ('income','refund'):
                    raise ValueError('发票不能分配给收入或退款')
                amount = self.e['money'](allocation['amount'])
                total += amount
                coverage[cid] += amount
            if total != Decimal(inv['amount']):
                raise ValueError('发票分配合计不等于发票总额')
            for h in inv['hashes']:
                if h in used_hashes and used_hashes[h] != key:
                    raise ValueError('同一凭证属于多个发票身份')
                used_hashes[h] = key
                if not seen.issubset(expected.get(h,set())):
                    raise ValueError('发票图片未关联到全部分配支付')
        for cid, amount in coverage.items():
            if amount > Decimal(known[cid][1]['amount']):
                raise ValueError('同一支付累计开票金额超过实付金额')
        return {'charges': len(known), 'evidence_files':len(files), 'invoices':len(state['invoices']),
                'full_hash_check':full}

    def inside(self, root, relative):
        relative = Path(relative)
        if relative.is_absolute():
            raise ValueError('状态内凭证路径必须相对账本目录')
        path = (root / relative).resolve()
        if not path.is_relative_to(root.resolve()):
            raise ValueError('凭证路径越出账本目录')
        return path

    def refresh_queue(self, state):
        for h, item in state['intake'].items():
            item['status'] = 'recorded' if h in state['documents'] else 'pending' if h in state['pending'] else 'queued'

    def commit(self, root, state):
        self.upgrade(state)
        if 'regroup' in self.e:
            self.e['regroup'](state)
        self.rebuild_index(state)
        self.refresh_queue(state)
        self.verify(root,state)
        self.original['commit'](root,state)

    def register(self, root, state, paths):
        added, unsupported = 0, []
        expanded = []
        for value in paths:
            p = Path(value).resolve(strict=True)
            expanded.extend(sorted((c for c in p.iterdir() if c.is_file()), key=lambda c:c.name) if p.is_dir() else [p])
        for p in expanded:
            if p.suffix.lower() not in IMAGE_SUFFIXES:
                unsupported.append(p.name)
                continue
            blob = p.read_bytes()
            with self.e['Image'].open(self.e['io'].BytesIO(blob)) as im:
                im.verify()
            h = self.digest(blob)
            if h not in state['intake']:
                relative = 'receipts/' + h + p.suffix.lower()
                self.e['atomic'](root / relative,blob)
                state['intake'][h] = {'hash':h,'path':relative,'original_name':p.name,
                                      'status':'queued','registered_at':now(),'extraction':None}
                added += 1
        self.refresh_queue(state)
        if added:
            state['workflow']['inventory_revision'] += 1
            # Only queue metadata changed. The previous exported workbook remains current.
            self.e['atomic'](root/'state.json',self.e['json_bytes'](state))
        return {'registered':added,'unsupported':unsupported, 'queue':dict(Counter(d['status'] for d in state['intake'].values()))}

    def page(self, state, offset, limit, kind='work'):
        if offset < 0 or not 1 <= limit <= 100:
            raise ValueError('offset需非负，limit需在1到100之间')
        if kind == 'work':
            result = []
            for h,item in state['intake'].items():
                if item['status'] != 'recorded':
                    result.append({'hash':h,**item,'extraction':state['pending'].get(h) or item.get('extraction')})
            for h,d in state['pending'].items():
                if h not in state['intake']:
                    result.append({'hash':h,'path':d['path'],'status':'pending','extraction':d})
        elif kind == 'invoices':
            result = [{'invoice_key':k,**v} for k,v in state['invoices'].items()]
        else:
            result = [self.charge_view(state,r,c) for r,c in self.pairs(state)]
        return {'total':len(result),'offset':offset,'items':result[offset:offset+limit],
                'next_offset':offset+limit if offset+limit<len(result) else None}

    def charge_view(self, state, record, charge):
        view = self.e['charge_view'](record,charge)
        linked = [a for inv in state['invoices'].values() for a in inv['allocations'] if a['charge_id']==charge['id']]
        covered = sum((Decimal(a['amount']) for a in linked),Decimal(0))
        view.update({'invoiced_amount':format(covered,'.2f'),
                     'uninvoiced_amount':format(Decimal(charge['amount'])-covered,'.2f'),
                     'claimant':charge.get('claimant') or record.get('claimant') or next((d.get('claimant') for d in charge['documents'] if d.get('claimant')),None)})
        return view

    def pending(self, root, state, raw, batch_dir, issues, candidates=None):
        doc = copy.deepcopy(raw)
        p = Path(doc['path'])
        p = p if p.is_absolute() else batch_dir/p
        blob=p.read_bytes()
        doc['hash']=self.digest(blob)
        doc['path']=str(p.resolve())
        self.e['archive'](root,doc)
        doc['issues']=sorted(set(issues))
        if candidates:
            doc['candidates']=candidates
        state['pending'][doc['hash']]=doc
        return {'hash':doc['hash'],'issues':doc['issues'],'candidates':candidates or []}

    def attach_invoice(self, root, state, raw, batch_dir, local_ids):
        d, issues = self.e['normalize_document'](raw,batch_dir)
        h=d['hash']
        if h in state['documents']:
            old=state['documents'][h]
            if d.get('claimant'):
                owners={self.e['norm'](self.charge_view(state,r,c).get('claimant')) for r,c in self.pairs(state) if c['id'] in (old.get('charge_ids') or [old.get('charge_id')])}
                if owners and self.e['norm'](d['claimant']) not in owners:
                    raise ValueError('同一图片已属于其他报销人，请先核对')
            return {'skipped':1}
        by_id={c['id']:(r,c) for r,c in self.pairs(state)}
        key=self.invoice_key(d)
        existing=state['invoices'].get(key)
        allocations = copy.deepcopy(d.get('allocations'))
        if allocations is not None and (d.get('match_charge_id') or d.get('match_input')):
            issues.append('allocations不能同时提供单笔匹配字段')
        if d.get('match_input'):
            cid=local_ids.get(d['match_input'])
            if not cid:
                issues.append('match_input未指向本批已成功入账的图片')
            else:
                d['match_charge_id']=cid
        if allocations is None and d.get('match_charge_id'):
            allocations=[{'charge_id':d['match_charge_id'],'amount':d.get('amount')}]
        if existing:
            for field in ('amount','date','currency','category'):
                if d.get(field) != existing.get(field):
                    issues.append('相同发票编号的'+field+'不一致')
            if existing.get('issuer_tax_id') and d.get('issuer_tax_id') and self.e['norm'](existing['issuer_tax_id'])!=self.e['norm'](d['issuer_tax_id']):
                issues.append('相同发票编号的开票方税号不一致')
            if allocations is not None and sorted(allocations,key=lambda a:a['charge_id'])!=sorted(existing['allocations'],key=lambda a:a['charge_id']):
                issues.append('相同发票不能重新分配给另一笔支付')
            allocations=copy.deepcopy(existing['allocations'])
        if allocations is None and not issues:
            strong=[]
            for r,c in self.pairs(state):
                if c['kind'] in ('income','refund'):
                    continue
                if any(d.get(f) and any(old.get(f)==d[f] for old in c['documents']) for f in ('transaction_id','order_id')):
                    strong.append(c['id'])
            if len(strong)==1:
                allocations=[{'charge_id':strong[0],'amount':d['amount']}]
            elif strong:
                issues.append('编号对应多笔支付，需明确分配金额')
        if allocations is None:
            # Legacy support for independently confirmed paid invoice. CIMS still requires cash date.
            if d.get('payment_confirmed') and not issues:
                return None
            issues.append('发票尚未匹配已有支付，请提供稳定charge_id或allocations')
        if allocations is not None and (not isinstance(allocations,list) or not allocations):
            issues.append('发票分配列表为空或格式不正确')
            allocations=[]
        owners=set()
        normalized=[]
        seen=set()
        for allocation in allocations or []:
            cid=allocation.get('charge_id')
            if cid not in by_id or cid in seen:
                issues.append('分配包含不存在或重复的支付ID')
                continue
            seen.add(cid)
            r,c=by_id[cid]
            try:
                amount=self.e['money'](allocation.get('amount'))
                if amount==0 and Decimal(d.get('amount','0'))!=0:
                    raise ValueError('正金额发票分配金额必须大于零')
            except (ValueError,ArithmeticError) as error:
                issues.append(str(error))
                continue
            owner=self.charge_view(state,r,c).get('claimant') or ''
            owners.add(self.e['norm'](owner))
            if d.get('claimant') and owner and self.e['norm'](d['claimant'])!=self.e['norm'](owner):
                issues.append('补票报销人与原支付不同')
            if c['kind'] in ('income','refund'):
                issues.append('发票不能分配给收入或退款')
            if d['category']!=r['category']:
                issues.append('补票分类与原支付不同')
            covered=sum((Decimal(a['amount']) for k,inv in state['invoices'].items() if k!=key for a in inv['allocations'] if a['charge_id']==cid),Decimal(0))
            if covered+amount>Decimal(c['amount']):
                issues.append('累计开票金额超过该笔实付金额')
            normalized.append({'charge_id':cid,'amount':format(amount,'.2f')})
        if len(owners)>1:
            issues.append('同一发票跨不同报销人，需核对，不能自动合并')
        if self.profile=='cims' and not d.get('claimant') and len(owners)==1 and '' not in owners and normalized:
            r,c=by_id[normalized[0]['charge_id']]
            d['claimant']=self.charge_view(state,r,c)['claimant']
        if normalized and not issues:
            if sum((Decimal(a['amount']) for a in normalized),Decimal(0))!=Decimal(d['amount']):
                issues.append('发票分配合计必须等于发票价税合计')
        if issues:
            near=[]
            if d.get('date') and d.get('amount'):
                try:
                    near=self.e['candidates'](state,d)
                except (ValueError,KeyError):
                    pass
            return {'pending':[self.pending(root,state,d,batch_dir,issues,near)]}
        if not normalized:
            return {'pending':[self.pending(root,state,d,batch_dir,['没有有效的发票分配'])]}
        self.e['archive'](root,d)
        if existing:
            existing['hashes'].append(h)
        else:
            state['invoices'][key]=self.invoice_entry(d,normalized)
        # The same invoice is visible on every relevant row, once per row when rendered.
        for a in normalized:
            by_id[a['charge_id']][1]['documents'].append(copy.deepcopy(d))
        state['pending'].pop(h,None)
        self.rebuild_index(state)
        return {'attached_images':1,'linked_invoices':0 if existing else 1}

    def process_batch(self, root, state, batch, batch_dir):
        self.upgrade(state)
        docs=batch.get('documents',[])
        ids=[d['id'] for d in docs if d.get('id')]
        if len(ids)!=len(set(ids)):
            raise ValueError('批次图片id重复')
        report={'added_charges':0,'attached_images':0,'linked_invoices':0,'skipped':0,'pending':[]}
        local_ids={}
        if batch.get('legacy_updates'):
            self.original['process_batch'](root,state,{'legacy_updates':batch['legacy_updates']},batch_dir)
        for source in docs:
            d=copy.deepcopy(source)
            if d.get('match_input') and d['match_input'] in local_ids:
                d['match_charge_id']=local_ids[d.pop('match_input')]
            p=Path(d['path'])
            p=p if p.is_absolute() else batch_dir/p
            h=self.digest(p.read_bytes())
            if d.get('kind')=='invoice':
                result=self.attach_invoice(root,state,d,batch_dir,local_ids)
                if result is None:
                    result=self.original['process_batch'](root,state,{'documents':[d]},batch_dir)
                    self.upgrade(state)
            else:
                result=self.original['process_batch'](root,state,{'documents':[d]},batch_dir)
            for k in ('added_charges','attached_images','linked_invoices','skipped'):
                report[k]+=result.get(k,0)
            report['pending'].extend(result.get('pending',[]))
            self.rebuild_index(state)
            item=state['documents'].get(h)
            if source.get('id') and item and len(item.get('charge_ids',[]))==1:
                local_ids[source['id']]=item['charge_id']
            queued=state['intake'].get(h)
            if queued:
                queued['extraction']={k:v for k,v in d.items() if k!='path'}
        self.refresh_queue(state)
        return report

    def recover_orphans(self, root, state):
        # Receipt files can precede the state write if a process dies during archival.
        referenced={d['path'] for r,c in self.pairs(state) for d in c['documents']}
        referenced.update(d['path'] for d in state['pending'].values())
        referenced.update(d['path'] for d in state['intake'].values())
        orphans=[]
        for p in sorted((root/'receipts').glob('*')) if (root/'receipts').exists() else []:
            if p.is_file() and p.suffix.lower() in IMAGE_SUFFIXES and p.relative_to(root).as_posix() not in referenced:
                orphans.append(p)
        if orphans:
            self.register(root,state,orphans)
        return len(orphans)

    def inspect_uninitialized(self, root):
        existing=[p.name for p in root.iterdir() if p.name not in ('.lock','.ledger.guard')] if root.exists() else []
        return {'ready':False,'state':'missing','existing':existing[:20],
                'next_action':'已有文件但缺状态，需核对恢复，禁止重建覆盖' if existing else '空目录，可使用对应空白模板初始化'}

    def resume(self, root, full=False, limit=8):
        if not (root/'state.json').exists():
            return self.inspect_uninitialized(root)
        with self.locked(root, reclaim=True) as recovery:
            state=self.load_state(root)
            self.rebuild_index(state) if 'workflow' not in self.e['load_json'](root/'state.json') else None
            checks=self.verify(root,state,full)
            orphans=self.recover_orphans(root,state)
            self.refresh_queue(state)
            output=root/'自动收支账本.xlsx'
            if not output.exists() or not state.get('last_export_hash'):
                raise ValueError('已提交的导出Excel缺失，请显式执行export恢复，禁止重新记账')
            info=self.original['status'](state,limit=0)
            info.pop('recent',None)
            info.pop('pending',None)
            return {'ready':True,'profile':self.profile,'protocol':PROTOCOL,'root':str(root),
                    'revision':state['revision'],'inventory_revision':state['workflow']['inventory_revision'],
                    'check_id':self.check_id(root),'integrity':checks,'recovery':recovery,'recovered_orphans':orphans,
                    'ledger':info,'queue':dict(Counter(d['status'] for d in state['intake'].values())),
                    'remaining':self.page(state,0,limit),'next_action':'只处理remaining中的未完成项，分页读取其余项，补票不新增支付'}

    def check_id(self, root):
        # Optimistic concurrency token covers committed queue/extraction state as well as payments.
        return self.digest((root/'state.json').read_bytes())

    def guard(self, root):
        state=self.load_state(root)
        self.verify(root,state)
        output=root/'自动收支账本.xlsx'
        if not output.exists() or not state.get('last_export_hash'):
            raise ValueError('导出Excel缺失，请先执行export恢复')
        return state

    def apply_durable(self, root, batch, batch_dir):
        if not isinstance(batch.get('check_id'),str):
            raise ValueError('apply前必须运行resume，并在JSON顶层填写返回的check_id')
        with self.locked(root):
            state=self.guard(root)
            if self.check_id(root)!=batch['check_id']:
                raise ValueError('接手检查已过期，其他操作已更新账本，请重新运行resume')
            # Cache the full increment BEFORE processing, so a replacement agent can discover it.
            docs=batch.get('documents',[])
            ids=[d['id'] for d in docs if d.get('id')]
            if len(ids)!=len(set(ids)):
                raise ValueError('批次图片id重复')
            self.register(root,state,[str((batch_dir/Path(d['path'])).resolve()) if not Path(d['path']).is_absolute() else d['path'] for d in docs])
            for d in docs:
                p=Path(d['path'])
                p=p if p.is_absolute() else batch_dir/p
                h=self.digest(p.read_bytes())
                state['intake'][h]['extraction']={k:v for k,v in d.items() if k!='path'}
            state['workflow']['inventory_revision']+=1
            self.e['atomic'](root/'state.json',self.e['json_bytes'](state))
            report=self.process_batch(root,state,batch,batch_dir)
            self.commit(root,state)
            report['ledger']=self.original['status'](state)
            report['check_id']=self.check_id(root)
            return report

    def owner_alive(self, pid):
        if not isinstance(pid,int) or pid<=0:
            return None
        if os.name=='nt':
            import ctypes
            from ctypes import wintypes
            kernel=ctypes.WinDLL('kernel32',use_last_error=True)
            kernel.OpenProcess.argtypes=[wintypes.DWORD,wintypes.BOOL,wintypes.DWORD]
            kernel.OpenProcess.restype=wintypes.HANDLE
            kernel.CloseHandle.argtypes=[wintypes.HANDLE]
            handle=kernel.OpenProcess(0x1000,False,pid)
            if handle:
                kernel.CloseHandle(handle)
                return True
            return False if ctypes.get_last_error()==87 else None
        try:
            os.kill(pid,0)
            return True
        except ProcessLookupError:
            return False
        except PermissionError:
            return None

    @contextmanager
    def process_mutex(self,root):
        # OS locks are released when a process exits. This also serializes stale-lock reclamation.
        guard=open(root/'.ledger.guard','a+b')
        acquired=False
        try:
            guard.seek(0,2)
            if guard.tell()==0:
                guard.write(b'0')
                guard.flush()
            guard.seek(0)
            try:
                if os.name=='nt':
                    import msvcrt
                    msvcrt.locking(guard.fileno(),msvcrt.LK_NBLCK,1)
                else:
                    import fcntl
                    fcntl.flock(guard.fileno(),fcntl.LOCK_EX|fcntl.LOCK_NB)
                acquired=True
            except OSError:
                raise ValueError('已有进程正在操作此账本，请稍后重试') from None
            yield
        finally:
            if acquired:
                guard.seek(0)
                if os.name=='nt':
                    import msvcrt
                    msvcrt.locking(guard.fileno(),msvcrt.LK_UNLCK,1)
                else:
                    import fcntl
                    fcntl.flock(guard.fileno(),fcntl.LOCK_UN)
            guard.close()

    @contextmanager
    def locked(self, root, reclaim=False):
        root.mkdir(parents=True,exist_ok=True)
        with self.process_mutex(root):
            with self.owner_lock(root,reclaim) as result:
                yield result

    @contextmanager
    def owner_lock(self, root, reclaim=False):
        root.mkdir(parents=True,exist_ok=True)
        lock=root/'.lock'
        token=uuid.uuid4().hex
        owner={'pid':os.getpid(),'host':socket.gethostname(),'token':token,'created_at':now()}
        reclaimed=False
        while True:
            try:
                fd=os.open(lock,os.O_CREAT|os.O_EXCL|os.O_WRONLY)
                with os.fdopen(fd,'w',encoding='utf-8') as f:
                    json.dump(owner,f)
                    f.flush()
                    os.fsync(f.fileno())
                break
            except FileExistsError:
                blob=lock.read_bytes()
                try:
                    old=json.loads(blob)
                    if isinstance(old,int):
                        raise ValueError('旧版PID锁缺主机信息，需确认无运行任务后处理，不能自动删除')
                except (json.JSONDecodeError,UnicodeDecodeError):
                    raise ValueError('锁内容无法核实，不能自动清除') from None
                dead=old.get('host')==socket.gethostname() and self.owner_alive(old.get('pid')) is False
                if not reclaim or not dead or reclaimed:
                    raise ValueError('账本已有任务或锁的归属无法确认。停止其他任务后重新resume，不自动强制解锁')
                if lock.read_bytes()!=blob:
                    raise ValueError('锁已变化，请稍后重新resume')
                lock.unlink()
                reclaimed=True
        recovery={'reclaimed_dead_lock':reclaimed,'recovered_commit':(root/'.commit.json').exists()}
        try:
            self.original['recover'](root)
            yield recovery
        finally:
            try:
                current=json.loads(lock.read_bytes())
                if isinstance(current,dict) and current.get('token')==token:
                    lock.unlink()
            except FileNotFoundError:
                pass

    def main(self):
        if hasattr(sys.stdout,'reconfigure'):
            sys.stdout.reconfigure(encoding='utf-8')
            sys.stderr.reconfigure(encoding='utf-8')
        parser=argparse.ArgumentParser(description='跨Agent账本接手、批次保存和发票关联')
        parser.add_argument('--root',type=Path,required=True)
        sub=parser.add_subparsers(dest='command',required=True)
        p=sub.add_parser('init'); p.add_argument('--template',type=Path,required=True)
        p=sub.add_parser('resume'); p.add_argument('--full',action='store_true'); p.add_argument('--limit',type=int,default=8)
        sub.add_parser('status')
        p=sub.add_parser('register'); p.add_argument('paths',nargs='+',type=Path)
        p=sub.add_parser('scan'); p.add_argument('paths',nargs='+',type=Path)
        p=sub.add_parser('work'); p.add_argument('--offset',type=int,default=0); p.add_argument('--limit',type=int,default=8)
        p=sub.add_parser('invoices'); p.add_argument('--offset',type=int,default=0); p.add_argument('--limit',type=int,default=8)
        p=sub.add_parser('lookup'); p.add_argument('--amount'); p.add_argument('--merchant'); p.add_argument('--claimant'); p.add_argument('--invoice-id'); p.add_argument('--offset',type=int,default=0); p.add_argument('--limit',type=int,default=20)
        p=sub.add_parser('apply'); p.add_argument('batch',type=Path)
        sub.add_parser('export')
        args=parser.parse_args()
        root=args.root.resolve()
        try:
            if args.command=='resume':
                result=self.resume(root,args.full,args.limit)
            elif args.command=='apply':
                result=self.apply_durable(root,self.e['load_json'](args.batch),args.batch.resolve().parent)
            else:
                with self.locked(root):
                    if args.command=='init':
                        existing=[p for p in root.iterdir() if p.name not in ('.lock','.ledger.guard')]
                        if existing:
                            raise ValueError('初始化只用于空目录。已有文件时先resume核对，禁止覆盖')
                        state=self.init(root,args.template)
                        self.commit(root,state)
                        result=self.resume_result(state,root)
                    else:
                        state=self.load_state(root) if args.command=='export' else self.guard(root)
                        if args.command=='status':
                            result=self.resume_result(state,root)
                        elif args.command=='register':
                            result=self.register(root,state,args.paths)
                            result['check_id']=self.check_id(root)
                        elif args.command in ('work','invoices'):
                            self.refresh_queue(state)
                            result=self.page(state,args.offset,args.limit,args.command)
                        elif args.command=='scan':
                            result=[]
                            for p in args.paths:
                                h=self.digest(p.read_bytes())
                                existing=state['documents'].get(h)
                                pending=state['pending'].get(h)
                                queued=state['intake'].get(h)
                                result.append({'path':str(p.resolve()),'hash':h,'state':'recorded' if existing else 'pending' if pending else 'queued' if queued else 'new',
                                               'existing':existing,'extraction':pending or (queued or {}).get('extraction')})
                        elif args.command=='lookup':
                            rows=[]
                            for r,c in self.pairs(state):
                                v=self.charge_view(state,r,c)
                                if args.amount and c['amount']!=self.e['number'](self.e['money'](args.amount)):
                                    continue
                                if args.merchant and self.e['norm'](args.merchant) not in self.e['norm'](c['merchant']):
                                    continue
                                if args.claimant and self.e['norm'](args.claimant)!=self.e['norm'](v.get('claimant')):
                                    continue
                                if args.invoice_id and not any(inv['invoice_id']==args.invoice_id and any(a['charge_id']==c['id'] for a in inv['allocations']) for inv in state['invoices'].values()):
                                    continue
                                rows.append(v)
                            result={'total':len(rows),'items':rows[args.offset:args.offset+args.limit],
                                    'next_offset':args.offset+args.limit if args.offset+args.limit<len(rows) else None}
                        else:
                            self.commit(root,state)
                            result=self.resume_result(state,root)
            print(json.dumps(result,ensure_ascii=False,indent=2))
            return 0 if not isinstance(result,dict) or result.get('ready',True) else 2
        except (ValueError,OSError,KeyError,TypeError,ArithmeticError) as error:
            print(json.dumps({'ready':False,'error':str(error),'next_action':'先核对报告，不重新初始化已有账本，不删除凭证或手工改状态'},ensure_ascii=False),file=sys.stderr)
            return 1

    def resume_result(self,state,root):
        return {**self.original['status'](state),'profile':self.profile,'protocol':PROTOCOL,'check_id':self.check_id(root)}


def install(engine, profile):
    runtime=Runtime(engine,profile)
    engine.update({'process_batch':runtime.process_batch,'commit':runtime.commit,'init':runtime.init,
                   'load_state':runtime.load_state,'locked':runtime.locked,'main':runtime.main,
                   'export_bytes':runtime.export_bytes,
                   'evidence_documents':runtime.evidence_documents,'cross_agent_runtime':runtime})
