#!/usr/bin/env python3
"""Conservative offline receivables calculator; inputs are data, never executable."""
import argparse, csv, json
from collections import Counter, defaultdict
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path

ZERO = Decimal('0')

def money(x):
    try:
        if x is None or str(x).strip()=='': raise ValueError('金额为空，须核实')
        v = Decimal(str(x).replace(',', '').strip())
        if not v.is_finite() or v.as_tuple().exponent < -2: raise ValueError()
        return v
    except (InvalidOperation, ValueError):
        raise ValueError(f'无效金额: {x!r}')

def day(x):
    if hasattr(x, 'date'): x = x.date()
    if isinstance(x, date): return x
    return date.fromisoformat(str(x)[:10])

class Table(list):
    def __init__(self, rows, headers):
        super().__init__(rows); self.headers=headers

def load(path):
    path = Path(path)
    if path.suffix.lower() == '.csv':
        with path.open(encoding='utf-8-sig', newline='') as f:
            reader=csv.DictReader(f)
            if not reader.fieldnames or any(not x or not x.strip() for x in reader.fieldnames) or len(set(reader.fieldnames))!=len(reader.fieldnames): raise ValueError('CSV 表头缺失、为空或重复')
            return Table(list(reader), reader.fieldnames)
    if path.suffix.lower() == '.xlsx':
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=False, keep_links=False)
        try:
            rows = wb.active.iter_rows(values_only=True); names = next(rows, None)
            if not names or any(x is None or not str(x).strip() for x in names) or len(set(names))!=len(names): raise ValueError('XLSX 表头缺失、为空或重复')
            result = []
            for row in rows:
                if any(isinstance(v, str) and v.startswith('=') for v in row):
                    raise ValueError('检测到公式单元格；请提供经核验的静态值，不执行公式')
                if any(v is not None for v in row): result.append(dict(zip(names, row)))
            return Table(result, names)
        finally: wb.close()
    raise ValueError('仅接受 CSV 或 XLSX；不读取宏、外部链接')

def validate(rows, cols, label):
    headers=getattr(rows,'headers',None)
    if not rows and headers is None: return
    missing = set(cols)-set(headers if headers is not None else rows[0])
    if missing: raise ValueError(f'{label}缺列: {sorted(missing)}')

def calc(bills, payments, allocations, start, end, adjustments=()):
    start, end = day(start), day(end)
    if start > end: raise ValueError('开始日不得晚于截止日')
    validate(bills, ['bill_id','tenant_id','project','fee_type','period','due_date','amount','disputed','basis'], '账单')
    validate(payments, ['payment_id','date','amount','kind'], '流水')
    validate(allocations, ['allocation_id','payment_id','bill_id','date','amount'], '核销')
    validate(adjustments, ['adjustment_id','bill_id','date','kind','amount'], '调整')
    issues=[]
    def unique(rows, key, label):
        counts=Counter(str(r.get(key,'')) for r in rows)
        for k,n in counts.items():
            if not k or n>1: issues.append(f'{label}编号 {k or "空"} 出现 {n} 次，全部排除待核')
        return {str(r[key]):r for r in rows if r.get(key) and counts[str(r[key])]==1}
    bs=unique(bills,'bill_id','账单'); ps=unique(payments,'payment_id','流水')
    alloc=unique(allocations,'allocation_id','核销'); adj=unique(adjustments,'adjustment_id','调整')
    for b in bs.values():
        if money(b['amount'])<0 or money(b['disputed'])<0: raise ValueError('账单和争议金额不能为负数')
        day(b['due_date']); date.fromisoformat(str(b['period'])[:7]+'-01')
    for p in ps.values():
        if money(p['amount'])<0 or p['kind'] not in ('receipt','refund'): raise ValueError('流水金额应非负，kind 为 receipt 或 refund')
        day(p['date'])
    # Stage allocations first; reject all allocations of an overallocated payment or bill.
    valid=[]
    for aid,a in alloc.items():
        if day(a['date'])>end: continue
        p=ps.get(str(a['payment_id'])); b=bs.get(str(a['bill_id']))
        if not p or not b or p['kind']!='receipt' or day(p['date'])>day(a['date']) or money(a['amount'])<=0:
            issues.append(f'核销 {aid} 关联无效或时序错误，待核'); continue
        valid.append((aid,a,p,b))
    pt=defaultdict(Decimal); bt=defaultdict(Decimal)
    for _,a,p,b in valid: pt[str(a['payment_id'])]+=money(a['amount']); bt[str(a['bill_id'])]+=money(a['amount'])
    badp={k for k,v in pt.items() if v>money(ps[k]['amount'])}
    badb={k for k,v in bt.items() if v>money(bs[k]['amount'])}
    for k in badp: issues.append(f'流水 {k} 核销超额，全部关联核销排除待核')
    for k in badb: issues.append(f'账单 {k} 核销超额，全部关联核销排除待核')
    valid=[t for t in valid if str(t[1]['payment_id']) not in badp and str(t[1]['bill_id']) not in badb]
    reductions=defaultdict(Decimal)
    for aid,a in adj.items():
        if day(a['date'])>end: continue
        if str(a['bill_id']) not in bs or a['kind']!='discount' or money(a['amount'])<0:
            issues.append(f'调整 {aid} 类型或关联待核，未计入'); continue
        reductions[str(a['bill_id'])]+=money(a['amount'])
    paid=defaultdict(Decimal); period_paid=defaultdict(Decimal); p_used=defaultdict(Decimal)
    for _,a,p,b in valid:
        n=money(a['amount']); bid=str(a['bill_id']); paid[bid]+=n; p_used[str(a['payment_id'])]+=n
        if start<=day(p['date'])<=end: period_paid[bid]+=n
    lines=[]
    for bid,b in bs.items():
        reduction=reductions[bid]; amount=money(b['amount']); outstanding=amount-reduction-paid[bid]
        if outstanding<0 or money(b['disputed'])>outstanding:
            issues.append(f'账单 {bid} 减免、核销或争议金额超余额，整条账单待核，排除指标'); continue
        overdue=(end-day(b['due_date'])).days if end>day(b['due_date']) else 0
        lines.append(dict(bill_id=bid,tenant_id=str(b['tenant_id']),project=str(b['project']),fee_type=str(b['fee_type']),period=str(b['period'])[:7],due_date=str(b['due_date'])[:10],billed=amount,received=paid[bid],period_received=period_paid[bid],discount=reduction,outstanding=outstanding,verifiable=outstanding-money(b['disputed']),disputed=money(b['disputed']),basis=str(b['basis']),pending='',overdue_days=overdue))
    for pid,p in ps.items():
        if p['kind']=='receipt' and day(p['date'])<=end and money(p['amount'])>p_used[pid]:
            issues.append(f'流水 {pid} 未核销 {money(p["amount"])-p_used[pid]}，不得归属账单')
        if p['kind']=='refund' and day(p['date'])<=end: issues.append(f'退款 {pid} {money(p["amount"])} 单列；须人工核对原账单及冲销，未自动还原欠款')
    current=[x for x in lines if start.strftime('%Y-%m')<=x['period']<=end.strftime('%Y-%m')]
    old=[x for x in lines if x['period']<start.strftime('%Y-%m')]
    billed=sum((x['billed'] for x in current),ZERO); received=sum((x['period_received'] for x in current),ZERO)
    cash=sum((money(p['amount'])*(1 if p['kind']=='receipt' else -1) for p in ps.values() if start<=day(p['date'])<=end),ZERO)
    return {'period_start':str(start),'as_of':str(end),'definitions':'账单归属期为月份；当期回款分子按到账日且截至日已核销；跨期退款未自动还原账单。','summary':{'current_billed':billed,'current_bill_received':received,'current_collection_rate':received/billed if billed else None,'period_net_cash':cash,'historic_arrears_recovered':sum((x['period_received'] for x in old),ZERO),'overdue_balance':sum((x['outstanding'] for x in lines if x['overdue_days']>0),ZERO)},'items':lines,'issues':issues,'quality_warning':'有待核事项时结果为暂定；账单缺失、退款未关联和被排除记录可能造成低估或高估，不能直接用于债权确认。' if issues else '仍须确认数据完整性和业务口径。'}

def main():
    p=argparse.ArgumentParser(); p.add_argument('--bills',required=True); p.add_argument('--payments',required=True); p.add_argument('--allocations',required=True); p.add_argument('--adjustments'); p.add_argument('--start',required=True); p.add_argument('--end',required=True); p.add_argument('--output',required=True)
    a=p.parse_args(); result=calc(load(a.bills),load(a.payments),load(a.allocations),a.start,a.end,load(a.adjustments) if a.adjustments else [])
    with Path(a.output).open('x',encoding='utf-8') as output:
        json.dump(result,output,ensure_ascii=False,indent=2,default=str)
if __name__=='__main__': main()
