#!/usr/bin/env python3
"""Offline property ledger import, Decimal analysis and safe handoff outputs."""
from __future__ import annotations
import argparse, csv, hashlib, html, json, re, subprocess, sys
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal
from pathlib import Path

from analyze import calc, load as load_csv
from deliver import build, document, decompose, inspect
from options import scenario

FIELDS = {
 'bills': ['bill_id','tenant_id','project','fee_type','period','due_date','amount','disputed','basis'],
 'payments': ['payment_id','date','amount','kind'],
 'allocations': ['allocation_id','payment_id','bill_id','date','amount'],
 'adjustments': ['adjustment_id','bill_id','date','kind','amount'],
}
ALIASES = {
 'bill_id':['bill_id','bill no','bill number','invoice no','账单编号','账单号','单据编号','单号','应收单号'],
 'tenant_id':['tenant_id','tenant no','merchant id','merchant code','商户编号','商户编码','客户编号','商家编号'],
 'project':['project','project name','项目','项目名称','楼栋','区域'],
 'fee_type':['fee type','charge type','费用类型','收费类型','科目','费用科目'],
 'period':['period','billing period','归属期','账期','所属月份','计费月份'],
 'due_date':['due date','到期日','应收日期','缴费截止日'],
 'amount':['amount','应收金额','账单金额','金额','实收金额','到账金额','核销金额','调整金额','收款金额'],
 'disputed':['disputed','争议金额','异议金额','争议额'],
 'basis':['basis','依据','来源依据','备注','说明'],
 'payment_id':['payment_id','payment no','流水编号','流水号','收款流水号','交易流水号','收据编号'],
 'date':['date','到账日','到账日期','收款日期','付款日期','交易日期','核销日期','调整日期','发生日期'],
 'kind':['kind','类型','流水类型','收支类型','调整类型'],
 'allocation_id':['allocation_id','核销编号','核销单号','分配编号','分配单号'],
 'bill_ref':['bill_id','bill no','账单编号','账单号','应收单号'],
 'payment_ref':['payment_id','payment no','流水编号','流水号','收款流水号','交易流水号'],
 'adjustment_id':['adjustment_id','调整编号','调整单号','凭证编号'],
}

def norm(s): return re.sub(r'[\s_\-（）()：:]+','',str(s or '')).casefold()
def iso(v):
    if isinstance(v,(date,datetime)): return v.date().isoformat() if isinstance(v,datetime) else v.isoformat()
    return str(v).strip() if v is not None else ''
def identifier(v, number_format=None):
    if v is None: return ''
    if isinstance(v,float) and v.is_integer(): v=int(v)
    if isinstance(v,int) and number_format and re.fullmatch(r'0+',str(number_format)):
        return str(v).zfill(len(number_format))
    return str(v).strip()
def amount(v):
    if v is None or str(v).strip()=='': return ''
    d=Decimal(str(v).replace(',','').strip())
    if not d.is_finite() or d.as_tuple().exponent < -2: raise ValueError('金额非有限数或超过两位小数')
    return format(d.quantize(Decimal('0.01')),'f')

def scope_meta(role, row):
    """Minimal row lineage for deciding which report slices an invalid source row can affect."""
    keys={
        'bills':('bill_id','tenant_id','project','period'),
        'payments':('payment_id','date','kind'),
        'allocations':('allocation_id','payment_id','bill_id','date'),
        'adjustments':('adjustment_id','bill_id','date','kind'),
    }[role]
    out={}
    for k in keys:
        v=row.get(k)
        if v is None or str(v).startswith('__FORMULA__:') or not str(v).strip(): continue
        out[k]=identifier(v) if k.endswith('_id') or k in ('tenant_id','project','kind') else iso(v)
    if out.get('period'): out['months']=[str(out['period'])[:7]]
    elif out.get('date'): out['months']=[str(out['date'])[:7]]
    return out
def safe_header_map(headers, role, override=None):
    out={}; alternatives={}; used=set()
    for field in FIELDS[role]:
        if override and role in override and field in override[role]:
            wanted=norm(override[role][field]); matches=[i for i,h in enumerate(headers) if norm(h)==wanted]
        else:
            aliases={norm(a) for a in ALIASES.get(field, [field])}
            matches=[i for i,h in enumerate(headers) if norm(h) in aliases]
        if len(matches)==1 and matches[0] not in used:
            out[field]=matches[0]; used.add(matches[0])
        elif len(matches)>1:
            alternatives[field]=[str(headers[i]) for i in matches]
        elif field=='basis' and role=='bills':
            continue
        elif field=='adjustment_id' and role=='adjustments':
            continue
        elif field=='kind' and role=='payments':
            continue
    return out,alternatives

def read_source(path, sheet_name=None):
    p=Path(path); digest=hashlib.sha256(p.read_bytes()).hexdigest()
    if p.suffix.lower()=='.csv':
        rows=None; encoding='utf-8-sig'
        for enc in ('utf-8-sig','gb18030'):
            try:
                with p.open(encoding=enc,newline='') as f:
                    reader=csv.reader(f); grid=list(reader)
                encoding=enc; break
            except UnicodeDecodeError: continue
        else: raise ValueError('CSV 编码无法识别')
        if not grid: return [],[],digest,encoding
        header=grid[0]; data=[(i+2,row) for i,row in enumerate(grid[1:]) if any(str(c).strip() for c in row)]
        return header,data,digest,encoding
    if p.suffix.lower() not in ('.xlsx','.xlsm'): raise ValueError('仅支持 CSV 和 XLSX；不读取宏、外链或旧版 XLS')
    try: from openpyxl import load_workbook
    except ImportError as e: raise RuntimeError('读取 Excel 需要环境已有 openpyxl；未安装依赖') from e
    wb=load_workbook(p,read_only=True,data_only=False,keep_links=False,keep_vba=False)
    try:
        sheets=[s.title for s in wb.worksheets]
        if sheet_name is None:
            if len(sheets)!=1: raise ValueError('多工作表须显式选择工作表；可用 --list-sheets 查看：'+', '.join(sheets))
            sheet_name=sheets[0]
        if sheet_name not in sheets: raise ValueError('工作表不存在；可选：'+', '.join(sheets))
        ws=wb[sheet_name]; grid=[]
        for row in ws.iter_rows():
            vals=[]
            for c in row:
                v=c.value
                if v is not None and c.data_type=='f': v='__FORMULA__:'+str(v)
                elif v is not None and c.is_date: v=iso(v)
                elif v is not None and isinstance(v,(int,float)) and c.number_format and re.fullmatch(r'0+',str(c.number_format)):
                    v=identifier(v,c.number_format)
                vals.append(v)
            grid.append(vals)
        while grid and not any(v is not None and str(v).strip() for v in grid[-1]): grid.pop()
        if not grid: return [],[],digest,sheet_name
        h=grid[0]; data=[(i+2,row) for i,row in enumerate(grid[1:]) if any(v is not None and str(v).strip() for v in row)]
        return h,data,digest,sheet_name
    finally: wb.close()

def normalize(role,path,sheet,override):
    headers,rows,digest,source_info=read_source(path,sheet)
    mapping,ambiguous=safe_header_map(headers,role,override)
    missing=[f for f in FIELDS[role] if f not in mapping and not (role=='bills' and f=='basis')  and not (role=='adjustments' and f=='adjustment_id')]
    if ambiguous: raise ValueError(f'{role}列名有歧义，候选为 {ambiguous}；请用 --mapping 明确指定')
    if missing: raise ValueError(f'{role}缺少必要列 {missing}；已识别列：{headers}')
    good=[]; bad=[]; refs={}; formulas=0
    for line,row in rows:
        r={}
        for f,i in mapping.items():
            r[f]=row[i] if i<len(row) else None
        if any(str(v).startswith('__FORMULA__:') for v in r.values() if v is not None):
            formulas+=1; bad.append({'role':role,'source':str(path),'sheet':source_info,'row':line,'status':'待核','reason':'含公式单元格，需提供经核对的静态值','record_scope':scope_meta(role,r)}); continue
        try:
            for k in ('bill_id','tenant_id','project','fee_type','period','due_date','basis','payment_id','date','kind','allocation_id','bill_ref','payment_ref','adjustment_id'):
                if k in r: r[k]=identifier(r[k])
            if role=='bills':
                r['bill_id']=r.get('bill_id',''); r['tenant_id']=r.get('tenant_id',''); r['project']=r.get('project',''); r['fee_type']=r.get('fee_type',''); r['period']=r.get('period','')[:7]; r['due_date']=iso(r.get('due_date')); r['amount']=amount(r.get('amount')); r['disputed']=amount(r.get('disputed')); r['basis']=str(r.get('basis') or f'{Path(path).name} 第{line}行')
                required=['bill_id','tenant_id','project','fee_type','period','due_date','amount','disputed']
            elif role=='payments':
                rawkind=norm(r.get('kind',''))
                if any(x in rawkind for x in ('refund','退款','退回')): r['kind']='refund'
                elif any(x in rawkind for x in ('receipt','收款','收入','到账','实收')): r['kind']='receipt'
                else: raise ValueError('流水类型缺失或无法判定；请明确收入流水/退款类型')
                r['date']=iso(r.get('date')); r['amount']=amount(r.get('amount')); required=['payment_id','date','amount']
            elif role=='allocations':
                r['bill_id']=r.get('bill_ref') or r.get('bill_id',''); r['payment_id']=r.get('payment_ref') or r.get('payment_id',''); r['date']=iso(r.get('date')); r['amount']=amount(r.get('amount')); required=['allocation_id','bill_id','payment_id','date','amount']
            else:
                r['date']=iso(r.get('date')); r['kind']='discount' if norm(r.get('kind','discount')) in ('discount','减免','优惠') else identifier(r.get('kind','')); r['amount']=amount(r.get('amount')); required=['bill_id','date','kind','amount']
            absent=[k for k in required if not str(r.get(k,'')).strip()]
            if absent: raise ValueError('必需字段为空：'+','.join(absent))
            refs_key={'bills':'bill_id','payments':'payment_id','allocations':'allocation_id','adjustments':'adjustment_id'}[role]
            refs.setdefault(r[refs_key],[]).append({'source_file':Path(path).name,'sheet':source_info if Path(path).suffix.lower()!='.csv' else '', 'row':line})
            good.append(r)
        except Exception as e:
            bad.append({'role':role,'source':str(path),'sheet':source_info if Path(path).suffix.lower()!='.csv' else '', 'row':line,'status':'剔除','reason':str(e),'record_scope':scope_meta(role,r)})
    counts=Counter(x['status'] for x in bad)
    return good,refs,{'role':role,'file':str(path),'sha256':digest,'sheet':source_info if Path(path).suffix.lower()!='.csv' else '', 'source_rows':len(rows),'valid_rows':len(good),'held_rows':counts.get('待核',0),'discarded_rows':counts.get('剔除',0),'formula_rows':formulas,'mapping':{f:headers[i] for f,i in mapping.items()}},bad

def months_between(start,end):
    d=date.fromisoformat(start[:10]).replace(day=1); last=date.fromisoformat(end[:10]).replace(day=1); out=[]
    while d<=last:
        nextm=(d.replace(day=28)+timedelta(days=4)).replace(day=1); out.append((d,nextm-timedelta(days=1))); d=nextm
    return out

def dump_json(path,obj):
    Path(path).write_text(json.dumps(obj,ensure_ascii=False,indent=2,default=str),encoding='utf-8')
def fmt_money(v): return None if v is None else str(v)

def scoped_ledgers(bills,payments,allocs,tenant,end_date):
    """Return one consistent scope; tenant cash is limited to bill-linked allocations."""
    if tenant=='*': return bills,payments,allocs,[]
    cutoff=date.fromisoformat(end_date[:10])
    allocs=[a for a in allocs if date.fromisoformat(str(a.get('date'))[:10])<=cutoff]
    selected=[b for b in bills if str(b.get('tenant_id'))==str(tenant)]
    bids={str(b.get('bill_id')) for b in selected}
    selected_allocs=[a for a in allocs if str(a.get('bill_id')) in bids]
    selected_totals=defaultdict(Decimal)
    for a in selected_allocs:
        selected_totals[str(a.get('payment_id'))]+=Decimal(str(a.get('amount')))
    all_totals=defaultdict(Decimal)
    for a in allocs: all_totals[str(a.get('payment_id'))]+=Decimal(str(a.get('amount')))
    chosen=[]; issues=[]
    for pay in payments:
        pid=str(pay.get('payment_id'))
        if pay.get('kind')=='refund':
            if date.fromisoformat(str(pay.get('date'))[:10])<=date.fromisoformat(end_date): issues.append(f'退款 {pid} 未明确归属单一商户，单商户现金范围待核')
            continue
        assigned=selected_totals.get(pid,Decimal(0))
        total=Decimal(str(pay.get('amount')))
        allocated_all=all_totals.get(pid,Decimal(0))
        if assigned>0:
            clone=dict(pay)
            clone['amount']=str(pay.get('amount')) if allocated_all>total else format(assigned,'f')
            chosen.append(clone)
        if date.fromisoformat(str(pay.get('date'))[:10])<=date.fromisoformat(end_date) and total>allocated_all:
            issues.append(f'流水 {pid} 存在未分配款，无法确定单商户归属')
    known_bills={str(b.get('bill_id')) for b in bills}
    for allocation in allocs:
        if date.fromisoformat(str(allocation.get('date'))[:10])<=date.fromisoformat(end_date) and str(allocation.get('bill_id')) not in known_bills:
            issues.append(f'核销 {allocation.get("allocation_id")} 关联账单未知，单商户归属待核')
    return selected,chosen,selected_allocs,issues

def enrich_scope(item,bills,allocs,payments):
    scope=dict(item.get('record_scope') or {})
    bill_ids=set()
    if scope.get('bill_id'): bill_ids.add(str(scope['bill_id']))
    if scope.get('payment_id'):
        bill_ids.update(str(a.get('bill_id')) for a in allocs if str(a.get('payment_id'))==str(scope['payment_id']))
    known={str(b.get('bill_id')):b for b in bills}
    tenants=set(); months=set(scope.get('months') or [])
    projects=set()
    for bid in bill_ids:
        b=known.get(bid)
        if b:
            if b.get('tenant_id'): tenants.add(str(b['tenant_id']))
            if b.get('project'): projects.add(str(b['project']))
            if b.get('period'): months.add(str(b['period'])[:7])
    pid=scope.get('payment_id')
    if pid:
        p=next((x for x in payments if str(x.get('payment_id'))==str(pid)),None)
        if p and p.get('date'): months.add(str(p['date'])[:7])
    if scope.get('date'): months.add(str(scope['date'])[:7])
    if scope.get('tenant_id'): tenants.add(str(scope['tenant_id']))
    if scope.get('project'): projects.add(str(scope['project']))
    scope['bill_ids']=sorted(bill_ids); scope['tenants']=sorted(tenants); scope['projects']=sorted(projects); scope['months']=sorted(m for m in months if m)
    return scope

def raw_audit_impacts(bills,payments,allocs,adjustments,end_date):
    """Audit the original, unsplit payment amounts before producing any report scope."""
    try: local,global_reasons=inspect(bills,payments,allocs,adjustments,end_date)
    except Exception as exc: return [{'reason':f'原始台账核销校验失败：{exc}','months':[],'tenants':[],'bill_ids':[],'unknown':True}]
    bill_index={str(b.get('bill_id')):b for b in bills}; by_pid=defaultdict(list); payment_index={str(p.get('payment_id')):p for p in payments}
    for a in allocs: by_pid[str(a.get('payment_id'))].append(a)
    impacts=[]
    for bid,reasons in local.items():
        b=bill_index.get(str(bid),{}); months={str(b.get('period',''))[:7]} if b.get('period') else set(); tenants={str(b['tenant_id'])} if b.get('tenant_id') else set()
        for a in allocs:
            if str(a.get('bill_id'))==str(bid) and a.get('date'): months.add(str(a['date'])[:7])
        for reason in reasons: impacts.append({'reason':reason,'months':sorted(x for x in months if x),'tenants':sorted(tenants),'bill_ids':[str(bid)],'unknown':not bool(months and tenants)})
    for reason in global_reasons:
        match=re.search(r'(?:退款|流水)\s+([^\s，；]+)',str(reason)); pid=match.group(1) if match else None
        pay=payment_index.get(str(pid)) if pid else None
        months={str(pay.get('date'))[:7]} if pay and pay.get('date') else set(); linked={str(a.get('bill_id')) for a in by_pid.get(str(pid),[])} if pid else set()
        for x in linked:
            b=bill_index.get(x,{})
            if b.get('period'): months.add(str(b['period'])[:7])
        impacts.append({'reason':str(reason),'months':sorted(x for x in months if x),'tenants':[],'bill_ids':sorted(linked),'unknown':True})
    return impacts

def report_impacts(impacts,scope,tenant,start,end):
    lo=date.fromisoformat(start[:10]); hi=date.fromisoformat(end[:10]); relevant=[]
    for item in impacts:
        months=set(item.get('months') or [])
        tenants=set(item.get('tenants') or [])
        # Unknown attribution is relevant to every selected merchant report.
        if scope=='tenant' and tenants and str(tenant) not in tenants: continue
        if months and not any(lo.strftime('%Y-%m')<=m<=hi.strftime('%Y-%m') for m in months): continue
        relevant.append(item)
    return relevant

def apply_impacts(doc,handoff,core,impacts,scope,tenant):
    """Fail closed across every view; retain only positively scoped unaffected rows."""
    whole=any(x.get('unknown') or not x.get('months') for x in impacts)
    affected_months={m for x in impacts for m in (x.get('months') or [])}
    affected_bills={b for x in impacts for b in (x.get('bill_ids') or [])}
    if not impacts: return
    reasons=list(dict.fromkeys(str(x.get('reason','数据异常待核')) for x in impacts))
    doc['status']='全局阻断' if whole else '部分阻断'
    doc['status_reasons']=list(dict.fromkeys(doc.get('status_reasons',[])+reasons))
    summary=doc.get('summary') or {}
    for k in list(summary): summary[k]=None
    doc['summary']=None
    doc['cash_decomposition']=None
    doc['cash_reconciliation']={k:None for k in ('cash_net','allocated_current','allocated_historic','unallocated_receipts','refunds','unexplained','reconciles')}
    for row in doc.get('monthly_trend',[]):
        if whole or row.get('period') in affected_months:
            row['status']='待核'
            for k in ('current_billed','current_bill_received','collection_rate','historic_recovery','cash_net','cash_decomposition'): row[k]=None
    comp=doc.get('comparison') or {}
    periods=(comp.get('period_current',[])+comp.get('period_base',[])) if isinstance(comp,dict) else []
    if whole or any(any(m in affected_months for m in (p[:7],)) for p in periods):
        doc['comparison']={'comparable':False,'reason':'当期或基期受数据异常影响，变化待核','cash_change_decomposition':None}
    for row in core.get('items',[]):
        if whole or str(row.get('bill_id')) in affected_bills or str(row.get('period',''))[:7] in affected_months:
            for k in ('received','discount','outstanding','disputed','verifiable','period_received'): row[k]=None
    for row in doc.get('details',[]):
        if whole or str(row.get('bill_id')) in affected_bills or str(row.get('period',''))[:7] in affected_months:
            for k in ('received','discount','outstanding','disputed','verifiable','period_received'): row[k]=None
    for item in handoff.get('items',[]):
        if whole or str(item.get('bill_id')) in affected_bills or str(item.get('period',''))[:7] in affected_months:
            item['status']='阻断'; item['status_reasons']=list(dict.fromkeys(item.get('status_reasons',[])+reasons))
            for k in ('received','discount','other_adjustments','outstanding','book_outstanding','verifiable','communicable_amount','disputed','billed'): item[k]=None
    if whole or affected_months or affected_bills:
        handoff['status']='全局阻断' if whole else '部分阻断'
        handoff['status_reasons']=list(dict.fromkeys(handoff.get('status_reasons',[])+reasons))
        doc['plans']={'available':False,'reason':'异常或待核阻断测算'}
        for task in (doc.get('follow_up_priority') or {}).get('items',[]):
            if whole or str(task.get('bill_id')) in affected_bills or str(task.get('period',''))[:7] in affected_months:
                task['status']='待核'; task['disputed']=None; task['communicable_amount']=None; task['next_step']='先复核数据异常'

def make_bundle(args):
    args.scope=getattr(args, "scope", "tenant")
    output=Path(args.outdir)
    if output.exists(): raise FileExistsError('输出目录已存在，拒绝覆盖：'+str(output))
    output.mkdir(parents=True)
    mapping=json.loads(Path(args.mapping).read_text(encoding='utf-8')) if args.mapping else None
    normalized={}; refs={}; quality=[]; rejected=[]
    for role in ('bills','payments','allocations','adjustments'):
        path=getattr(args,role)
        if not path and role=='adjustments':
            normalized[role]=[]; continue
        if not path: raise ValueError(f'缺少输入：{role}')
        try:
            data,loc,q,bad=normalize(role,path,getattr(args,'sheet_'+role),mapping)
        except Exception as exc:
            data=[]; loc={}
            try:
                _,source_rows,digest,source_info=read_source(path,getattr(args,'sheet_'+role))
            except Exception:
                source_rows=[]; digest=hashlib.sha256(Path(path).read_bytes()).hexdigest(); source_info=getattr(args,'sheet_'+role) or ''
            bad=[{'role':role,'source':str(path),'sheet':source_info if Path(path).suffix.lower()!='.csv' else '', 'row':line,'status':'待核','reason':str(exc),'record_scope':{}} for line,_ in source_rows] or [{'role':role,'source':str(path),'sheet':source_info if Path(path).suffix.lower()!='.csv' else '', 'row':'','status':'待核','reason':str(exc),'record_scope':{}}]
            q={'role':role,'file':str(path),'sha256':digest,'sheet':source_info if Path(path).suffix.lower()!='.csv' else '', 'source_rows':len(source_rows),'valid_rows':0,'held_rows':len(source_rows) or 1,'discarded_rows':0,'formula_rows':0,'mapping':{},'blocking_error':str(exc)}
        normalized[role]=data; refs[role]=loc; quality.append(q); rejected+=bad
        key={'bills':'bill_id','payments':'payment_id','allocations':'allocation_id','adjustments':'adjustment_id'}[role]
        dup={k:v for k,v in Counter(str(x.get(key,'')) for x in data).items() if k and v>1}
        duplicate_count=sum(dup.values())
        if duplicate_count:
            q['valid_rows']=max(0,q['valid_rows']-duplicate_count); q['held_rows']+=duplicate_count; q['duplicate_key_rows']=duplicate_count
            for value,count in dup.items():
                for locrow in loc.get(value,[]):
                    match=next((x for x in data if str(x.get(key))==value),{})
                    rejected.append({'role':role,'source':str(path),'sheet':locrow.get('sheet',''),'row':locrow.get('row'),'status':'待核','reason':f'主键 {value} 重复，共 {count} 行；保留原始记录并阻断相关计算','record_scope':scope_meta(role,match)})
    bills,payments,allocs,adjustments=(normalized[k] for k in ('bills','payments','allocations','adjustments'))
    for issue in rejected:
        issue['impact_scope']=enrich_scope(issue,bills,allocs,payments)
    # Preserve source lineage in a separate index; avoid putting raw notes in the shareable HTML.
    sources={'quality':quality,'rejected_rows':rejected,'row_refs':refs,'source_hashes':[{k:q[k] for k in ('role','file','sha256','sheet')} for q in quality]}
    (output/'数据质检.json').write_text(json.dumps(sources,ensure_ascii=False,indent=2),encoding='utf-8')
    start=date.fromisoformat(args.start); end=date.fromisoformat(args.end)
    if start>end: raise ValueError('开始日期不得晚于截止日期')
    selector=args.tenant if args.scope=='tenant' else '*'
    # Run payment/allocation checks against original, unsplit ledgers before deriving tenant views.
    impacts=raw_audit_impacts(bills,payments,allocs,adjustments,args.end)
    for issue in rejected:
        scope=issue.get('impact_scope') or {}
        impacts.append({'reason':str(issue.get('reason','导入行待核')),'months':scope.get('months',[]),'tenants':scope.get('tenants',[]),'bill_ids':scope.get('bill_ids',[]),'unknown':not bool(scope.get('months')) or (args.scope=='tenant' and not scope.get('tenants'))})
    scoped_bills,scoped_payments,scoped_allocs,scope_issues=scoped_ledgers(bills,payments,allocs,selector,args.end)
    impacts.extend({'reason':str(x),'months':[],'tenants':[],'bill_ids':[],'unknown':True} for x in scope_issues)
    core, handoff=build(scoped_bills,scoped_payments,scoped_allocs,adjustments,args.start,args.end,selector,args.evidence_confirmed)
    if scope_issues:
        handoff['status']='全局阻断'; handoff['status_reasons']=list(dict.fromkeys(handoff['status_reasons']+scope_issues))
        for item in handoff.get('items',[]):
            item['status']='阻断'; item['status_reasons']=list(dict.fromkeys(item.get('status_reasons',[])+scope_issues))
            for key in ('received','discount','other_adjustments','outstanding','book_outstanding','verifiable','communicable_amount','disputed'): item[key]=None
        core.setdefault('issues',[]).extend(scope_issues)
        for key in list((core.get('summary') or {})): core['summary'][key]=None
        for row in core.get('items',[]):
            for key in ('received','discount','outstanding','disputed','verifiable','period_received'): row[key]=None
    if args.scope=='project':
        handoff['status']='全局阻断'; handoff['status_reasons'].append('项目经营汇总仅供内部分析，不得作为商户催缴摘要')
        handoff['tenant_id']='__PROJECT_SUMMARY__'
        for item in handoff.get('items',[]):
            item['status']='阻断'; item['communicable_amount']=None; item['verifiable']=None; item['status_reasons']=list(dict.fromkeys(item.get('status_reasons',[])+['项目汇总不能转作单商户金额摘要']))
    if not any((args.scope=='project' or b.get('tenant_id')==args.tenant) and start.strftime('%Y-%m')<=b.get('period','')<=end.strftime('%Y-%m') for b in bills):
        handoff['status']='全局阻断'; handoff['status_reasons'].append('统计范围内缺少账单记录，无法判断为零还是缺失')
    if args.scope=='tenant' and handoff.get('status')!='可复核':
        blocked={str(i.get('bill_id')) for i in handoff.get('items',[]) if i.get('status')!='可复核'}
        for row in core.get('items',[]):
            if str(row.get('bill_id')) in blocked:
                for key in ('received','discount','outstanding','disputed','verifiable','period_received'): row[key]=None
    report_handoff=handoff
    if args.scope=='project' and handoff['status']=='全局阻断' and handoff.get('status_reasons')==['项目经营汇总仅供内部分析，不得作为商户催缴摘要']:
        report_handoff=dict(handoff); report_handoff['status']='可复核'; report_handoff['status_reasons']=[]
    doc=document(core,report_handoff,scoped_payments,scoped_allocs,args.start,args.end)
    doc['report_scope']='project' if args.scope=='project' else 'tenant'
    doc['report_scope_label']='项目经营汇总' if args.scope=='project' else '单商户分析'
    # Add exact source locations to rows and the handoff without changing B's existing fields or gate.
    for row in doc.get('details',[]):
        row['source_location']=refs.get('bills',{}).get(row['bill_id'],[])
    for row in handoff.get('items',[]): row['source_location']=refs.get('bills',{}).get(row['bill_id'],[])
    analysis_issues=[]
    issue_text=list(dict.fromkeys(list(core.get('issues',[]))+list(handoff.get('status_reasons',[]))))
    patterns=[('流水 ', 'payments','payment_id'),('退款 ', 'payments','payment_id'),('核销 ', 'allocations','allocation_id'),('账单 ', 'bills','bill_id'),('调整 ', 'adjustments','adjustment_id')]
    for issue in issue_text:
        matched=False
        for prefix,role,key in patterns:
            if issue.startswith(prefix):
                identifier_value=issue[len(prefix):].split()[0].strip('：:，,；;。')
                locs=refs.get(role,{}).get(identifier_value,[])
                for locrow in locs:
                    analysis_issues.append({'source':locrow.get('source_file',''),'sheet':locrow.get('sheet',''),'row':locrow.get('row'),'status':'待核','reason':issue})
                # An overallocated receipt affects each allocation row linked to it.
                if role=='payments' and ('核销超额' in issue or '未核销' in issue):
                    for alloc in allocs:
                        if str(alloc.get('payment_id'))==identifier_value:
                            for locrow in refs.get('allocations',{}).get(str(alloc.get('allocation_id')),[]):
                                analysis_issues.append({'source':locrow.get('source_file',''),'sheet':locrow.get('sheet',''),'row':locrow.get('row'),'status':'待核','reason':issue})
                matched=True
                break
        if not matched:
            analysis_issues.append({'source':'','sheet':'','row':'','status':'待核','reason':issue})
    sources['analysis_issues']=analysis_issues
    # Explain cash received outside bill allocations separately and never equate it with bill collection.
    cash=doc.get('cash_decomposition') or {}
    doc['cash_reconciliation']={'cash_net':core.get('summary',{}).get('period_net_cash'),'allocated_current':cash.get('current'),'allocated_historic':cash.get('historic'),'unallocated_receipts':cash.get('unallocated_receipts'),'refunds':cash.get('refunds'),'unexplained':cash.get('unexplained'),'reconciles':None if core.get('summary',{}).get('period_net_cash') is None else sum((Decimal(str(cash.get(k,0))) for k in ('current','historic','future','unallocated_receipts','refunds','unexplained')),Decimal(0))==Decimal(str(core['summary']['period_net_cash']))}
    # Monthly trend uses the same Decimal engine and labels partial periods by elapsed days.
    trend=[]; missing_months=[]
    trend_first=start
    for lo,hi in months_between(trend_first.isoformat(),args.end):
        if args.compare_start and lo.strftime('%Y-%m')==date.fromisoformat(args.compare_start).strftime('%Y-%m'):
            a=date.fromisoformat(args.compare_start); z=date.fromisoformat(args.compare_end)
        else:
            a=max(lo,start); z=min(hi,end)
        ml_b,ml_p,ml_a,ml_i=scoped_ledgers(bills,payments,allocs,selector,z.isoformat())
        in_scope=[b for b in ml_b if a.strftime('%Y-%m')<=b['period']<=z.strftime('%Y-%m')]
        res,hs=build(ml_b,ml_p,ml_a,adjustments,a.isoformat(),z.isoformat(),selector,args.evidence_confirmed)
        if ml_i: hs['status']='全局阻断'
        if not in_scope: missing_months.append(lo.strftime('%Y-%m'))
        sm=res.get('summary') or {}
        has_bills=bool(in_scope)
        status=hs['status'] if has_bills else '缺少账单记录'
        trend.append({'period':lo.strftime('%Y-%m'),'start':a.isoformat(),'end':z.isoformat(),'elapsed_days':(z-a).days+1,'full_month':a==lo and z==hi,'status':status,'current_billed':fmt_money(sm.get('current_billed')) if has_bills and hs['status']=='可复核' else None,'current_bill_received':fmt_money(sm.get('current_bill_received')) if has_bills and hs['status']=='可复核' else None,'collection_rate':sm.get('current_collection_rate') if has_bills and hs['status']=='可复核' else None,'historic_recovery':fmt_money(sm.get('historic_arrears_recovered')) if hs['status']=='可复核' else None,'cash_net':fmt_money(sm.get('period_net_cash')) if hs['status']=='可复核' else None,'cash_decomposition':{k:fmt_money(v) for k,v in decompose(res,ml_p,ml_a,a.isoformat(),z.isoformat()).items()} if hs['status']=='可复核' else None})
    # Carry row identity into the follow-up view, keeping B's amount gate unchanged.
    details_by_id={x['bill_id']:x for x in handoff.get('items',[])}
    for task in doc.get('follow_up_priority',{}).get('items',[]):
        src=details_by_id.get(task.get('bill_id'),{})
        task['project']=src.get('project','待核'); task['fee_type']=src.get('fee_type','待核'); task['period']=src.get('period'); task['bill_id']=src.get('bill_id')
        task['owner']='待指派'
    doc['monthly_trend']=trend; doc['missing_months']=missing_months
    doc['source_quality']=quality; doc['rejected_rows']=rejected; doc['report_version']='0.9.1-R2-candidate'; doc['generated_at']=datetime.now().isoformat(timespec='seconds')
    if args.compare_start or args.compare_end:
        if not (args.compare_start and args.compare_end and args.comparison_confirmed):
            doc['comparison']={'comparable':False,'reason':'需要提供完整基期并明确确认两期范围与口径一致'}
        else:
            ba=date.fromisoformat(args.compare_start); bz=date.fromisoformat(args.compare_end)
            full_current=start.day==1 and end.day==((start.replace(day=28)+timedelta(days=4)).replace(day=1)-timedelta(days=1)).day and start.month==end.month and start.year==end.year
            full_base=ba.day==1 and bz.day==((ba.replace(day=28)+timedelta(days=4)).replace(day=1)-timedelta(days=1)).day and ba.month==bz.month and ba.year==bz.year
            current_last=((start.replace(day=28)+timedelta(days=4)).replace(day=1)-timedelta(days=1)).day
            base_last=((ba.replace(day=28)+timedelta(days=4)).replace(day=1)-timedelta(days=1)).day
            same_progress=(start.day==ba.day==1 and end.day==bz.day and end.day<current_last and bz.day<base_last and end.month==start.month and bz.month==ba.month)
            no_overlap=bz<start
            month_distance=(start.year-ba.year)*12+(start.month-ba.month)
            relation='环比' if month_distance==1 else '同比' if month_distance==12 else None
            valid_period=bool(relation and no_overlap and ((full_current and full_base) or same_progress))
            if not valid_period: doc['comparison']={'comparable':False,'reason':'基期与当期重叠、非完整自然月且非等进度，或期间不合法'}
            else:
                cb,cp,ca,ci=scoped_ledgers(bills,payments,allocs,selector,args.compare_end)
                br,bh=build(cb,cp,ca,adjustments,args.compare_start,args.compare_end,selector,args.evidence_confirmed)
                # Re-audit source ledgers at the base cutoff. Current-period cleanliness
                # does not prove the comparison base was clean at its own as-of date.
                base_impacts=raw_audit_impacts(bills,payments,allocs,adjustments,args.compare_end)
                for issue in rejected:
                    scope_meta_item=issue.get('impact_scope') or {}
                    base_impacts.append({'reason':str(issue.get('reason','导入行待核')),'months':scope_meta_item.get('months',[]),'tenants':scope_meta_item.get('tenants',[]),'bill_ids':scope_meta_item.get('bill_ids',[]),'unknown':not bool(scope_meta_item.get('months')) or (args.scope=='tenant' and not scope_meta_item.get('tenants'))})
                if ci: base_impacts.extend({'reason':str(x),'months':[],'tenants':[],'bill_ids':[],'unknown':True} for x in ci)
                base_impacts=report_impacts(base_impacts,args.scope,selector,args.compare_start,args.compare_end)
                if ci: bh['status']='全局阻断'
                project_clean=(args.scope=='project' and handoff.get('status_reasons')==['项目经营汇总仅供内部分析，不得作为商户催缴摘要'])
                if base_impacts: doc['comparison']={'comparable':False,'reason':'基期导入质检或原始流水异常影响比较；现金变化和分解待核','cash_net_change':None,'current_bill_received_change':None,'collection_rate_change_points':None,'cash_change_decomposition':None,'base_impact_reasons':list(dict.fromkeys(x['reason'] for x in base_impacts))}
                elif (handoff['status']!='可复核' and not project_clean) or bh['status']!='可复核' or not any((args.scope=='project' or b.get('tenant_id')==args.tenant) and ba.strftime('%Y-%m')<=b.get('period','')<=bz.strftime('%Y-%m') for b in bills): doc['comparison']={'comparable':False,'reason':'当期或基期存在异常，变化不可比'}
                else:
                    cs=core['summary']; bs=br['summary']
                    def diff(k): return str(Decimal(str(cs[k]))-Decimal(str(bs[k]))) if cs.get(k) is not None and bs.get(k) is not None else None
                    current_cash=decompose(core,scoped_payments,scoped_allocs,args.start,args.end)
                    base_cash=decompose(br,cp,ca,args.compare_start,args.compare_end)
                    components={k:str(Decimal(str(current_cash[k]))-Decimal(str(base_cash[k]))) for k in current_cash}
                    components['total']=str(Decimal(str(cs['period_net_cash']))-Decimal(str(bs['period_net_cash'])))
                    components['reconciles']=sum((Decimal(v) for k,v in components.items() if k!='total'),Decimal(0))==Decimal(components['total'])
                    doc['comparison']={'comparable':True,'comparison_mode':f'{relation}{"完整自然月" if full_current and full_base else "未结月等进度"}','period_current':[args.start,args.end],'period_base':[args.compare_start,args.compare_end],'current_bill_received_change':diff('current_bill_received'),'cash_net_change':diff('period_net_cash'),'collection_rate_current':cs['current_collection_rate'],'collection_rate_base':bs['current_collection_rate'],'collection_rate_change_points':(cs['current_collection_rate']-bs['current_collection_rate'])*100 if cs.get('current_collection_rate') is not None and bs.get('current_collection_rate') is not None else None,'cash_change_decomposition':components,'basis':'用户确认两期完整且范围口径一致'}
    if args.plans:
        plans=json.loads(Path(args.plans).read_text(encoding='utf-8'))
        if handoff['status']!='可复核' or any(x['communicable_amount'] is None for x in handoff['items']):
            doc['plans']={'available':False,'reason':'异常或待核阻断测算'}
        else:
            eligible=sum((Decimal(str(x['communicable_amount'])) for x in handoff['items']),Decimal(0)); rows=[]
            for p in plans:
                if Decimal(str(p['balance']))!=eligible: raise ValueError('方案基数必须等于当前商户可沟通金额合计')
                rows.append({'name':str(p['name']),'basis':str(eligible),'discount':str(p.get('discount','0')),'calculation':scenario(p['balance'],p.get('discount','0'),p.get('payments',[])),'assumptions':str(p.get('assumptions','')),'risk':str(p.get('risk','')),'status':'假设，待审批'})
            doc['plans']={'available':True,'items':rows}
    scoped_impacts=report_impacts(impacts,args.scope,selector,args.start,args.end)
    # project-summary restriction is a handoff-only rule; it does not invalidate cash reconciliation.
    apply_impacts(doc,handoff,core,scoped_impacts,args.scope,selector)
    result={'report':doc,'handoff':handoff,'calculation':core,'inputs':normalized,'sources':sources,'impact_scope':scoped_impacts}
    dump_json(output/'核算结果.json',result)
    dump_json(output/'联动摘要.json',handoff)
    # Generated HTML consumes only report-level aggregated fields and safely escaped strings.
    html_path=output/'同事查看版.html'
    html_path.write_text(make_html(doc, bool(args.show_tenant_ids)),encoding='utf-8')
    return output,result

def chart_data(rows):
    labels=[]; values=[]
    for r in rows:
        labels.append(r['period']); values.append(r['current_bill_received'])
    return labels,values

def make_html(report, show_ids=False):
    subset={k:report.get(k) for k in ("period_start","as_of","summary","status","cash_decomposition","cash_reconciliation","monthly_trend","missing_months","comparison","report_version","report_scope","report_scope_label")}
    # Keep the shareable report aggregate-only. Raw IDs, references, filenames,
    # per-bill amounts, and detailed exception text stay in the restricted XLSX/JSON.
    reasons=[]
    for reason in report.get("status_reasons",[]):
        text=str(reason)
        if "核销超额" in text: safe="存在核销超额，受影响账单待核"
        elif "重复" in text: safe="存在重复记录，相关报告指标待核"
        elif "公式" in text: safe="存在公式单元格，需提供经核对静态值"
        elif "金额" in text: safe="存在金额缺失或无效，相关报告指标待核"
        elif "流水类型" in text: safe="存在流水类型不明，相关报告指标待核"
        elif "关联异常" in text or "关联账单未知" in text: safe="存在关联异常，相关报告指标待核"
        elif "必要字段" in text: safe="存在必要字段缺失，相关报告指标待核"
        elif "未匹配" in text: safe="存在未匹配记录，相关金额待核"
        elif "缺少账单" in text: safe="统计范围缺少账单记录"
        elif "退款" in text: safe="存在退款，需复核跨期归属"
        else: safe="存在数据异常或待核项，请查授权核对表"
        if safe not in reasons: reasons.append(safe)
    subset["status_reasons"]=reasons
    subset["follow_up_priority"]={"items":[]}
    items=[]
    for task in (report.get("follow_up_priority") or {}).get("items",[]):
        entry={k:task.get(k) for k in ("project","fee_type","period","status","overdue_days","next_step","owner")}
        if show_ids:
            tenant=next((r.get("tenant_id") for r in report.get("details",[]) if r.get("bill_id")==task.get("bill_id")),None)
            if tenant: entry["merchant_display"]="商户"+hashlib.sha256(str(tenant).encode("utf-8")).hexdigest()[:6].upper()
        subset["follow_up_priority"]["items"].append(entry)
    # Existing template consumes aggregate item labels only; do not embed bill-level values.
    subset["items"]=[]
    data=json.dumps(subset,ensure_ascii=False,separators=(",",":"),default=str)
    data=data.replace("<","\\u003c").replace(">","\\u003e").replace("&","\\u0026").replace("</script","<\\/script")
    template=Path(__file__).with_name("dashboard_template.html").read_text(encoding="utf-8")
    return template.replace("__DATA_JSON__",data)

def main():
    p=argparse.ArgumentParser(description=__doc__)
    for k in ('bills','payments','allocations','start','end','outdir'): p.add_argument('--'+k,required=True)
    p.add_argument('--scope',choices=['tenant','project'],default='tenant'); p.add_argument('--tenant'); p.add_argument('--adjustments'); p.add_argument('--mapping'); p.add_argument('--sheet-bills'); p.add_argument('--sheet-payments'); p.add_argument('--sheet-allocations'); p.add_argument('--sheet-adjustments'); p.add_argument('--evidence-confirmed',action='store_true'); p.add_argument('--show-tenant-ids',action='store_true'); p.add_argument('--compare-start'); p.add_argument('--compare-end'); p.add_argument('--comparison-confirmed',action='store_true'); p.add_argument('--plans')
    a=p.parse_args()
    if a.scope=='tenant' and not a.tenant: p.error('--scope tenant 必须提供 --tenant')
    try:
        out,result=make_bundle(a)
    except Exception as e:
        print(json.dumps({'status':'未生成','error':str(e)},ensure_ascii=False),file=sys.stderr); return 2
    print(json.dumps({'status':'完成','outdir':str(out),'html':str(out/'同事查看版.html'),'json':str(out/'核算结果.json')},ensure_ascii=False)); return 0
if __name__=='__main__': raise SystemExit(main())
