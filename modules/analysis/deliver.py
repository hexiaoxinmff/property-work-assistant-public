"""Produce conservative reports and self-contained handoff from explicit ledgers."""
import argparse, hashlib, json
from collections import Counter, defaultdict
from datetime import date
from decimal import Decimal
from pathlib import Path
from analyze import calc, load, money, day
from report_tools import grouped, changes
from options import scenario

VERSION='1.0'

def inspect(bills,payments,allocations,adjustments,end):
    reasons=defaultdict(list); global_reasons=[]; end=day(end)
    def block(ids,reason):
        ids=set(str(i) for i in ids if i)
        known={str(b.get('bill_id')) for b in bills}
        if not ids or not ids.issubset(known): global_reasons.append(reason+'；影响范围未知')
        else:
            for bid in ids: reasons[bid].append(reason)
    def counts(rows,k): return Counter(str(r.get(k) or '') for r in rows)
    bc=counts(bills,'bill_id'); pc=counts(payments,'payment_id'); ac=counts(allocations,'allocation_id'); jc=counts(adjustments,'adjustment_id')
    for bid,n in bc.items():
        if not bid or n>1: block([bid],f'账单编号 {bid or "空"} 重复或缺失')
    for pid,n in pc.items():
        if not pid or n>1: block([a.get('bill_id') for a in allocations if str(a.get('payment_id') or '')==pid],f'流水编号 {pid or "空"} 重复或缺失')
    for aid,n in ac.items():
        if not aid or n>1: block([a.get('bill_id') for a in allocations if str(a.get('allocation_id') or '')==aid],f'核销编号 {aid or "空"} 重复或缺失')
    for jid,n in jc.items():
        if not jid or n>1: block([a.get('bill_id') for a in adjustments if str(a.get('adjustment_id') or '')==jid],f'调整编号 {jid or "空"} 重复或缺失')
    ps={str(p['payment_id']):p for p in payments if p.get('payment_id') and pc[str(p['payment_id'])]==1}
    bs={str(b['bill_id']):b for b in bills if b.get('bill_id') and bc[str(b['bill_id'])]==1}
    totals_p=defaultdict(Decimal); totals_b=defaultdict(Decimal); links=defaultdict(set); reduction=defaultdict(Decimal)
    for a in allocations:
        if day(a['date'])>end: continue
        bid=str(a.get('bill_id') or ''); pid=str(a.get('payment_id') or ''); links[pid].add(bid)
        if not bid or bid not in bs or not pid or pid not in ps:
            block([bid],f'核销 {a.get("allocation_id")} 关联缺失、重复或无效'); continue
        p=ps[pid]
        if p['kind']!='receipt' or day(p['date'])>day(a['date']) or money(a['amount'])<=0:
            block([bid],f'核销 {a.get("allocation_id")} 时序、类型或金额异常'); continue
        totals_p[pid]+=money(a['amount']); totals_b[bid]+=money(a['amount'])
    for pid,amount in totals_p.items():
        if amount>money(ps[pid]['amount']): block(links[pid],f'流水 {pid} 超额核销')
    for bid,amount in totals_b.items():
        if amount>money(bs[bid]['amount']): block([bid],f'账单 {bid} 超额核销')
    for a in adjustments:
        if day(a['date'])>end: continue
        bid=str(a.get('bill_id') or '')
        if bid not in bs or a['kind']!='discount' or money(a['amount'])<0: block([bid],f'调整 {a.get("adjustment_id")} 关联、类型或金额异常'); continue
        reduction[bid]+=money(a['amount'])
    for bid,value in reduction.items():
        if value+totals_b[bid]>money(bs[bid]['amount']): block([bid],f'账单 {bid} 减免与核销合计超过账单')
    for p in payments:
        if day(p['date'])<=end and p['kind']=='refund':
            # Current normalized payment format has no original-transaction reference.
            global_reasons.append(f'退款 {p.get("payment_id")} 无明确原账单关联，影响范围未知')
        if day(p['date'])<=end and p['kind']=='receipt' and pc[str(p.get('payment_id') or '')]==1 and money(p['amount'])>totals_p[str(p['payment_id'])]:
            global_reasons.append(f'流水 {p.get("payment_id")} 存在未核销金额，归属影响范围未知')
    return reasons,global_reasons

def build(bills,payments,allocations,adjustments,start,end,tenant,evidence_confirmed=False):
    # A malformed/missing critical value never silently becomes zero.
    try:
        reasons,global_reasons=inspect(bills,payments,allocations,adjustments,end)
        r=calc(bills,payments,allocations,start,end,adjustments)
    except (ValueError,KeyError,TypeError,ArithmeticError) as exc:
        reasons={}; global_reasons=[f'输入异常，无法定位影响范围：{exc}']; r={'period_start':str(start),'as_of':str(end),'summary':{},'items':[],'issues':global_reasons}
    by_id={x['bill_id']:x for x in r['items']}; items=[]
    for b in bills:
        if tenant not in (None, '*') and str(b.get('tenant_id'))!=tenant: continue
        bid=str(b.get('bill_id') or ''); x=by_id.get(bid); why=list(global_reasons)+list(reasons.get(bid,[]))
        if not x: why.append('账单未能纳入有效核算，待核')
        blocked=bool(why); disputed=x['disputed'] if x else None
        items.append({'bill_id':bid,'project':str(b.get('project') or ''),'period':str(b.get('period') or '')[:7], 'fee_type':str(b.get('fee_type') or ''),
            'billed': x['billed'] if x else None,'received':x['received'] if x and not blocked else None,'discount':x['discount'] if x and not blocked else None,'other_adjustments':Decimal(0) if x and not blocked else None,
            'outstanding':x['outstanding'] if x and not blocked else None,'book_outstanding':x['outstanding'] if x and not blocked else None,
            'verifiable':x['verifiable'] if x and not blocked else None,'communicable_amount':x['verifiable'] if x and not blocked else None,'disputed':disputed,
            'status':'阻断' if blocked else '可复核','status_reasons':why,'basis':str(b.get('basis') or '账单来源待核'),
            'pending':'；'.join(why) if blocked else ('争议金额须核对；账单、收款及核销凭证待复核' if disputed else ('' if evidence_confirmed else '账单、收款及核销凭证待复核'))})
    if not items: global_reasons.append('未找到该商户账单或输入无法核算')
    status='全局阻断' if global_reasons else ('部分阻断' if reasons or any(i['status']=='阻断' for i in items) else '可复核')
    handoff={'schema_version':VERSION,'tenant_id':tenant if tenant not in (None, '*') else '__PROJECT_SUMMARY__','as_of':str(end),'period_start':str(start),'status':status,'status_reasons':list(dict.fromkeys(global_reasons+[v for values in reasons.values() for v in values]+[v for i in items for v in i['status_reasons']])),'items':items,
      'evidence_confirmed_by_operator':bool(evidence_confirmed),'definition':'账面余额为账单减有效核销和确认减免；可沟通金额为可复核账面余额减已标识争议，不是确定债权。异常金额用 null。'}
    return r,handoff

def decompose(r,payments,allocations,start,end):
    start=day(start); end=day(end); valid={x['bill_id']:x for x in r['items']}; ps={str(p['payment_id']):p for p in payments}; amounts={'current':Decimal(0),'historic':Decimal(0),'future':Decimal(0),'unallocated_receipts':Decimal(0),'refunds':Decimal(0),'unexplained':Decimal(0)}
    used=defaultdict(Decimal)
    for a in allocations:
        p=ps.get(str(a['payment_id'])); b=valid.get(str(a['bill_id']))
        if not p or not b or p['kind']!='receipt' or not(start<=day(p['date'])<=end) or day(a['date'])>end: continue
        v=money(a['amount']); used[str(a['payment_id'])]+=v
        group='historic' if b['period']<start.strftime('%Y-%m') else 'current' if b['period']<=end.strftime('%Y-%m') else 'future'
        amounts[group]+=v
    for pid,p in ps.items():
        if not start<=day(p['date'])<=end: continue
        if p['kind']=='refund': amounts['refunds']-=money(p['amount'])
        else: amounts['unallocated_receipts']+=money(p['amount'])-used[pid]
    return amounts

def document(r,handoff,payments,allocations,start,end,base=None,scope=False,coverage=False,plans=None):
    bad=handoff['status']!='可复核' or bool(r.get('issues'))
    report={'period_start':start,'as_of':end,'status':handoff['status'],'status_reasons':handoff['status_reasons'],'definitions':r.get('definitions'),
       'summary':None if bad else r['summary'],'provisional_summary':r.get('summary'),'summary_warning':'存在异常或待核，全局指标不得直接使用；暂算仅供定位。' if bad else '仍须确认数据完整性和全部凭证。',
       'grouped':None if bad else {d:grouped(r,d) for d in ('project','tenant_id','fee_type','age')},
       'cash_decomposition':None if bad else decompose(r,payments,allocations,start,end),
       'discount_by_fee':None if bad else {k:sum((x['discount'] for x in r['items'] if x['fee_type']==k),Decimal(0)) for k in set(x['fee_type'] for x in r['items'])},
       'issues':r.get('issues',[]),'details':r.get('items',[]),'plans':plans or [],'comparison':{'comparable':False,'reason':'缺基期，不能计算增幅'},'evidence':'每行 bill_id 关联原始账单、流水、核销及调整；请保留原始文件并依据来源与日期逐项复核。'}
    lookup={x['bill_id']:x for x in r.get('items',[])}
    priorities=[]; closed=[]
    for row in handoff['items']:
        detail=lookup.get(row['bill_id'],{}); age=int(detail.get('overdue_days',0))
        if row['status']=='可复核' and row['book_outstanding'] is not None and money(row['book_outstanding'])==0 and row['disputed'] is not None and money(row['disputed'])==0:
            closed.append({'bill_id':row['bill_id'],'status':'账面已结清，仍须核对凭证'}); continue
        priorities.append({'bill_id':row['bill_id'],'status':row['status'],'overdue_days':age,'disputed':row['disputed'],'communicable_amount':row['communicable_amount'],
           'next_step':'先核对异常及依据，暂停金额催缴' if row['status']=='阻断' else ('先分开核对争议及无争议部分' if row['disputed'] else '核对凭证后安排跟进'),'owner':'待指定','next_date':'待确认'})
    priorities.sort(key=lambda x:(0 if x['status']=='阻断' else 1,-x['overdue_days'],-(money(x['communicable_amount']) if x['communicable_amount'] is not None else Decimal(0)),x['bill_id']))
    report['follow_up_priority']={'rule':'阻断项先核对，再按逾期天数由高到低，同账龄按可沟通金额由高到低；争议另行核对，负责人和日期待指定。零余额且无争议记录单列，不列催缴。','items':priorities,'closed':closed}
    if base:
        report['comparison']={k:changes(r,base,k,coverage,scope) for k in ('mom','yoy')}
        if bad: report['comparison']={'comparable':False,'reason':'当期存在异常，不输出变化结论'}
        elif any(v.get('comparable') for v in report['comparison'].values() if isinstance(v,dict)):
            def historical(result,dim):
                start_month=result['period_start'][:7]; out=defaultdict(Decimal)
                for item in result['items']:
                    if item['period']<start_month: out[str(item[dim])]+=money(item['period_received'])
                return out
            report['historic_recovery_contribution']={}
            for dimension in ('project','tenant_id','fee_type'):
                c=historical(r,dimension); b=historical(base,dimension)
                report['historic_recovery_contribution'][dimension]=[{'group':key,'current':c[key],'base':b[key],'absolute_contribution':c[key]-b[key]} for key in sorted(set(c)|set(b))]
    return report

def render_summary(report,handoff):
    def cell(v): return '待核/不可用' if v is None else str(v).replace('|','／').replace('\n',' ').replace('\r',' ')
    def percent(v): return '待核/不可用' if v is None else f'{Decimal(str(v))*100:.2f}%'
    s=report['summary'] or {}; comp=report.get('comparison') or {}
    lines=['# 经营摘要','',f'统计期：{cell(report["period_start"])} 至 {cell(report["as_of"])}；商户：{cell(handoff["tenant_id"])}；状态：{cell(handoff["status"])}。',cell(report['summary_warning']),'',
           '| 指标 | 数值 | 指标 | 数值 |','|---|---:|---|---:|',
           f'| 当期应收 | {cell(s.get("current_billed"))} | 当期账单到账 | {cell(s.get("current_bill_received"))} |',
           f'| 当期回款率 | {percent(s.get("current_collection_rate"))} | 本期现金净到账 | {cell(s.get("period_net_cash"))} |',
           f'| 历史欠款回收 | {cell(s.get("historic_arrears_recovered"))} | 期末逾期余额 | {cell(s.get("overdue_balance"))} |',
           '', '## 同比与环比','', '| 比较 | 当期账单到账变化 | 增幅或不可比原因 |','|---|---:|---|']
    for label,key in [('同比','yoy'),('环比','mom')]:
        c=comp.get(key,comp)
        if c.get('comparable'):
            desc=percent(c.get('change_rate')) if c.get('change_rate') is not None else '基数为零，仅报绝对变化'
            lines.append(f'| {label} | {cell(c.get("difference"))} | {desc} |')
        else: lines.append(f'| {label} | 待核/不可比 | {cell(c.get("reason","缺基期，不能计算增幅"))} |')
    lines+=['','## 现金净到账增量分解','']
    delta=report.get('cash_change_decomposition')
    if not delta: lines.append('待核：缺少可比基期或现金分解未通过核对，不能计算增量。')
    else:
        names=[('current','当期账单'),('historic','历史欠款'),('future','未来账单'),('unallocated_receipts','未分配收款'),('refunds','退款'),('unexplained','无法解释'),('total','净到账增量合计')]
        lines+=['| 来源 | 较基期增减（元） |','|---|---:|']+[f'| {name} | {cell(delta.get(key))} |' for key,name in names]
    lines+=['','## 重点贡献与待核原因','']
    candidates=[]
    for k in ('mom','yoy'):
        c=comp.get(k,{})
        if c.get('comparable'):
            candidates=c.get('dimensions',{}).get('project',[]); break
    candidates=sorted(candidates,key=lambda x:abs(Decimal(str(x.get('absolute_contribution',0)))),reverse=True)[:3]
    if candidates:
        lines+=['| 项目 | 当期账单到账变化（元） |','|---|---:|']+[f'| {cell(x["group"])} | {cell(x["absolute_contribution"])} |' for x in candidates]
    else: lines.append('缺少可比数据，贡献待核。')
    lines.append('原因尚未核实；请核查账期、凭证和服务记录，不据相关性认定因果。')
    issues=list(dict.fromkeys(handoff['status_reasons']+report['issues']))
    lines+=['','## 异常与跟进','']
    lines.append('异常：'+('；'.join(cell(x) for x in issues[:3]) if issues else '未发现脚本可识别异常；仍需核对凭证。'))
    if len(issues)>3: lines.append(f'另有 {len(issues)-3} 项，详见 JSON。')
    follow=report['follow_up_priority']['items'][:3]
    if follow:
        lines+=['','| 账单 | 优先动作 | 负责人及时间 |','|---|---|---|']+[f'| {cell(x["bill_id"])} | {cell(x["next_step"])} | 待指定、待确认 |' for x in follow]
    else: lines.append('无待跟进账单；结清记录详见 JSON。')
    lines+=['','## 方案测算（假设，须审批）','']
    if report['plans']:
        lines+=['| 方案 | 30/60/90天累计预计（元） | 让利（元） |','|---|---|---:|']
        for plan in report['plans'][:3]:
            c=plan['calculation']; by=c['expected_by_day']; lines.append(f'| {cell(plan["name"])} | {cell(by.get("30"))} / {cell(by.get("60"))} / {cell(by.get("90"))} | {cell(c.get("discount"))} |')
    else: lines.append('未提供可核算方案或存在阻断，方案待核。')
    lines+=['','预计不是实收；账面或可沟通金额不等于确认债权。完整分组、账龄、依据、风险、方案假设和来源哈希见 `经营报告.json`。']
    return '\n'.join(lines)+'\n'

def main():
    p=argparse.ArgumentParser();
    for key in ('bills','payments','allocations','start','end','tenant','outdir'): p.add_argument('--'+key,required=True)
    p.add_argument('--adjustments'); p.add_argument('--base'); p.add_argument('--base-report'); p.add_argument('--coverage-confirmed',action='store_true'); p.add_argument('--scope-confirmed',action='store_true'); p.add_argument('--evidence-confirmed',action='store_true',help='仅在使用者明确确认账单、流水、核销和调整凭证核对后使用'); p.add_argument('--plans',help='JSON 数组，项目包括 balance、discount、payments [[天数,金额]]，仅为假设')
    a=p.parse_args(); paths=[a.bills,a.payments,a.allocations]+([a.adjustments] if a.adjustments else [])
    b,ps,al=[load(x) for x in paths[:3]]; adj=load(a.adjustments) if a.adjustments else []
    r,h=build(b,ps,al,adj,a.start,a.end,a.tenant,a.evidence_confirmed)
    plans=[]
    if a.plans:
        if h['status']!='可复核' or any(i['status']!='可复核' or i['communicable_amount'] is None for i in h['items']):
            raise ValueError('商户摘要存在阻断或缺失金额，禁止输出涉及金额的方案测算')
        eligible=sum((money(i['communicable_amount']) for i in h['items']),Decimal(0))
        for entry in json.loads(Path(a.plans).read_text(encoding='utf-8')):
            if money(entry['balance'])!=eligible: raise ValueError('方案基数必须等于当前商户可沟通金额合计，排除争议及阻断金额')
            plans.append({'name':entry['name'],'assumptions':entry['assumptions'],'basis':'本商户可沟通金额合计（排除已标识争议）；仍需复核凭证','calculation':scenario(entry['balance'],entry['discount'],entry['payments']),'risk':entry['risk']})
    base=json.loads(Path(a.base).read_text(encoding='utf-8')) if a.base else None
    report=document(r,h,ps,al,a.start,a.end,base,a.scope_confirmed,a.coverage_confirmed,plans)
    if a.base_report and base and report['comparison'] and any(v.get('comparable') for v in report['comparison'].values() if isinstance(v,dict)):
        br=json.loads(Path(a.base_report).read_text(encoding='utf-8'))
        if br.get('period_start')==base.get('period_start') and br.get('as_of')==base.get('as_of') and br.get('cash_decomposition') and report['cash_decomposition']:
            cur=report['cash_decomposition']; old=br['cash_decomposition']
            if set(cur)==set(old) and sum((money(v) for v in cur.values()),Decimal(0))==money(r['summary']['period_net_cash']) and sum((money(v) for v in old.values()),Decimal(0))==money(base['summary']['period_net_cash']):
                report['cash_change_decomposition']={k:money(cur[k])-money(old[k]) for k in cur}
                report['cash_change_decomposition']['total']=sum(report['cash_change_decomposition'].values(),Decimal(0))
            else: report['cash_change_warning']='基期或当期现金分解与净到账不一致，停止输出现金增量。'
    report['source_sha256']=[{'name':Path(x).name,'sha256':hashlib.sha256(Path(x).read_bytes()).hexdigest()} for x in paths+([a.base] if a.base else [])+([a.base_report] if a.base_report else [])+([a.plans] if a.plans else [])]
    out=Path(a.outdir); out.mkdir(parents=True,exist_ok=False)
    for filename,data in [('联动摘要.json',h),('经营报告.json',report),('核算明细.json',r)]:
        with (out/filename).open('x',encoding='utf-8') as f: json.dump(data,f,ensure_ascii=False,indent=2,default=str)
    with (out/'一页经营摘要.md').open('x',encoding='utf-8') as f: f.write(render_summary(report,h))
if __name__=='__main__': main()
