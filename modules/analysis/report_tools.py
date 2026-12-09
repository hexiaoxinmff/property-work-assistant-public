"""离线字段识别、分组与同口径比较。每一步需要保留原表与用户核对。"""
import argparse, calendar, csv, json
from collections import defaultdict
from datetime import date
from decimal import Decimal
from pathlib import Path
from analyze import load, money
from options import scenario

ALIASES={
 'bill_id':['bill_id','账单编号','单据编号'], 'tenant_id':['tenant_id','商户编号','客户编号'],
 'project':['project','项目','项目名称'], 'fee_type':['fee_type','费用类型','费用性质'],
 'period':['period','归属期','账期'], 'due_date':['due_date','到期日'], 'amount':['amount','金额','应收金额','到账金额'],
 'disputed':['disputed','争议金额'], 'basis':['basis','依据','账单依据'], 'payment_id':['payment_id','流水编号','收款编号'],
 'date':['date','日期','到账日','调整日','核销日'], 'kind':['kind','类型','流水类型','调整类型'],
 'allocation_id':['allocation_id','核销编号'], 'adjustment_id':['adjustment_id','调整编号']}
FIELDS={'bills':['bill_id','tenant_id','project','fee_type','period','due_date','amount','disputed','basis'],
        'payments':['payment_id','date','amount','kind'], 'allocations':['allocation_id','payment_id','bill_id','date','amount'],
        'adjustments':['adjustment_id','bill_id','date','kind','amount']}

def field_map(headers,kind):
    result={}; conflicts=[]
    for field in FIELDS[kind]:
        matches=[h for h in headers if str(h).strip().lower() in [a.lower() for a in ALIASES[field]]]
        result[field]=matches[0] if len(matches)==1 else None
        if len(matches)>1: conflicts.append({'field':field,'candidates':matches})
    used=defaultdict(list)
    for f,h in result.items():
        if h is not None: used[h].append(f)
    for h,fs in used.items():
        if len(fs)>1:
            conflicts.append({'header':h,'fields':fs})
            for f in fs: result[f]=None
    return {'suggested_mapping':result,'missing_or_ambiguous':[k for k,v in result.items() if v is None],'conflicts':conflicts,'note':'仅建议，须逐项确认字段和金额语义，不自动转换类型或猜测关联。'}

def bucket(days):
    days=int(days)
    return '未逾期' if days<=0 else '1-30天' if days<=30 else '31-60天' if days<=60 else '61-90天' if days<=90 else '90天以上'

def grouped(result,dimension):
    start=result['period_start'][:7]; end=result['as_of'][:7]; groups=defaultdict(lambda:{'current_billed':Decimal(0),'current_bill_received':Decimal(0),'outstanding':Decimal(0),'overdue_balance':Decimal(0),'bill_ids':[]})
    for item in result['items']:
        key=bucket(item['overdue_days']) if dimension=='age' else item[dimension]
        g=groups[str(key)]; g['bill_ids'].append(item['bill_id']); out=money(item['outstanding']); g['outstanding']+=out
        if int(item['overdue_days'])>0: g['overdue_balance']+=out
        if start<=item['period']<=end:
            g['current_billed']+=money(item['billed']); g['current_bill_received']+=money(item['period_received'])
    for g in groups.values(): g['current_collection_rate']=g['current_bill_received']/g['current_billed'] if g['current_billed'] else None
    return dict(groups)

def _single_month(start,end): return start.day==1 and start.year==end.year and start.month==end.month
def comparable(current,base,kind,coverage,scope):
    cs=date.fromisoformat(current['period_start']); ce=date.fromisoformat(current['as_of']); bs=date.fromisoformat(base['period_start']); be=date.fromisoformat(base['as_of'])
    if not coverage or not scope: return False,'数据覆盖或项目及费用口径未确认'
    if current.get('issues') or base.get('issues'): return False,'存在待核事项，不生成差异结论'
    if not _single_month(cs,ce) or not _single_month(bs,be): return False,'仅支持单自然月从1日开始的比较'
    delta=(cs.year-bs.year)*12+cs.month-bs.month
    if delta != (12 if kind=='yoy' else 1): return False,'基期不是去年同期或前一个月'
    closed=ce.day==calendar.monthrange(ce.year,ce.month)[1] and be.day==calendar.monthrange(be.year,be.month)[1]
    if not closed and ce.day!=be.day: return False,'未结月比较必须是等长进度'
    return True,'口径由使用者确认；月份及进度已检查'

def changes(current,base,kind,coverage,scope):
    ok,reason=comparable(current,base,kind,coverage,scope)
    if not ok: return {'comparable':False,'reason':reason}
    output={'comparable':True,'reason':reason,'dimensions':{}}
    for dimension in ('project','tenant_id','fee_type','age'):
        c=grouped(current,dimension); b=grouped(base,dimension); rows=[]
        for key in sorted(set(c)|set(b)):
            # A newly appearing or absent group is zero only when completeness was explicitly confirmed.
            cv=c.get(key,{}).get('current_bill_received',Decimal(0)); bv=b.get(key,{}).get('current_bill_received',Decimal(0))
            rows.append({'group':key,'current':cv,'base':bv,'absolute_contribution':cv-bv,'base_bill_ids':b.get(key,{}).get('bill_ids',[]),'current_bill_ids':c.get(key,{}).get('bill_ids',[])})
        output['dimensions'][dimension]=rows
    c=money(current['summary']['current_bill_received']); b=money(base['summary']['current_bill_received'])
    output['metric']='当期账单到账'; output['current']=c; output['base']=b; output['difference']=c-b; output['change_rate']=(c-b)/b if b else None
    return output

def main():
    p=argparse.ArgumentParser(); sub=p.add_subparsers(dest='action',required=True)
    m=sub.add_parser('map'); m.add_argument('--input',required=True); m.add_argument('--kind',choices=FIELDS,required=True)
    g=sub.add_parser('groups'); g.add_argument('--input',required=True)
    c=sub.add_parser('compare'); c.add_argument('--current',required=True); c.add_argument('--base',required=True); c.add_argument('--kind',choices=['yoy','mom'],required=True); c.add_argument('--coverage-confirmed',action='store_true'); c.add_argument('--scope-confirmed',action='store_true')
    s=sub.add_parser('scenario'); s.add_argument('--balance',required=True); s.add_argument('--discount',default='0'); s.add_argument('--payment',action='append',required=True,help='天数:金额，可多次提供')
    a=p.parse_args()
    if a.action=='map':
        rows=load(a.input)
        if not rows: raise ValueError('数据为空，无法识别表头；请提供有记录的文件')
        result=field_map(list(rows[0]),a.kind)
    elif a.action=='groups':
        r=json.loads(Path(a.input).read_text(encoding='utf-8')); result={d:grouped(r,d) for d in ('project','tenant_id','fee_type','age')}
    elif a.action=='compare':
        c=json.loads(Path(a.current).read_text(encoding='utf-8')); b=json.loads(Path(a.base).read_text(encoding='utf-8')); result=changes(c,b,a.kind,a.coverage_confirmed,a.scope_confirmed)
    else:
        schedule=[(int(x.split(':',1)[0]),x.split(':',1)[1]) for x in a.payment]; result=scenario(a.balance,a.discount,schedule)
    print(json.dumps(result,ensure_ascii=False,indent=2,default=str))
if __name__=='__main__': main()
