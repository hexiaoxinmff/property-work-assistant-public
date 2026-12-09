"""Build the restricted finance workbook from one report JSON using existing openpyxl."""
import json, sys
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference

def safe(value):
    if value is None: return '待核 / 不可用'
    if isinstance(value, str) and value[:1] in ('=', '+', '-', '@'): return "'" + value
    return value

def sheet(wb,name,subtitle,headers,rows,widths=None):
    ws=wb.create_sheet(name); ws.sheet_view.showGridLines=False
    ws.append([name]); ws.append([subtitle]); ws.append(headers)
    for row in rows: ws.append([safe(x) for x in row])
    for cell in ws[1]: cell.font=Font(name='Microsoft YaHei',size=14,bold=True,color='233B50')
    for cell in ws[3]: cell.font=Font(name='Microsoft YaHei',bold=True,color='FFFFFF'); cell.fill=PatternFill('solid',fgColor='233B50')
    for row in ws.iter_rows(min_row=1):
        for cell in row: cell.alignment=Alignment(vertical='center',wrap_text=True)
    ws.freeze_panes='A4'; ws.auto_filter.ref=f'A3:{get_column_letter(len(headers))}{max(3,ws.max_row)}'
    if widths:
        for i,width in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=width
    else:
        for i in range(1,len(headers)+1): ws.column_dimensions[get_column_letter(i)].width=min(42,max(14,max((len(str(ws.cell(r,i).value or '')) for r in range(3,ws.max_row+1)),default=12)+2))
    return ws

def main(source,destination):
    root=json.loads(Path(source).read_text(encoding='utf-8')); r=root.get('report') or root; calc=root.get('calculation') or {}; hand=root.get('handoff') or {}
    subtitle=f"{r.get('report_scope_label','范围待核')}｜{r.get('period_start','待核')} 至 {r.get('as_of','待核')}｜版本 {r.get('report_version','待核')}"
    s=r.get('summary') or {}; wb=Workbook(); wb.remove(wb.active)
    overview=[('数据完整性',r.get('status')),('当期应收',s.get('current_billed')),('当期账单到账',s.get('current_bill_received')),('当期回款率',s.get('current_collection_rate')),('历史欠款回收',s.get('historic_arrears_recovered')),('现金净到账',s.get('period_net_cash')),('期末逾期余额',s.get('overdue_balance'))]
    if r.get('comparison'):
        c=r['comparison']; overview += [('比较状态','可比' if c.get('comparable') else c.get('reason')),('现金净到账变化',c.get('cash_net_change')),('当期账单到账变化',c.get('current_bill_received_change')),('回款率变化百分点',c.get('collection_rate_change_points'))]
    ws=sheet(wb,'经营概览',subtitle,['指标','结果'],overview,[26,42])
    comp=r.get('comparison') or {}; delta=comp.get('cash_change_decomposition') or {}
    sheet(wb,'指标口径',subtitle,['指标','定义/依据','值'],[
      ('当期回款率','当期账单到账 ÷ 当期应收；汇总先加总再相除',s.get('current_collection_rate')),
      ('现金净到账','统计期收款减退款；到账不等于收入或利润',s.get('period_net_cash')),
      ('比较基期',str(comp.get('period_base','待核')),comp.get('comparison_mode')),
      ('现金变化分解','当期/历史/未来/未分配/退款/差异必须勾稽',json.dumps(delta,ensure_ascii=False))])
    byid={str(x.get('bill_id')):x for x in calc.get('items',[])}
    refs=(root.get('sources') or {}).get('row_refs',{}).get('bills',{})
    detail_rows=[]
    for x in hand.get('items',[]):
        detail=byid.get(str(x.get('bill_id')),{})
        loc=refs.get(str(x.get('bill_id')),[]); loc=loc[0] if loc else {}
        detail_rows.append([x.get(k) for k in ('bill_id','tenant_id','project','fee_type','period')]+[x.get('billed'),x.get('received'),detail.get('period_received'),x.get('outstanding'),x.get('disputed'),x.get('communicable_amount'),x.get('status'),loc.get('source_file'),loc.get('sheet'),loc.get('row')])
    sheet(wb,'对账明细',subtitle,['账单编号','商户编号','项目','费用','归属期','应收','已核销','当期核销','余额','争议','可沟通金额','状态','来源文件','工作表','原始行'],detail_rows)
    quality=[]
    for x in r.get('source_quality',[]): quality.append(['来源汇总',x.get('role'),x.get('file'),x.get('sheet'),x.get('source_rows'),x.get('valid_rows'),x.get('held_rows'),x.get('discarded_rows'),''])
    for x in r.get('rejected_rows',[]): quality.append(['导入隔离',x.get('role'),x.get('source'),x.get('sheet'),x.get('row'),x.get('status'),'','','; '.join((x.get('reason',''),str(x.get('impact_scope',''))))])
    for x in (root.get('sources') or {}).get('analysis_issues',[]): quality.append(['核算异常','',x.get('source'),x.get('sheet'),x.get('row'),'待核','','',x.get('reason')])
    sheet(wb,'数据异常',subtitle,['类别','来源类型','来源文件','工作表','原始行','状态','有效行','待核/剔除','原因及影响范围'],quality)
    tasks=(r.get('follow_up_priority') or {}).get('items',[])
    sheet(wb,'跟进清单',subtitle,['账单编号','项目','费用','归属期','状态','争议','可沟通金额','建议动作','负责人'],[[t.get(k) for k in ('bill_id','project','fee_type','period','status','disputed','communicable_amount','next_step','owner')] for t in tasks])
    Path(destination).parent.mkdir(parents=True,exist_ok=True); wb.save(destination)
    print(json.dumps({'saved':str(destination),'sheets':wb.sheetnames},ensure_ascii=False))

if __name__=='__main__':
    if len(sys.argv)!=3: raise SystemExit('usage: python build_workbook.py report.json output.xlsx')
    main(sys.argv[1],sys.argv[2])
