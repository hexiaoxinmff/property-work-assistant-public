import csv, json, tempfile, unittest
from argparse import Namespace
from pathlib import Path
from decimal import Decimal
BASE=Path(__file__).parent
from report_pipeline import make_bundle
from deliver import build
import sys
sys.path.insert(0, str(BASE.parent / 'manager'))
from summary_guard import validate as validate_handoff

def base_args(tmp,bills,payments,allocs,adjustments,start='2026-11-01',end='2026-11-30',tenant='T01',**kwargs):
    out=Path(tmp)/'out'
    return Namespace(bills=str(bills),payments=str(payments),allocations=str(allocs),adjustments=str(adjustments),start=start,end=end,tenant=tenant,outdir=str(out),mapping=None,sheet_bills=None,sheet_payments=None,sheet_allocations=None,sheet_adjustments=None,evidence_confirmed=True,show_tenant_ids=False,compare_start=kwargs.get('compare_start'),compare_end=kwargs.get('compare_end'),comparison_confirmed=kwargs.get('comparison_confirmed',False),scope=kwargs.get('scope','tenant'),plans=None)

def write(path, header, rows):
    with Path(path).open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.writer(f); w.writerow(header); w.writerows(rows)

class DeliveryTests(unittest.TestCase):
    def test_original_sample_and_b_contract(self):
        with tempfile.TemporaryDirectory() as td:
            a=base_args(td,BASE/'正常样表_账单.csv',BASE/'样表_流水.csv',BASE/'样表_核销.csv',BASE/'样表_调整.csv')
            out,result=make_bundle(a); s=result['report']['summary']
            self.assertEqual(str(s['current_billed']),'100000.00'); self.assertEqual(str(s['current_bill_received']),'80000.00')
            self.assertEqual(s['current_collection_rate'],Decimal('0.8')); self.assertEqual(str(s['period_net_cash']),'100000.00')
            self.assertEqual(str(s['historic_arrears_recovered']),'20000.00'); self.assertTrue(validate_handoff(json.loads((out/'联动摘要.json').read_text(encoding='utf-8')))['allow_amount'])
            html=(out/'同事查看版.html').read_text(encoding='utf-8')
            self.assertIn('当期账单到账',html); self.assertNotIn('T01',html); self.assertIn('现金净到账变化来源',html)
            self.assertTrue((out/'联动摘要.json').exists())
    def test_cash_rises_while_current_bill_collection_falls(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td); bills=p/'b.csv'; pays=p/'p.csv'; alloc=p/'a.csv'; adj=p/'j.csv'
            write(bills,['bill_id','tenant_id','project','fee_type','period','due_date','amount','disputed','basis'],[
              ['NOV','T1','P1','租金','2026-11','2026-11-01','100000','0','fixture'],['OCT','T1','P1','租金','2026-10','2026-10-01','100000','0','fixture'],['SEP','T1','P1','租金','2026-09','2026-09-01','100000','0','fixture']])
            write(pays,['payment_id','date','amount','kind'],[['O1','2026-10-10','90000','receipt'],['O2','2026-10-11','10000','receipt'],['N1','2026-11-10','80000','receipt'],['N2','2026-11-11','30000','receipt']])
            write(alloc,['allocation_id','payment_id','bill_id','date','amount'],[['A1','O1','OCT','2026-10-10','90000'],['A2','O2','SEP','2026-10-11','10000'],['A3','N1','NOV','2026-11-10','80000'],['A4','N2','SEP','2026-11-11','30000']])
            write(adj,['adjustment_id','bill_id','date','kind','amount'],[])
            a=base_args(td,bills,pays,alloc,adj,tenant='T1',compare_start='2026-10-01',compare_end='2026-10-31',comparison_confirmed=True)
            _,r=make_bundle(a); c=r['report']['comparison']
            self.assertIn('cash_net_change',c,msg=str(c)); self.assertEqual(c['cash_net_change'],'10000.00'); self.assertEqual(c['current_bill_received_change'],'-10000.00')
            self.assertEqual(c['cash_change_decomposition']['historic'],'20000.00'); self.assertTrue(c['cash_change_decomposition']['reconciles'])
    def test_overallocation_is_blocked_and_b_summary_refuses_amount(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td); b=p/'b.csv'; q=p/'p.csv'; a=p/'a.csv'; j=p/'j.csv'
            write(b,['bill_id','tenant_id','project','fee_type','period','due_date','amount','disputed','basis'],[['X','T2','P2','物业费','2026-11','2026-11-05','1000','0','fixture']])
            write(q,['payment_id','date','amount','kind'],[['P','2026-11-10','800','receipt']])
            write(a,['allocation_id','payment_id','bill_id','date','amount'],[['A','P','X','2026-11-10','900']])
            write(j,['adjustment_id','bill_id','date','kind','amount'],[])
            args=base_args(td,b,q,a,j,tenant='T2'); out,r=make_bundle(args)
            row=r['handoff']['items'][0]; self.assertIsNone(row['communicable_amount']); self.assertEqual(row['status'],'阻断')
            self.assertFalse(validate_handoff(json.loads((out/'联动摘要.json').read_text(encoding='utf-8')))['allow_amount'])
    def test_duplicate_unmatched_refund_zero_missing_base_and_partial_month(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td); b=p/'b.csv'; q=p/'p.csv'; a=p/'a.csv'; j=p/'j.csv'
            write(b,['bill_id','tenant_id','project','fee_type','period','due_date','amount','disputed','basis'],[['X','T3','P3','物业费','2026-11','2026-11-30','0','0','fixture']])
            write(q,['payment_id','date','amount','kind'],[['R','2026-11-02','100','refund'],['R','2026-11-02','100','refund']])
            write(a,['allocation_id','payment_id','bill_id','date','amount'],[]); write(j,['adjustment_id','bill_id','date','kind','amount'],[])
            args=base_args(td,b,q,a,j,end='2026-11-15',tenant='T3'); _,r=make_bundle(args)
            self.assertIsNone(r['calculation']['summary']['current_collection_rate'])
            self.assertFalse(r['report']['monthly_trend'][0]['full_month']); self.assertEqual(r['report']['monthly_trend'][0]['elapsed_days'],15)
            self.assertFalse(r['report']['comparison']['comparable'])
            self.assertTrue(any('重复' in x for x in r['report']['status_reasons']))
            self.assertTrue(any('退款' in x for x in r['report']['status_reasons']))
    def test_formula_cells_require_static_values_and_zero_dispute_not_assumed(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td); x=p/'multi.xlsx'
            from openpyxl import Workbook
            wb=Workbook(); ws=wb.active; ws.title='租金'
            ws.append(['账单编号','商户编号','项目','费用类型','归属期','到期日','应收金额','争议金额','依据'])
            ws.append(['0007','T4','P4','租金','2026-11','2026-11-10',100,0,'fixture'])
            ws2=wb.create_sheet('物业费'); ws2.append(['账单编号'])
            wb.save(x)
            from report_pipeline import read_source, normalize
            with self.assertRaisesRegex(ValueError,'多工作表须显式选择'):
                read_source(x)
            good,refs,q,bad=normalize('bills',x,'租金',None)
            self.assertEqual(good[0]['bill_id'],'0007'); self.assertEqual(q['valid_rows'],1)
            x2=p/'formula.xlsx'; wb2=Workbook(); w=wb2.active; w.append(['账单编号','商户编号','项目','费用类型','归属期','到期日','应收金额','争议金额','依据']); w.append(['x','t','p','租金','2026-11','2026-11-01','=1+2',0,'fixture']); wb2.save(x2)
            good,refs,q,bad=normalize('bills',x2,None,None); self.assertEqual(len(good),0); self.assertEqual(q['formula_rows'],1)
            missing=p/'missing.csv'; write(missing,['bill_id','tenant_id','project','fee_type','period','due_date','amount','basis'],[['x','t','p','租金','2026-11','2026-11-01','1','fixture']])
            with self.assertRaisesRegex(ValueError,'缺少必要列'):
                normalize('bills',missing,None,None)

    def test_blank_disputed_amount_is_not_assumed_zero(self):
        from report_pipeline import normalize
        with tempfile.TemporaryDirectory() as td:
            p=Path(td)/'blank.csv'
            write(p,['bill_id','tenant_id','project','fee_type','period','due_date','amount','disputed','basis'],[['x','t','p','租金','2026-11','2026-11-01','100','','fixture']])
            good,refs,q,bad=normalize('bills',p,None,None)
            self.assertEqual(good,[])
            self.assertEqual(q['discarded_rows'],1)
            self.assertTrue(bad[0]['reason'])

    def test_unmatched_allocation_blocks_instead_of_assuming_zero(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td); b=p/'b.csv'; q=p/'p.csv'; a=p/'a.csv'; j=p/'j.csv'
            write(b,['bill_id','tenant_id','project','fee_type','period','due_date','amount','disputed','basis'],[['X','T5','P5','物业费','2026-11','2026-11-30','100','0','fixture']])
            write(q,['payment_id','date','amount','kind'],[['P','2026-11-10','50','receipt']])
            write(a,['allocation_id','payment_id','bill_id','date','amount'],[['A','P','MISSING','2026-11-10','50']])
            write(j,['adjustment_id','bill_id','date','kind','amount'],[])
            args=base_args(td,b,q,a,j,tenant='T5'); out,r=make_bundle(args)
            self.assertIn(r['handoff']['status'],('全局阻断','部分阻断'))
            self.assertFalse(validate_handoff(json.loads((out/'联动摘要.json').read_text(encoding='utf-8')))['allow_amount'])
            self.assertTrue(r['sources']['analysis_issues'])
    def test_zero_base_comparison_reports_amount_and_points_without_growth(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td); b=p/'b.csv'; q=p/'p.csv'; a=p/'a.csv'; j=p/'j.csv'
            write(b,['bill_id','tenant_id','project','fee_type','period','due_date','amount','disputed','basis'],[['N','T6','P6','租金','2026-11','2026-11-30','100','0','fixture'],['O','T6','P6','租金','2026-10','2026-10-31','100','0','fixture']])
            write(q,['payment_id','date','amount','kind'],[['P','2026-11-10','50','receipt']])
            write(a,['allocation_id','payment_id','bill_id','date','amount'],[['A','P','N','2026-11-10','50']])
            write(j,['adjustment_id','bill_id','date','kind','amount'],[])
            args=base_args(td,b,q,a,j,tenant='T6',compare_start='2026-10-01',compare_end='2026-10-31',comparison_confirmed=True)
            _,r=make_bundle(args); c=r['report']['comparison']
            self.assertTrue(c['comparable']); self.assertEqual(c['current_bill_received_change'],'50.00')
            self.assertEqual(c['collection_rate_base'],0); self.assertEqual(c['collection_rate_change_points'],50.0)
            self.assertNotIn('growth_rate',c)
if __name__=='__main__': unittest.main(verbosity=2)
