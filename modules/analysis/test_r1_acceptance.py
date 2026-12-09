import csv, json, tempfile, unittest
from pathlib import Path
from argparse import Namespace
from openpyxl import Workbook
BASE=Path(__file__).parent
from report_pipeline import make_bundle
import sys
sys.path.insert(0,str(BASE.parent/'manager'))
from summary_guard import validate

def write(p,h,rows):
    with Path(p).open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.writer(f); w.writerow(h); w.writerows(rows)

def args(td,b,p,a,j,tenant='TA',scope='tenant',**kw):
    return Namespace(bills=str(b),payments=str(p),allocations=str(a),adjustments=str(j),start=kw.get('start','2026-11-01'),end=kw.get('end','2026-11-30'),tenant=tenant,scope=scope,outdir=str(Path(td)/kw.get('out_name','out')),mapping=None,sheet_bills=None,sheet_payments=None,sheet_allocations=None,sheet_adjustments=None,evidence_confirmed=True,show_tenant_ids=False,compare_start=kw.get('compare_start'),compare_end=kw.get('compare_end'),comparison_confirmed=kw.get('comparison_confirmed',False),plans=None)

class R1Acceptance(unittest.TestCase):
    def setUp(self): self.t=tempfile.TemporaryDirectory(); self.p=Path(self.t.name); self.b=self.p/'b.csv'; self.pay=self.p/'p.csv'; self.al=self.p/'a.csv'; self.adj=self.p/'j.csv'
    def tearDown(self): self.t.cleanup()
    def fixture(self,bills,payments,allocs,adjustments=()):
        write(self.b,['bill_id','tenant_id','project','fee_type','period','due_date','amount','disputed','basis'],bills)
        write(self.pay,['payment_id','date','amount','kind'],payments)
        write(self.al,['allocation_id','payment_id','bill_id','date','amount'],allocs)
        write(self.adj,['adjustment_id','bill_id','date','kind','amount'],adjustments)
    def test_tenant_and_project_scopes_do_not_mix_and_project_handoff_is_denied(self):
        self.fixture([['A1','TA','P','租金','2026-11','2026-11-30','100','0','fake'],['B1','TB','P','租金','2026-11','2026-11-30','300','0','fake']], [['MIX','2026-11-10','400','receipt']], [['AA','MIX','A1','2026-11-10','100'],['AB','MIX','B1','2026-11-10','300']])
        _,one=make_bundle(args(self.t.name,self.b,self.pay,self.al,self.adj))
        self.assertEqual(str(one['report']['summary']['current_billed']),'100.00')
        self.assertEqual(str(one['report']['summary']['period_net_cash']),'100.00')
        self.assertEqual({x['bill_id'] for x in one['report']['details']},{'A1'})
        _,project=make_bundle(args(self.t.name,self.b,self.pay,self.al,self.adj,scope='project',out_name='out_project'))
        self.assertEqual(str(project['report']['summary']['current_billed']),'400.00')
        self.assertEqual(str(project['report']['summary']['period_net_cash']),'400.00')
        self.assertEqual(project['handoff']['status'],'全局阻断')
        self.assertFalse(validate(project['handoff'])['allow_amount'])
        self.assertEqual(project['report']['report_scope_label'],'项目经营汇总')
        self.assertEqual(one['report']['report_scope_label'],'单商户分析')
        html=(self.p/'out'/'同事查看版.html').read_text(encoding='utf-8')
        self.assertNotIn('TA',html); self.assertNotIn('TB',html); self.assertNotIn('bill_id',html); self.assertNotIn(str(self.b),html)
        write(self.pay,['payment_id','date','amount','kind'],[['MIX','2026-11-10','400','receipt'],['UNASSIGNED','2026-11-11','25','receipt']])
        _,unassigned=make_bundle(args(self.t.name,self.b,self.pay,self.al,self.adj,out_name='out_unassigned'))
        self.assertEqual(unassigned['handoff']['status'],'全局阻断'); self.assertIsNone(unassigned['report']['summary'])
        self.assertFalse(validate(unassigned['handoff'])['allow_amount'])
    def test_invalid_refund_or_formula_allocation_blocks_valid_rows_and_guard(self):
        self.fixture([['A1','TA','P','租金','2026-11','2026-11-30','1000','0','fake']], [['PA','2026-11-10','800','receipt']], [['AA','PA','A1','2026-11-10','800']])
        with self.pay.open('a',encoding='utf-8-sig',newline='') as f: csv.writer(f).writerow(['BADREF','2026-11-11','bad-amount','refund'])
        _,r=make_bundle(args(self.t.name,self.b,self.pay,self.al,self.adj))
        self.assertEqual(r['handoff']['status'],'全局阻断'); self.assertIsNone(r['report']['summary'])
        self.assertIsNone(r['handoff']['items'][0]['communicable_amount']); self.assertFalse(validate(r['handoff'])['allow_amount'])
        x=self.p/'formula.xlsx'; wb=Workbook(); ws=wb.active
        ws.append(['核销编号','流水编号','账单编号','核销日期','核销金额']); ws.append(['AF','PA','A1','2026-11-10','=800']) ; wb.save(x)
        out=self.p/'out2'
        a=args(self.t.name,self.b,self.pay,x,self.adj); a.outdir=str(out); a.sheet_allocations='Sheet'
        _,r2=make_bundle(a)
        self.assertEqual(r2['handoff']['status'],'全局阻断'); self.assertIsNone(r2['report']['summary'])
        self.assertFalse(validate(r2['handoff'])['allow_amount'])
        q=json.loads((out/'数据质检.json').read_text(encoding='utf-8'))
        self.assertTrue(any('公式' in x.get('reason','') for x in q['rejected_rows']))
    def test_full_month_october_to_shorter_november_is_comparable_and_trend_has_no_gap(self):
        self.fixture([['N','TA','P','租金','2026-11','2026-11-30','100000','0','fake'],['O','TA','P','租金','2026-10','2026-10-31','100000','0','fake'],['H','TA','P','租金','2026-09','2026-09-30','100000','0','fake']], [['O1','2026-10-10','90000','receipt'],['O2','2026-10-11','10000','receipt'],['N1','2026-11-10','80000','receipt'],['N2','2026-11-11','30000','receipt']], [['A1','O1','O','2026-10-10','90000'],['A2','O2','H','2026-10-11','10000'],['A3','N1','N','2026-11-10','80000'],['A4','N2','H','2026-11-11','30000']])
        a=args(self.t.name,self.b,self.pay,self.al,self.adj,compare_start='2026-10-01',compare_end='2026-10-31',comparison_confirmed=True)
        _,r=make_bundle(a); c=r['report']['comparison']
        self.assertTrue(c['comparable']); self.assertEqual(c['comparison_mode'],'环比完整自然月')
        self.assertEqual(c['cash_net_change'],'10000.00'); self.assertEqual(c['current_bill_received_change'],'-10000.00')
        self.assertEqual(c['cash_change_decomposition']['historic'],'20000.00')
        self.assertEqual(len(r['report']['monthly_trend']),1)
    def test_overlapping_or_partial_unequal_comparison_is_rejected(self):
        self.fixture([['N','TA','P','租金','2026-11','2026-11-30','10','0','fake'],['O','TA','P','租金','2026-10','2026-10-31','10','0','fake']],[],[])
        a=args(self.t.name,self.b,self.pay,self.al,self.adj,compare_start='2026-10-01',compare_end='2026-11-01',comparison_confirmed=True)
        _,r=make_bundle(a); self.assertFalse(r['report']['comparison']['comparable'])
    def test_leap_year_full_months_and_equal_elapsed_open_months_are_comparable(self):
        self.fixture([['N','TA','P','租金','2025-02','2025-02-28','100','0','fake'],['O','TA','P','租金','2024-02','2024-02-29','100','0','fake']], [['PN','2025-02-10','50','receipt'],['PO','2024-02-10','40','receipt']], [['AN','PN','N','2025-02-10','50'],['AO','PO','O','2024-02-10','40']])
        a=args(self.t.name,self.b,self.pay,self.al,self.adj,start='2025-02-01',end='2025-02-28',compare_start='2024-02-01',compare_end='2024-02-29',comparison_confirmed=True)
        _,r=make_bundle(a); self.assertTrue(r['report']['comparison']['comparable'],msg=str(r['report']['comparison']))
        # Re-run as equivalent elapsed days for two unfinished months.
        a=args(self.t.name,self.b,self.pay,self.al,self.adj,start='2025-02-01',end='2025-02-15',compare_start='2024-02-01',compare_end='2024-02-15',comparison_confirmed=True,out_name='partial')
        _,r=make_bundle(a); self.assertTrue(r['report']['comparison']['comparable'],msg=str(r['report']['comparison']))
        self.assertEqual(r['report']['comparison']['comparison_mode'],'同比未结月等进度')
    def test_missing_month_and_zero_base_are_not_drawn_as_zero(self):
        self.fixture([['N','TA','P','租金','2026-11','2026-11-30','100','0','fake']], [['PN','2026-11-10','50','receipt']], [['AN','PN','N','2026-11-10','50']])
        a=args(self.t.name,self.b,self.pay,self.al,self.adj,compare_start='2026-10-01',compare_end='2026-10-31',comparison_confirmed=True)
        _,r=make_bundle(a)
        self.assertFalse(r['report']['comparison']['comparable'])
        self.assertTrue(r['report']['monthly_trend'][0]['full_month'])
        self.assertEqual(r['report']['monthly_trend'][0]['status'],'可复核')

if __name__=='__main__': unittest.main(verbosity=2)
