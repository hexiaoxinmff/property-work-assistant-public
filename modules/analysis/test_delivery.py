import json, tempfile, unittest, subprocess, sys
from pathlib import Path
from decimal import Decimal
from analyze import load
from deliver import build, document, decompose, render_summary
from test_analyze import bill, payment, allocation

class DeliveryTests(unittest.TestCase):
    def build(self,b,p,a,j=()): return build(b,p,a,j,'2026-11-01','2026-11-30','T01')
    def test_clean_fixed(self):
        b=[bill('new','2026-11','100000'),bill('old','2026-10','30000')]; p=[payment('p','2026-11-10','80000'),payment('q','2026-11-10','20000')]; a=[allocation('a','p','new','80000'),allocation('b','q','old','20000')]
        r,h=self.build(b,p,a); d=document(r,h,p,a,'2026-11-01','2026-11-30'); self.assertEqual(r['summary']['current_collection_rate'],Decimal('.8')); self.assertEqual(r['summary']['period_net_cash'],100000); self.assertEqual(d['cash_decomposition']['historic'],20000); self.assertEqual(h['status'],'可复核')
    def test_duplicate_payment_blocks_related_not_clean(self):
        b=[bill('one','2026-11','100'),bill('two','2026-11','100')]; p=[payment('p','2026-11-10','50')]*2; a=[allocation('a','p','one','50')]
        _,h=self.build(b,p,a); self.assertEqual(h['status'],'部分阻断'); x={i['bill_id']:i for i in h['items']}; self.assertIsNone(x['one']['communicable_amount']); self.assertIsNone(x['one']['outstanding']); self.assertEqual(x['two']['status'],'可复核')
    def test_duplicate_allocation_and_overallocation(self):
        b=[bill('x','2026-11','100')]; p=[payment('p','2026-11-10','20')]; a=[allocation('a','p','x','30')]*2
        _,h=self.build(b,p,a); self.assertEqual(h['items'][0]['status'],'阻断'); self.assertIsNone(h['items'][0]['book_outstanding']); self.assertTrue(h['items'][0]['status_reasons'])
    def test_missing_payment_relation_and_unknown_bill(self):
        b=[bill('x','2026-11','100')]
        _,h=self.build(b,[],[allocation('a','missing','x','20')]); self.assertEqual(h['items'][0]['status'],'阻断')
        _,h=self.build(b,[],[allocation('a','missing','unknown','20')]); self.assertEqual(h['status'],'全局阻断'); self.assertIsNone(h['items'][0]['communicable_amount'])
    def test_refund_global_and_adjustment_local(self):
        b=[bill('x','2026-11','100')]; p=[payment('p','2026-11-10','20','refund')]
        _,h=self.build(b,p,[]); self.assertEqual(h['status'],'全局阻断'); self.assertIsNone(h['items'][0]['outstanding'])
        _,h=self.build(b,[],[],[dict(adjustment_id='a',bill_id='x',date='2026-11-10',kind='writeoff',amount='10')]); self.assertEqual(h['status'],'部分阻断')
    def test_overpaid_payment_propagates_to_all(self):
        b=[bill('x','2026-11','100'),bill('y','2026-11','100')]; p=[payment('p','2026-11-10','50')]; a=[allocation('1','p','x','30'),allocation('2','p','y','30')]
        _,h=self.build(b,p,a); self.assertTrue(all(x['status']=='阻断' and x['received'] is None for x in h['items']))
    def test_disputed_separate(self):
        r,h=self.build([bill('x','2026-11','100','20')],[],[]); i=h['items'][0]; self.assertEqual(i['book_outstanding'],100); self.assertEqual(i['communicable_amount'],80); self.assertEqual(i['disputed'],20); self.assertTrue(i['pending'])
    def test_cash_rise_collection_fall(self):
        b=[bill('new','2026-11','100'),bill('old','2026-10','200')]; p=[payment('p','2026-11-10','100')]; a=[allocation('a','p','old','100')]
        r,h=self.build(b,p,a); d=document(r,h,p,a,'2026-11-01','2026-11-30'); self.assertEqual(d['summary']['period_net_cash'],100); self.assertEqual(d['summary']['current_collection_rate'],0); self.assertEqual(d['cash_decomposition']['historic'],100)
    def test_unallocated_is_global_block(self):
        _,h=self.build([bill('x','2026-11','100')],[payment('p','2026-11-10','20')],[])
        self.assertEqual(h['status'],'全局阻断'); self.assertIsNone(h['items'][0]['communicable_amount'])
    def test_cli_blocks_invalid_plan_amount(self):
        root=Path(__file__).parent
        with tempfile.TemporaryDirectory() as d:
            plan=Path(d)/'plans.json'; plan.write_text(json.dumps([{'name':'test','balance':'999999','discount':'0','payments':[[30,'0']],'assumptions':'test','risk':'test'}]),encoding='utf-8')
            args=[sys.executable,str(root/'deliver.py'),'--bills',str(root/'正常样表_账单.csv'),'--payments',str(root/'样表_流水.csv'),'--allocations',str(root/'样表_核销.csv'),'--start','2026-11-01','--end','2026-11-30','--tenant','T01','--plans',str(plan),'--outdir',str(Path(d)/'out')]
            r=subprocess.run(args,capture_output=True); self.assertNotEqual(r.returncode,0); self.assertFalse((Path(d)/'out').exists())
            args[args.index(str(root/'样表_核销.csv'))]=str(root/'异常样表_核销.csv')
            r=subprocess.run(args,capture_output=True); self.assertNotEqual(r.returncode,0); self.assertFalse((Path(d)/'out').exists())
    def test_zero_balance_excluded_and_missing_base_explained(self):
        b=[bill('closed','2026-10','100'),bill('open','2026-11','100')]; p=[payment('p','2026-11-10','100')]; a=[allocation('a','p','closed','100')]
        r,h=self.build(b,p,a); d=document(r,h,p,a,'2026-11-01','2026-11-30')
        self.assertEqual([x['bill_id'] for x in d['follow_up_priority']['items']],['open'])
        self.assertEqual(d['follow_up_priority']['closed'][0]['bill_id'],'closed')
        self.assertIn('缺基期',d['comparison']['reason'])
    def test_readable_summary_uses_cash_increment_not_current_composition(self):
        b=[bill('x','2026-11','100')]; p=[payment('p','2026-11-10','30')]; a=[allocation('a','p','x','30')]
        r,h=self.build(b,p,a); d=document(r,h,p,a,'2026-11-01','2026-11-30')
        without=render_summary(d,h); self.assertIn('缺少可比基期',without); self.assertNotIn('{"',without)
        d['cash_change_decomposition']={'current':Decimal('7'),'historic':Decimal('2'),'future':Decimal(0),'unallocated_receipts':Decimal(0),'refunds':Decimal(0),'unexplained':Decimal(0),'total':Decimal('9')}
        text=render_summary(d,h); self.assertIn('| 当期账单 | 7 |',text); self.assertIn('| 历史欠款 | 2 |',text); self.assertIn('| 净到账增量合计 | 9 |',text); self.assertNotIn('| 当期账单 | 30 |',text)
if __name__=='__main__': unittest.main()
