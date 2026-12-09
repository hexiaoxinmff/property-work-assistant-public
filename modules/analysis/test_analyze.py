import unittest
import tempfile, subprocess, sys, json
from pathlib import Path
from decimal import Decimal
from analyze import calc, load, money
from options import compare, scenario
from report_tools import field_map, grouped, changes

def bill(id, period, amount, disputed='0'):
    return dict(bill_id=id,tenant_id='T01',project='P01',fee_type='物业费',period=period,due_date='2026-10-01',amount=amount,disputed=disputed,basis='虚构账单')
def payment(id, date, amount, kind='receipt'):
    return dict(payment_id=id,date=date,amount=amount,kind=kind)
def allocation(id,p,b,amount,date='2026-11-10'):
    return dict(allocation_id=id,payment_id=p,bill_id=b,date=date,amount=amount)
class TestAnalysis(unittest.TestCase):
    def go(self,b,p,a,adj=()): return calc(b,p,a,'2026-11-01','2026-11-30',adj)
    def test_required_case_and_split(self):
        r=self.go([bill('new','2026-11','100000'),bill('old','2026-10','30000')],[payment('p1','2026-11-10','30000'),payment('p2','2026-11-10','50000'),payment('p3','2026-11-10','20000')],[allocation('a','p1','new','30000'),allocation('b','p2','new','50000'),allocation('c','p3','old','20000')])
        self.assertEqual(r['summary']['current_collection_rate'],Decimal('.8')); self.assertEqual(r['summary']['period_net_cash'],100000); self.assertEqual(r['summary']['historic_arrears_recovered'],20000)
    def test_duplicate_excluded(self):
        r=self.go([bill('x','2026-11','100')],[payment('p','2026-11-10','50')]*2,[allocation('a','p','x','50')]); self.assertEqual(r['summary']['period_net_cash'],0); self.assertTrue(r['issues'])
    def test_refund_unmatched(self):
        r=self.go([bill('x','2026-11','100')],[payment('u','2026-11-12','40'),payment('r','2026-11-14','10','refund')],[]); self.assertEqual(r['summary']['period_net_cash'],30); self.assertEqual(len(r['issues']),2)
    def test_zero_base_and_missing(self):
        r=self.go([],[],[]); self.assertIsNone(r['summary']['current_collection_rate'])
    def test_overallocated_rejected(self):
        r=self.go([bill('x','2026-11','100')],[payment('p','2026-11-10','20')],[allocation('a','p','x','30')]); self.assertEqual(r['summary']['current_bill_received'],0)
    def test_disputed(self):
        r=self.go([bill('x','2026-11','100','20')],[],[]); self.assertEqual(r['items'][0]['verifiable'],80)
    def test_incomplete_month_labeled(self):
        r=calc([bill('x','2026-11','100')],[],[],'2026-11-01','2026-11-10'); self.assertEqual(r['as_of'],'2026-11-10')
    def test_cash_growth_not_improvement(self):
        r=self.go([bill('x','2026-11','100'),bill('old','2026-10','100')],[payment('p','2026-11-10','100')],[allocation('a','p','old','100')]); self.assertEqual(r['summary']['period_net_cash'],100); self.assertEqual(r['summary']['current_collection_rate'],0)
    def test_comparison_guards(self):
        self.assertIsNone(compare(10,0)['rate']); self.assertIsNone(compare(10,None)['difference']); self.assertIsNone(compare(10,5,False)['rate'])
    def test_scenarios(self):
        self.assertEqual(scenario(25000,0,[(30,10000),(60,8000),(90,7000)])['expected_by_day']['60'],18000)
        self.assertEqual(scenario(25000,2000,[(30,23000)])['expected_by_day']['90'],23000)
        with self.assertRaises(ValueError): scenario(100,50,[(30,60)])
    def test_excel_and_formula_refusal(self):
        from openpyxl import Workbook
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'test.xlsx'; w=Workbook(); w.active.append(['amount']); w.active.append([123]); w.save(p)
            self.assertEqual(load(p)[0]['amount'],123)
            w.active['A2']='=1+1'; w.save(p)
            with self.assertRaises(ValueError): load(p)
    def test_mapping_ambiguity(self):
        r=field_map(['账单编号','单据编号','商户编号'],'bills'); self.assertIsNone(r['suggested_mapping']['bill_id']); self.assertEqual(r['suggested_mapping']['tenant_id'],'商户编号')
    def test_empty_amount_and_header(self):
        with self.assertRaises(ValueError): money('')
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'empty.csv'; p.write_text('',encoding='utf8')
            with self.assertRaises(ValueError): load(p)
            p.write_text('wrong_header\n',encoding='utf8')
            with self.assertRaises(ValueError): calc(load(p),[],[],'2026-11-01','2026-11-30')
    def test_group_and_comparison(self):
        def result(month, end, val):
            return {'period_start':f'2026-{month}-01','as_of':f'2026-{month}-{end}','issues':[], 'items':[dict(project='P',tenant_id='T',fee_type='物业费',overdue_days=35,bill_id='B',outstanding='10',period=f'2026-{month}',billed='100',period_received=str(val))], 'summary':{'current_bill_received':str(val)}}
        current=result('11','15',60); previous=result('10','15',40)
        self.assertEqual(grouped(current,'age')['31-60天']['current_bill_received'],60)
        self.assertEqual(changes(current,previous,'mom',True,True)['difference'],20)
        self.assertFalse(changes(current,result('10','14',40),'mom',True,True)['comparable'])
        self.assertFalse(changes(current,previous,'mom',False,True)['comparable'])
        self.assertFalse(changes(current,result('09','15',40),'mom',True,True)['comparable'])
    def test_existing_output_not_overwritten(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'existing.json'; p.write_text('unchanged',encoding='utf8')
            base=Path(__file__).parent
            args=[sys.executable,str(base/'analyze.py'),'--bills',str(base/'样表_账单.csv'),'--payments',str(base/'样表_流水.csv'),'--allocations',str(base/'样表_核销.csv'),'--start','2026-11-01','--end','2026-11-30','--output',str(p)]
            r=subprocess.run(args,capture_output=True); self.assertNotEqual(r.returncode,0); self.assertEqual(p.read_text(encoding='utf8'),'unchanged')
    def test_joint_sample_matches_computation(self):
        base=Path(__file__).parent
        r=calc(load(base/'样表_账单.csv'),load(base/'样表_流水.csv'),load(base/'样表_核销.csv'),'2026-11-01','2026-11-30',load(base/'样表_调整.csv'))
        # Fictitious expected handoff kept inline to avoid shipping a generated JSON output.
        sample={"tenant_id":"T01","as_of":"2026-11-30","items":[
            {"bill_id":"NEW","project":"P01","period":"2026-11","fee_type":"物业费","billed":"100000","received":"80000","outstanding":"20000","verifiable":"15000","disputed":"5000","basis":"虚构当期账单","pending":"仍需凭证复核"},
            {"bill_id":"OLD","project":"P01","period":"2026-10","fee_type":"物业费","billed":"30000","received":"20000","outstanding":"10000","verifiable":"10000","disputed":"0","basis":"虚构历史账单","pending":"仍需凭证复核"}
        ]}
        self.assertEqual(sample['as_of'],r['as_of'])
        lookup={x['bill_id']:x for x in r['items']}
        for item in sample['items']:
            actual=lookup[item['bill_id']]; self.assertEqual(sample['tenant_id'],actual['tenant_id'])
            for key in ('project','period','fee_type','billed','received','outstanding','verifiable','disputed'):
                self.assertEqual(str(item[key]),str(actual[key]),key)
            self.assertTrue(item['pending']); self.assertTrue(item['basis'])
if __name__=='__main__': unittest.main()
