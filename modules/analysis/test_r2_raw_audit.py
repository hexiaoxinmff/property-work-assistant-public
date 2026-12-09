import csv, json, tempfile, unittest, sys
from pathlib import Path
from argparse import Namespace
BASE=Path(__file__).parent
sys.path.insert(0,str(BASE.parent/'manager'))
from report_pipeline import make_bundle
from summary_guard import validate

def write(path, header, rows):
    with Path(path).open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.writer(f); w.writerow(header); w.writerows(rows)

class RawAuditTests(unittest.TestCase):
    def scenario(self,td,allocs,cutoff='2026-11-30'):
        p=Path(td); b=p/'b.csv'; q=p/'p.csv'; a=p/'a.csv'; j=p/'j.csv'
        write(b,['bill_id','tenant_id','project','fee_type','period','due_date','amount','disputed','basis'],[
          ['A1','TA','P','租金','2026-11','2026-11-30','600','0','fiction'],['B1','TB','P','租金','2026-11','2026-11-30','600','0','fiction']])
        write(q,['payment_id','date','amount','kind'],[['P1','2026-11-10','800','receipt']])
        write(a,['allocation_id','payment_id','bill_id','date','amount'],allocs); write(j,['adjustment_id','bill_id','date','kind','amount'],[])
        return p,b,q,a,j,cutoff
    def run_scope(self,p,b,q,a,j,scope,tenant=None,name='out',end='2026-11-30',compare=None):
        out=p/name
        ns=Namespace(bills=str(b),payments=str(q),allocations=str(a),adjustments=str(j),start='2026-11-01',end=end,tenant=tenant,scope=scope,outdir=str(out),mapping=None,sheet_bills=None,sheet_payments=None,sheet_allocations=None,sheet_adjustments=None,evidence_confirmed=True,show_tenant_ids=False,compare_start=compare[0] if compare else None,compare_end=compare[1] if compare else None,comparison_confirmed=bool(compare),plans=None)
        return make_bundle(ns)
    def test_overallocated_shared_receipt_blocked_for_each_scope_and_guard(self):
        with tempfile.TemporaryDirectory() as td:
            p,b,q,a,j,_=self.scenario(td,[['AA','P1','A1','2026-11-10','600'],['AB','P1','B1','2026-11-10','600']])
            for scope,tenant in [('tenant','TA'),('tenant','TB'),('project',None)]:
                _,r=self.run_scope(p,b,q,a,j,scope,tenant,scope+str(tenant))
                self.assertIsNone(r['report']['summary']); self.assertIn(r['handoff']['status'],('部分阻断','全局阻断'))
                self.assertFalse(validate(r['handoff'])['allow_amount'])
                self.assertIsNone(r['report']['monthly_trend'][0]['cash_net'])
    def test_valid_shared_receipt_scoped_and_project_cash_reconciles(self):
        with tempfile.TemporaryDirectory() as td:
            p,b,q,a,j,_=self.scenario(td,[['AA','P1','A1','2026-11-10','500'],['AB','P1','B1','2026-11-10','300']])
            vals={}
            for scope,tenant in [('tenant','TA'),('tenant','TB'),('project',None)]:
                _,r=self.run_scope(p,b,q,a,j,scope,tenant,scope+str(tenant)); vals[tenant or 'project']=r
            self.assertEqual(str(vals['TA']['report']['summary']['period_net_cash']),'500.00')
            self.assertEqual(str(vals['TB']['report']['summary']['period_net_cash']),'300.00')
            self.assertEqual(str(vals['project']['report']['summary']['period_net_cash']),'800.00')
            self.assertTrue(vals['project']['report']['cash_reconciliation']['reconciles'])
            self.assertFalse(validate(vals['project']['handoff'])['allow_amount'])
    def test_post_cutoff_receipt_and_allocation_do_not_enter_current_period(self):
        with tempfile.TemporaryDirectory() as td:
            p,b,q,a,j,_=self.scenario(td,[['AA','P1','A1','2026-11-10','500']])
            write(q,['payment_id','date','amount','kind'],[['P1','2026-11-10','500','receipt'],['P2','2026-12-01','300','receipt']])
            with a.open('a',encoding='utf-8-sig',newline='') as f: csv.writer(f).writerow(['AC','P2','A1','2026-12-02','300'])
            _,r=self.run_scope(p,b,q,a,j,'tenant','TA','cutoff')
            self.assertIsNotNone(r['report']['summary'],msg=json.dumps(r['impact_scope'],ensure_ascii=False))
            self.assertEqual(str(r['report']['summary']['period_net_cash']),'500.00')
            self.assertEqual(str(r['report']['summary']['current_bill_received']),'500.00')

    def test_invalid_refund_in_comparison_base_blocks_comparison_only(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td); b=p/'b.csv'; q=p/'p.csv'; a=p/'a.csv'; j=p/'j.csv'
            write(b,['bill_id','tenant_id','project','fee_type','period','due_date','amount','disputed','basis'],[
              ['OCT','TA','P','租金','2026-10','2026-10-31','100000','0','fiction'],['NOV','TA','P','租金','2026-11','2026-11-30','100000','0','fiction'],['HIST','TA','P','租金','2026-09','2026-09-30','100000','0','fiction']])
            write(q,['payment_id','date','amount','kind'],[['O1','2026-10-10','90000','receipt'],['O2','2026-10-11','10000','receipt'],['N1','2026-11-10','80000','receipt'],['N2','2026-11-11','30000','receipt'],['BADREF','2026-10-20','无效','refund']])
            write(a,['allocation_id','payment_id','bill_id','date','amount'],[
              ['AO1','O1','OCT','2026-10-10','90000'],['AO2','O2','HIST','2026-10-11','10000'],['AN1','N1','NOV','2026-11-10','80000'],['AN2','N2','HIST','2026-11-11','30000']])
            write(j,['adjustment_id','bill_id','date','kind','amount'],[])
            _,r=self.run_scope(p,b,q,a,j,'tenant','TA','base_bad',compare=('2026-10-01','2026-10-31'))
            report=r['report']
            self.assertEqual(str(report['summary']['current_bill_received']),'80000.00')
            self.assertEqual(str(report['summary']['period_net_cash']),'110000.00')
            self.assertFalse(report['comparison']['comparable'])
            self.assertIsNone(report['comparison']['cash_net_change'])
            self.assertIsNone(report['comparison']['current_bill_received_change'])
            self.assertIsNone(report['comparison']['collection_rate_change_points'])
            self.assertIsNone(report['comparison']['cash_change_decomposition'])
            self.assertIn('基期导入质检',report['comparison']['reason'])

if __name__=='__main__': unittest.main()
