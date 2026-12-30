import sys
import unittest
from pathlib import Path
from collections import Counter
import openpyxl
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'scripts'))
from build_audit import audit,read_source,summarize,sql_verify,DEPTS,FIELDS
class HRTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.rows=read_source()
        cls.audited=audit(cls.rows)
        cls.metrics=summarize(cls.rows,cls.audited)
    def test_source_rows(self):
        self.assertEqual(len(self.rows),503)
        self.assertEqual(self.metrics['unique_ids'],500)
        self.assertEqual(self.rows[0]['Department'],' Sales ')
    def test_duplicate_groups(self):
        self.assertEqual(self.metrics['duplicate_groups'],{'EMP042':3,'EMP043':2})
        self.assertEqual(self.metrics['extra_rows'],3)
        self.assertEqual(sum(r['DuplicateID'] for r in self.audited),5)
        self.assertTrue(all(r['Decision']=='Review' for r in self.audited if r['DuplicateID']))
    def test_flag_counts(self):
        self.assertEqual(self.metrics['flag_counts_before'],{'MissingEmail':10,'MissingPhone':8,'MissingDOB':5,'BadDepartment':22,'DuplicateID':5,'MissingID':0})
        self.assertEqual(self.metrics['affected_before'],46)
        self.assertEqual(sum(self.metrics['flag_counts_before'].values()),50)
    def test_repair(self):
        self.assertEqual(self.metrics['repaired_rows'],18)
        self.assertEqual(self.metrics['flag_counts_after']['BadDepartment'],4)
        self.assertTrue(all(r['AfterError']<=r['HasError'] for r in self.audited))
    def test_reconciliation(self):
        self.assertEqual(self.metrics['accepted_rows'],475)
        self.assertEqual(self.metrics['review_rows'],28)
        self.assertEqual(self.metrics['raw_rows'],self.metrics['accepted_rows']+self.metrics['review_rows'])
        accepted=[r for r in self.audited if r['Decision']=='Accept']
        self.assertEqual(len(accepted),len({r['EmployeeID'] for r in accepted}))
        self.assertTrue(all(r['Department'] in DEPTS for r in accepted))
    def test_workforce(self):
        self.assertEqual(self.metrics['active_headcount'],439)
        self.assertEqual(self.metrics['left_employees'],36)
        self.assertEqual(self.metrics['active_by_department'],{'IT':129,'Sales':108,'Operations':95,'Finance':65,'HR':42})
    def test_sql_row_agreement(self):
        self.assertEqual(sql_verify(self.rows,self.audited,self.metrics),(503,3,46,28,475,439))
    def test_excel_values(self):
        wb=openpyxl.load_workbook(ROOT/'Data_Quality_Report.xlsx',data_only=True)
        self.assertEqual([wb['Summary'][f'B{i}'].value for i in range(2,6)],[503,475,28,0])
        self.assertAlmostEqual(wb['Summary']['B6'].value,46/503)
        self.assertAlmostEqual(wb['Summary']['B7'].value,28/503)
        self.assertEqual([wb['Checks'].cell(505,i).value for i in range(1,8)],[10,8,5,22,5,0,46])
        self.assertEqual(wb['Checks']['J2'].value,3)
        self.assertEqual(wb['Employees'].max_row,476)
        self.assertEqual(wb['Rejected'].max_row,29)
    def test_excel_formulas(self):
        wb=openpyxl.load_workbook(ROOT/'Data_Quality_Report.xlsx',data_only=False)
        self.assertEqual(wb['Source'].tables['Raw'].ref,'A1:J504')
        self.assertEqual(wb['Checks']['A504'].value,'=--(LEN(TRIM(Source!C504))=0)')
        self.assertIn('EmployeeAudit[HasError]',wb['Summary']['B6'].value)
    def test_fixture_duplicate_triple_and_unapproved_department(self):
        base=dict.fromkeys(FIELDS,'example')
        base.update(EmployeeID=' A ',Department=' Ops ',Email='e',Phone='TEST',DateOfBirth='1970-01-01')
        rows=[base.copy() for _ in range(3)]+[{**base,'EmployeeID':'B','Department':'sales'}]
        result=audit(rows)
        self.assertTrue(all(r['AfterError']==1 for r in result))
        self.assertEqual([r['Department'] for r in result],['Operations','Operations','Operations','sales'])
        self.assertEqual([r['DuplicateID'] for r in result],[1,1,1,0])
if __name__=='__main__': unittest.main()
