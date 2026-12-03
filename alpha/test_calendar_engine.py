import tempfile,unittest,hashlib
from pathlib import Path
from openpyxl import Workbook,load_workbook
from engine import detect
from calendar_engine import calculate,export
class CalendarTests(unittest.TestCase):
    def test_scope(self):
        with tempfile.TemporaryDirectory() as tmp:
            a,b,out=[Path(tmp)/x for x in ('base.xlsx','fact.xlsx','report.xlsx')]
            def write(p,rows):
                w=Workbook();s=w.active;s.append(['Таб. №','ФИО','Подразделение']+list(range(1,31)))
                for row in rows:s.append(row)
                w.save(p)
            write(a,[['001','Тестов Т.Т.','А']+[10]*15+[None]*15,['001','Тестов Т.Т.','Б']+[None]*15+[8]*15,['002','Тестов В.В.','А']+[10]*30,['003','Тестов С.С.','Б']+[10]*30])
            write(b,[['001','Тестов Т.Т.','А']+['НН']+[10]*29])
            def spec(p):
                w=load_workbook(p,read_only=True);m=detect(w.active);w.close();return (p,'Sheet',m,1,30)
            before=[hashlib.sha256(p.read_bytes()).digest() for p in (a,b)]
            r=calculate(spec(a),[spec(b)],2026,11,'А',[])
            self.assertEqual(len(r['rows']),2)
            row=next(x for x in r['rows'] if x['id']=='001')
            self.assertEqual(row['base'][16],'8')
            self.assertEqual(row['colors'][16],'outside')
            self.assertEqual(row['cats'][1],{'НН'})
            self.assertEqual([x[0] for x in r['missing']],['002'])
            export(r,out)
            w=load_workbook(out);self.assertIn('НН',w.sheetnames);self.assertEqual(w['Табель']['C2'].value,'10');w.close()
            self.assertEqual(before,[hashlib.sha256(p.read_bytes()).digest() for p in (a,b)])
if __name__=='__main__':unittest.main()
