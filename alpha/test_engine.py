import unittest,tempfile,hashlib
from pathlib import Path
from openpyxl import Workbook,load_workbook
from engine import detect,compare,norm
class TestEngine(unittest.TestCase):
    def test_compare(self):
        with tempfile.TemporaryDirectory() as tmp:
            a,b,out=[Path(tmp)/x for x in ('base.xlsx','fact.xlsx','report.xlsx')]
            def write(p,offset,mark):
                w=Workbook(); s=w.active; s.append(['']*offset+['Таб. №','ФИО']+list(range(1,31))); s.append(['']*offset+['001','Тестов Т.Т.',mark]+['7,2']*29); w.save(p)
            write(a,0,'НН'); write(b,2,10); before=[hashlib.sha256(p.read_bytes()).digest() for p in (a,b)]
            def spec(p):
                w=load_workbook(p,read_only=True); m=detect(w.active); w.close(); self.assertIsNotNone(m); return (p,'Sheet',m,1,30)
            self.assertEqual(compare(spec(a),[spec(b)],2026,11,[],out),(1,0,0))
            w=load_workbook(out); self.assertIn('НН',w.sheetnames); self.assertEqual(w['НН'].max_row,2); w.close()
            self.assertEqual(before,[hashlib.sha256(p.read_bytes()).digest() for p in (a,b)])
    def test_norm(self):self.assertEqual(norm('7,2'),norm(7.2))
if __name__=='__main__':unittest.main()
