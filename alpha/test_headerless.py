import unittest
from openpyxl import Workbook
from engine import detect
class HeaderlessTests(unittest.TestCase):
    def test_full_id(self):
        w=Workbook();s=w.active
        s.append(['НА ЗП']+[None]*18+list(range(1,31)))
        for i in range(10):
            s.append([10000+i,None,None,'00С2-'+str(10000+i),'Тестов Иван Иванович','Монтажник']+[None]*13+[10]*30)
        m=detect(s,{'00С2-'+str(10000+i) for i in range(10)})
        self.assertIsNotNone(m)
        self.assertEqual(m[:3],(1,3,4))
        self.assertEqual(m[3][1],19)
if __name__=='__main__':unittest.main()
