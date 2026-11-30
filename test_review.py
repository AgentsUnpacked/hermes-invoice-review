from pathlib import Path
from email import policy
from email.parser import BytesParser
import unittest, subprocess, sys, tempfile
from openpyxl import load_workbook
ROOT=Path(__file__).resolve().parent
class DemoTest(unittest.TestCase):
 def test_purchase_order_matched_against_both_sources(self):
  with tempfile.TemporaryDirectory() as tmp:
   out=Path(tmp)/'result'
   p=subprocess.run([sys.executable,str(ROOT/'review.py'),str(ROOT/'inputs'),str(out)],capture_output=True,text=True)
   self.assertEqual(p.returncode,0,p.stderr)
   w=load_workbook(out/'invoice-review.xlsx',read_only=True); rows=list(w['Review'].values); w.close()
   self.assertEqual([(r[0],r[3:6],r[6]) for r in rows[1:]],[('BAG-K',(10,8,10),'HOLD'),('TAPE-C',(4,4,4),'MATCH')]); self.assertIn('backorder',rows[1][7].lower())
   msg=BytesParser(policy=policy.default).parsebytes((out/'supplier-draft.eml').read_bytes()); self.assertIsNone(msg['To']); self.assertEqual(msg['X-Unsent'],'1'); self.assertIn('8 of the 10',msg.get_content()); self.assertIn('billed separately',msg.get_content()); self.assertNotIn('overcharg',msg.get_content().lower())
if __name__=='__main__': unittest.main(verbosity=2)
