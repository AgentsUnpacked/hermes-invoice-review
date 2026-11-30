"""Independent artifact/readback check; uses pdfplumber, not the workflow's PDF reader."""
from pathlib import Path
from io import BytesIO
from email import policy
from email.parser import BytesParser
from tempfile import TemporaryDirectory
import re,shutil,subprocess,sys
from decimal import Decimal
from openpyxl import load_workbook
import pdfplumber
p=Path(__file__).resolve().parent;src=p/'inputs';dest=p/'results'
parse=lambda f:BytesParser(policy=policy.default).parsebytes(f.read_bytes())
att=next(parse(src/'invoice.eml').iter_attachments()); assert att.get_filename()=='INV-208.pdf'
def lines(blob):
 with pdfplumber.open(BytesIO(blob)) as pdf:
  assert len(pdf.pages)==1;return pdf.pages[0].extract_text().splitlines()
sl=lines((src/'delivery.pdf').read_bytes()); inv=lines(att.get_payload(decode=True));assert any('signature: /s/' in l for l in sl)
orders=load_workbook(src/'orders.xlsx',read_only=True).active; review=load_workbook(dest/'invoice-review.xlsx',read_only=True).active;rows=list(review.values)[1:];assert len(rows)==2
for sku,name,u,q,r,b,status,note,oref,sref,iref,pc,ic in rows:
 ix=int(oref.split('row ')[1]);ref,k,n,unit,quantity,price=[x.value for x in orders[ix]];assert (ref,k,n,unit,quantity,price)==('PO-314',sku,name,u,q,pc)
 sr=sref.split('line ')[1];ir=iref.split('line ')[1];assert 'DS-77 p1' in sref and att.get_filename()+' p1' in iref
 assert any(l.startswith(f'{sr} | {sku} | {u} | {r} | ') for l in sl);assert any(l==f'{ir} | {sku} | {u} | {b} | {ic:.2f}' for l in inv)
 assert (status=='MATCH')==(q==r==b and pc==ic)
 assert any('PO: '+ref in l for l in sl) and any('PO: '+ref in l for l in inv)
 if status=='HOLD':assert sl.count(f'{sr} | {sku} | {u} | {r} | 2')==1
m=parse(dest/'supplier-draft.eml');assert not m['To'] and m['X-Unsent']=='1' and '2 on backorder' in m.get_content();print('Reopened all sources, reviewed both lines; verified six source references, units, prices, statuses and recipient-free unsent draft.')
with TemporaryDirectory() as t:
 base=Path(t);shutil.copytree(src,base/'input');wp=base/'input'/'orders.xlsx';w=load_workbook(wp);w.active['D3']='pallet';w.save(wp);r=subprocess.run([sys.executable,str(p/'review.py'),str(base/'input'),str(base/'out')],capture_output=True,text=True);assert r.returncode!=0 and 'Unit mismatch' in r.stderr and not list((base/'out').iterdir());print('Changed carton to pallet: workflow refused comparison and wrote no review or draft.')
 w.active['D3']='carton';w.active['E4']=5;w.save(wp);r=subprocess.run([sys.executable,str(p/'review.py'),str(base/'input'),str(base/'out2')],capture_output=True);assert r.returncode==0;data=list(load_workbook(base/'out2'/'invoice-review.xlsx',read_only=True).active.values);assert data[2][3:7]==(5,4,4,'HOLD');print('Changed order quantity on tape: previously matched line switched to HOLD.')
