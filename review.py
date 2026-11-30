"""Three-way match for the included document layouts; no network or sending code."""
from decimal import Decimal
from pathlib import Path
from io import BytesIO
from email import policy
from email.parser import BytesParser
from email.message import EmailMessage
import json,re,sys
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill,Font,Alignment
from openpyxl.utils import get_column_letter
from pypdf import PdfReader

def text(blob):
 p=PdfReader(BytesIO(blob));
 if len(p.pages)!=1: raise ValueError('Expected one text PDF page. Manual review required.')
 return p.pages[0].extract_text()
def field(t,label):
 m=re.findall('^'+re.escape(label)+r': ([\w.-]+)$',t,re.M)
 if len(m)!=1:raise ValueError('Missing/ambiguous '+label)
 return m[0]
def entries(t):
 rows={}
 for line in t.splitlines():
  if '|' not in line or line.startswith('LINE'):continue
  n,k,u,q,x=line.split(' | ')
  if k in rows or not n.isdigit() or not q.isdigit():raise ValueError('Invalid or duplicate source line: '+line)
  rows[k]=(n,u,int(q),x)
 if not rows:raise ValueError('No readable item rows')
 return rows
def review(src,out):
 out.mkdir(parents=True,exist_ok=False)
 msg=BytesParser(policy=policy.default).parsebytes((src/'invoice.eml').read_bytes()); at=list(msg.iter_attachments());
 if len(at)!=1 or at[0].get_content_type()!='application/pdf':raise ValueError('Expected one invoice PDF attachment')
 it=text(at[0].get_payload(decode=True)); st=text((src/'delivery.pdf').read_bytes()); po=field(it,'PO'); invoice=field(it,'Invoice');slip=field(st,'Slip');
 if field(st,'PO')!=po or 'Receiving signature: /s/' not in st:raise ValueError('Check receipt PO/signature')
 bills,receipts=entries(it),entries(st); orders={}; w=load_workbook(src/'orders.xlsx',read_only=True,data_only=True)
 for i,(ref,k,name,u,q,cost) in enumerate(list(w['Orders'].values)[1:],2):
  if ref!=po:continue
  if k in orders:raise ValueError('Duplicate order item')
  orders[k]=(i,name,u,q,Decimal(str(cost)))
 w.close()
 if set(orders)!=set(bills) or set(orders)!=set(receipts):raise ValueError('Source line missing or extra; manual review required')
 total=sum(q*Decimal(price) for _,_,q,price in bills.values()); stated=re.search(r'^Total: USD ([\d.]+)$',it,re.M)
 if not stated or total!=Decimal(stated[1]):raise ValueError('Invoice total does not reconcile; manual review required')
 report=[]; questions=[]
 for k,(i,name,u,q,price) in orders.items():
  il,iu,billed,ip=bills[k];rl,ru,received,bo=receipts[k];back=int(bo)
  if iu!=u or ru!=u:raise ValueError('Unit mismatch for '+k+'; no quantity comparison made')
  flags=[]
  if not (q==received==billed):flags.append(f'{received} received on this slip; {billed} billed')
  if back:flags.append(f'{back} on backorder per signed slip')
  if Decimal(ip)!=price:flags.append('Unit price differs from PO')
  if flags:
   if received<billed and back==billed-received:
    questions.append(f'For {name.lower()} ({k}), we received {received} of the {billed} {u}s billed. The delivery slip lists {back} on backorder. When will the remaining {back} ship? Are they covered by this invoice or will they be billed separately?')
   else:questions.append(f'Could you clarify {k} on {invoice}? '+ '; '.join(flags)+'.')
  report.append([k,name,u,q,received,billed,'HOLD' if flags else 'MATCH','; '.join(flags) or 'Quantity and unit price match.',f'orders.xlsx / Orders row {i}',f'delivery.pdf / {slip} p1 line {rl}',f'invoice.eml / {at[0].get_filename()} p1 line {il}',float(price),float(Decimal(ip))])
 wb=Workbook();s=wb.active;s.title='Review';s.append(['SKU','Item','Unit','Ordered','Received','Billed','Quantity review','Finding','Order source','Receipt source','Invoice source','PO unit USD','Billed unit USD']);
 for row in report:s.append(row)
 for c in s[1]:c.fill=PatternFill('solid',fgColor='164C49');c.font=Font(bold=True,color='FFFFFF');c.alignment=Alignment(wrap_text=True,vertical='center')
 for cells in list(s.rows)[1:]:
  for c in cells:c.fill=PatternFill('solid',fgColor='FFEDC5' if cells[6].value=='HOLD' else 'E5F4EE');c.alignment=Alignment(vertical='center',wrap_text=True)
  s.row_dimensions[cells[0].row].height=44
 for i,width in enumerate([13,23,12,12,12,12,15,46,30,34,39,14,14],1):s.column_dimensions[get_column_letter(i)].width=width
 s.freeze_panes='D2';s.auto_filter.ref=s.dimensions;s.row_dimensions[1].height=30;wb.save(out/'invoice-review.xlsx')
 if questions:
  draft=EmailMessage();draft['X-Unsent']='1';draft['Subject']=f'Question about {invoice} / {po}';draft.set_content('Hello,\n\n'+'\n\n'.join(questions)+'\n\nThanks,\nReceiving');(out/'supplier-draft.eml').write_bytes(draft.as_bytes(policy=policy.SMTP))
 print(json.dumps({'invoice':invoice,'order':po,'total_usd':str(total),'lines':[{ 'sku':r[0],'ordered':r[3],'received':r[4],'billed':r[5],'status':r[6]} for r in report],'unsent_draft':bool(questions)},indent=2))
if __name__=='__main__':
 if len(sys.argv)!=3:sys.exit('Usage: python review.py INPUT_DIR NEW_OUTPUT_DIR')
 review(Path(sys.argv[1]),Path(sys.argv[2]))
