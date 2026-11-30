"""Generate only the fictional source records. No external accounts or network."""
from pathlib import Path
from io import BytesIO
from email.message import EmailMessage
from email import policy
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill
from reportlab.pdfgen.canvas import Canvas
from reportlab.lib.colors import HexColor
from openpyxl.utils import get_column_letter
D=Path(__file__).resolve().parent/'inputs'; D.mkdir(exist_ok=True)
w=Workbook(); s=w.active;s.title='Orders'
for row in [('PO','SKU','Item','Unit','Quantity','USD per unit'),('PO-310','BAG-K','Kraft paper bags','carton',6,24),('PO-314','BAG-K','Kraft paper bags','carton',10,24),('PO-314','TAPE-C','Packing tape','case',4,18)]:s.append(row)
for c in s[1]:c.font=Font(bold=True,color='FFFFFF');c.fill=PatternFill('solid',fgColor='194F47')
for i,k in enumerate((16,14,26,14,14,18),1):s.column_dimensions[get_column_letter(i)].width=k
s.freeze_panes='C2';w.save(D/'orders.xlsx')
def pdf(title, ref, subtitle, header, lines, notes):
 buf=BytesIO();c=Canvas(buf,pagesize=(612,792));c.setTitle(title);c.setAuthor('Juniper Supply | fictional fixture');c.setFillColor(HexColor('#194f47'));c.rect(0,688,612,104,fill=1,stroke=0);c.setFillColorRGB(1,1,1);c.setFont('Helvetica',11);c.drawString(42,757,'JUNIPER SUPPLY     /     TRAINING RECORD');c.setFont('Helvetica-Bold',27);c.drawString(42,711,title);c.setFillColorRGB(.12,.16,.17);c.setFont('Helvetica-Bold',14);c.drawString(42,637,ref);c.setFont('Helvetica',12);c.drawString(42,608,subtitle);c.setFont('Courier-Bold',10);c.drawString(42,546,header);c.setFont('Courier',12)
 for i,line in enumerate(lines):c.drawString(42,511-i*35,line)
 c.line(42,432,570,432);c.setFont('Helvetica',12)
 for i,line in enumerate(notes):c.drawString(42,398-i*25,line)
 c.setFont('Helvetica',10);c.drawString(42,55,'Fictional demonstration. No real transaction.');c.drawRightString(570,55,'1 / 1');c.save();return buf.getvalue()
slip=pdf('Delivery slip','Slip: DS-77','PO: PO-314','LINE | SKU | UNIT | RECEIVED | BACKORDER',['1 | TAPE-C | case | 4 | 0','2 | BAG-K | carton | 8 | 2'],['Receiving signature: /s/ A. Reed (fictional)','Backorder quantities have not shipped on this slip.']);(D/'delivery.pdf').write_bytes(slip)
inv=pdf('Supplier invoice','Invoice: INV-208','PO: PO-314','LINE | SKU | UNIT | BILLED | USD PER UNIT',['1 | BAG-K | carton | 10 | 24.00','2 | TAPE-C | case | 4 | 18.00'],['Subtotal: USD 312.00','Freight and tax: USD 0.00','Total: USD 312.00']);m=EmailMessage();m['From']='Supplier Billing <billing@example.invalid>';m['To']='Receiving <receiving@example.invalid>';m['Subject']='Invoice INV-208 for PO-314';m.set_content('Attached is invoice INV-208 for PO-314. Fictional training email.');m.add_attachment(inv,maintype='application',subtype='pdf',filename='INV-208.pdf');(D/'invoice.eml').write_bytes(m.as_bytes(policy=policy.SMTP));print('Created order workbook, signed delivery PDF and local invoice email with PDF attachment.')
