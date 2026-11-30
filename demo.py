"""Local demo, fixed fictional files only. No account or network integration."""
from pathlib import Path
from http.server import BaseHTTPRequestHandler,HTTPServer
from tempfile import TemporaryDirectory
from html import escape as e
from urllib.parse import parse_qs
from email.parser import BytesParser
from email import policy
from openpyxl import load_workbook
import secrets,sys
from review import review,text
ROOT=Path(__file__).resolve().parent; SRC=ROOT/'inputs'; token=secrets.token_urlsafe(24)
style='''*{box-sizing:border-box}body{margin:0;color:#172f2a;background:#f6f4ed;font:24px/1.4 Arial,sans-serif}main{margin:auto;padding:46px 48px;max-width:950px}header,footer,.k,th,button,a{font-size:18px;font-weight:bold}header{display:flex;justify-content:space-between;align-items:center;border-bottom:2px solid #194e43;padding-bottom:18px}.badge{color:#78441b}.k{color:#4b6a5d;letter-spacing:1.4px;margin:32px 0 10px}h1{font: bold 54px/1.07 Georgia,serif;letter-spacing:-2px;margin:8px 0 15px}p{margin:10px 0 20px}.box{background:#fff;border:1px solid #cdd6cb;border-radius:12px;padding:18px 23px;margin:12px 0}.label{font-size:18px;font-weight:bold;color:#557162}.big{font-size:30px;margin:5px 0}.data{margin:7px 0;font:21px/1.45 monospace}.line{border-bottom:1px solid #d2d7cf;margin:13px 0}.hint{font-size:20px;color:#4f655e}button,a{display:inline-block;cursor:pointer;text-decoration:none;border:none;border-radius:7px;background:#145948;color:#fff;padding:12px 18px;margin:9px 8px 0 0}table{border-collapse:collapse;width:100%;background:#fff;margin:20px 0}td,th{text-align:left;padding:15px 10px;border-bottom:1px solid #c9d2c8}th{font-size:17px;color:#4c6458}td{font-size:21px}tr.hold td{background:#ffe8b8}footer{margin-top:22px;color:#5b6d63;font-weight:normal}.draft{white-space:pre-line;font-size:24px}'''
def page(num,title,sub,body):return f'<!doctype html><meta charset=utf-8><meta name=viewport content="width=device-width,initial-scale=1"><style>{style}</style><main><header><b>HERMES UNPACKED</b><span class=badge>{"SAMPLE INVOICE" if num==1 else "INV-208"}</span></header><div class=k>INVOICE DESK &nbsp; / &nbsp; {num} OF 4</div><h1>{title}</h1><p>{sub}</p>{body}</main>'
def box(k,t):return '<div class=box><div class=label>'+k+'</div>'+t+'</div>'
def button(action,label):return f'<a href="{action}">{label} →</a>'
def message(path):return BytesParser(policy=policy.default).parsebytes(path.read_bytes())
def records():
 msg=message(SRC/'invoice.eml');att=next(msg.iter_attachments()); inv=text(att.get_payload(decode=True));slip=text((SRC/'delivery.pdf').read_bytes());wb=load_workbook(SRC/'orders.xlsx',read_only=True); rec=list(wb.active.values);wb.close();po=[(i,r) for i,r in enumerate(rec,1) if r[0]=='PO-314' and r[1]=='BAG-K'][0]; il=next(l for l in inv.splitlines() if '| BAG-K |' in l);rl=next(l for l in slip.splitlines() if '| BAG-K |' in l)
 return box('01 · ORDER WORKBOOK  /  Orders, row '+str(po[0]),f'<div class=big>{po[1][4]} cartons ordered</div><div class=hint>{e(po[1][0])} · {e(po[1][2])} · {e(po[1][1])}</div>')+box('02 · SIGNED DELIVERY PDF  /  page 1','<div class=hint>Line · SKU · Unit · Received · Backorder</div><div class=data>'+e(rl)+'</div>')+box('03 · PDF ATTACHED TO THE INVOICE EMAIL  /  page 1','<div class=hint>Line · SKU · Unit · Billed · Unit price (USD)</div><div class=data>'+e(il)+'</div>')
class Handler(BaseHTTPRequestHandler):
 def log_message(self,*a):pass
 def respond(self,s,code=200):
  b=s.encode();self.send_response(code);self.send_header('Content-Type','text/html; charset=utf-8');self.send_header('Cache-Control','no-store');self.send_header('Content-Length',str(len(b)));self.end_headers();self.wfile.write(b)
 def do_GET(self):
  if self.path=='/':
   m=message(SRC/'invoice.eml');a=next(m.iter_attachments());return self.respond(page(1,'Should we approve this invoice?','The invoice is in an email. The order is in a spreadsheet. The proof of delivery is a signed PDF.',box('SAVED EMAIL  /  invoice.eml','<div class=big>'+e(str(m['Subject']))+'</div><div class=hint>Attachment: '+e(a.get_filename())+'</div>')+box('TASK','Compare what we ordered, received and were billed. Flag the exception and draft a question for the supplier.')+button('/sources','Inspect the three records')))
  if self.path=='/sources':return self.respond(page(2,'Follow one item across three files.','Kraft paper bags · SKU BAG-K',records()+f'<form method=post action=/run><input type=hidden name=token value="{token}"><button>Run the full match →</button></form>'))
  if self.path=='/result' and self.server.output:
   w=load_workbook(self.server.output/'invoice-review.xlsx',read_only=True);rows=list(w.active.values)[1:];w.close();tab='<table><tr><th>Item</th><th>Ordered</th><th>Received</th><th>Billed</th><th>Review</th></tr>'+''.join('<tr class="'+r[6].lower()+'">'+''.join('<td>'+e(str(v))+'</td>' for v in (r[1],*r[3:7]))+'</tr>' for r in rows)+'</table>';r=next(x for x in rows if x[6]=='HOLD');return self.respond(page(3,'Hold the paper-bag line.','Read back from the generated review workbook.',tab+box('FLAGGED ROW  /  '+e(r[0]),e(r[7])+'.')+box('EVIDENCE IN THE WORKBOOK','<div class=hint>'+'<br>'.join(e(x) for x in r[8:11])+'</div>')+button('/draft','Open the unsent draft')))
  if self.path=='/draft' and self.server.output:
   m=message(self.server.output/'supplier-draft.eml');return self.respond(page(4,'Ask before paying.','The delivery slip calls it a backorder. That is not proof of an overcharge.',box('UNSENT EMAIL  /  NO RECIPIENT SET','<div class=big>'+e(str(m['Subject']))+'</div><div class=line></div><div class=draft>'+e(m.get_content())+'</div>')+'<div class=hint>Owner decides whether to send the question or approve payment.</div>'))
  self.respond('Not found',404)
 def do_POST(self):
  if self.path!='/run' or int(self.headers.get('Content-Length',0))>256:return self.respond('Invalid request',400)
  if parse_qs(self.rfile.read(int(self.headers.get('Content-Length',0))).decode()).get('token')!=[token]:return self.respond('Forbidden',403)
  if not self.server.output:
   dest=Path(self.server.tmp)/'actual-run';review(SRC,dest);self.server.output=dest
  self.send_response(303);self.send_header('Location','/result');self.end_headers()
if __name__=='__main__':
 with TemporaryDirectory() as t, HTTPServer(('127.0.0.1',int(sys.argv[1]) if len(sys.argv)>1 else 0),Handler) as srv:
  srv.tmp=t;srv.output=None;print(f'http://127.0.0.1:{srv.server_port}',flush=True);srv.serve_forever()
