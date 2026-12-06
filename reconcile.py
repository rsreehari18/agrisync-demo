"""Conservative catalogue reconciliation; run with Python 3.10+."""
import argparse, re, unicodedata, math, json, csv, hashlib
from pathlib import Path
from collections import Counter
from portable_backend import Blob, SpreadsheetFile, Workbook
from rapidfuzz import fuzz

def norm(s):
    s=unicodedata.normalize('NFKC',str(s or '')).casefold()
    s=re.sub(r'\b\d+(?:\.\d+)?\s*(?:pc|pcs|pieces|kg|gm|g)\b',' ',s)
    s=re.sub(r'\b(?:natural|for curry)\b',' ',s)
    return ' '.join(re.findall(r'[^\W_]+',s))

def names(s):
    return {norm(s),*(norm(x) for x in str(s or '').split('/'))}-{''}

def score(a,b):
    return max((fuzz.token_sort_ratio(x,y) for x in names(a) for y in names(b)),default=0)

def number(v):
    if isinstance(v,bool) or v is None or str(v).strip()=='': raise ValueError('missing or invalid number')
    n=float(str(v).replace(',','').strip())
    if not math.isfinite(n) or n<0: raise ValueError('negative or nonfinite number')
    return n

def pack(q,u):
    u=str(u).strip().lower(); q=number(q)
    if u in ('kg','kilogram'): return ('mass',q*1000)
    if u in ('g','gm','gram'): return ('mass',q)
    if u in ('pc','pcs','piece','pieces'): return ('piece',q)
    return (u,q)

def load(path,sheet,required):
    w=SpreadsheetFile.import_xlsx(Blob.load(str(path)))
    s=w.worksheets.get_item(sheet)
    meta=[json.loads(x) for x in w.inspect({'kind':'sheet','include':'id,name'}).ndjson.splitlines()]
    address=next(x['address'] for x in meta if x['name']==sheet)
    rows=s.get_range(address).values
    headers=[str(x).strip().casefold() for x in rows[0]]
    if any(headers.count(x)!=1 for x in required): raise ValueError(f'Missing or duplicate required headers in {sheet}')
    return w,s,rows,[dict(zip(headers,r)) for r in rows[1:]],headers

P=['parent_product_name','child_product_name','price','mrp_price','stock','quantity','unit','product_id']
F=['product name','delivered qnty','unit','pack size','sale price','mrp']

def match(f,products):
    name=f['product name']; ranked=sorted([(score(name,p['parent_product_name']),i,p) for i,p in enumerate(products)],key=lambda x:-x[0])
    if not norm(name): return 'Invalid',None,ranked[:3],'Missing product name'
    strong=[x for x in ranked if x[0]>=90]
    if not strong: return ('Review' if ranked and ranked[0][0]>=78 else 'Unmatched'),None,ranked[:3],'No confident identity'
    try: target=pack(f['pack size'],f['unit'])
    except ValueError: return 'Review',None,strong[:5],'Invalid pack size'
    compatible=[]
    for x in strong:
        try:
            if pack(x[2]['quantity'],x[2]['unit'])==target: compatible.append(x)
        except ValueError: pass
    if not compatible: return 'Review',None,strong[:5],'No compatible catalogue pack/unit'
    best=compatible[0]
    if len(compatible)>1 and best[0]-compatible[1][0]<8: return 'Review',None,compatible[:5],'Multiple plausible catalogue variants'
    if best[0]<96 and any(x[0]>best[0]+3 for x in strong): return 'Review',None,strong[:5],'Stronger name has incompatible pack'
    return 'Matched',best,strong[:5],'Name and normalized pack agree'

def run(product,farmer,out):
    out=Path(out); out.mkdir(parents=True,exist_ok=True)
    if any(Path(x).resolve()==(out/'Updated_Product.xlsx').resolve() for x in (product,farmer)): raise ValueError('Output must not overwrite input')
    w,s,original,products,headers=load(product,'Products',P)
    _,_,_,farmers,_=load(farmer,'Product Orders',F)
    decisions=[match(f,products) for f in farmers]
    counts=Counter(d[1][1] for d in decisions if d[1])
    audit=[]; changes={}
    for row,(f,d) in enumerate(zip(farmers,decisions),2):
        status,best,candidates,reason=d
        rec=[row,f['product name'],status,reason,None,None,None,f['delivered qnty'],f.get('count of pack'),f['sale price'],f['mrp'],None,None,None,None,None,None,'; '.join(f'row {i+2}: {p["parent_product_name"]} ({p["quantity"]} {p["unit"]}; {sc:.1f})' for sc,i,p in candidates)]
        if best:
            sc,i,p=best; rec[4:7]=[i+2,p['product_id'],round(sc,2)]
            if counts[i]>1: rec[2:4]=['Review','Multiple delivery rows target same SKU; confirm duplicates']
            else:
                try:
                    sale,mrp,qty,stock=map(number,[f['sale price'],f['mrp'],f['delivered qnty'],p['stock']])
                    if sale>mrp: raise ValueError('Sale price exceeds MRP')
                    if str(p.get('status','Enabled')).casefold()!='enabled': raise ValueError('Catalogue product not enabled')
                    new=[sale,mrp,stock+qty]; old=[p['price'],p['mrp_price'],p['stock']]
                    rec[11:17]=[old[0],new[0],old[1],new[1],old[2],new[2]]
                    for key,v in zip(('price','mrp_price','stock'),new): changes[(i+1,headers.index(key))]=v
                    if f.get('count of pack')!=f['delivered qnty']: rec[3]+='; literal delivered quantity used, not pack count'
                except (ValueError,TypeError) as e: rec[2:4]=['Invalid',str(e)]
        audit.append(rec)
    for (r,c),v in changes.items(): s.get_cell(r,c).values=[[v]]
    expected=[r.copy() for r in original]
    for (r,c),v in changes.items(): expected[r][c]=v
    dest=out/'Updated_Product.xlsx'; SpreadsheetFile.export_xlsx(w).save(str(dest))
    _,_,actual,_,_=load(dest,'Products',P)
    if actual!=expected: raise RuntimeError('Verification failed: output differs from expected catalogue')
    report=Workbook.create(); cols=['Farmer row','Farmer product','Status','Reason','Catalogue row','Product ID','Name score','Delivered qty','Pack count','Incoming sale','Incoming MRP','Old sale','New sale','Old MRP','New MRP','Old stock','New stock','Candidate evidence']
    for name,rows in [('Audit',audit),('Unmatched',[r for r in audit if r[2]=='Unmatched']),('Manual review',[r for r in audit if r[2] in ('Review','Invalid')])]:
        sh=report.worksheets.add(name); sh.get_range_by_indexes(0,0,len(rows)+1,len(cols)).values=[cols]+rows
        sh.get_range('A1:R1').format={'fill':'#174A45','font':{'bold':True,'color':'#FFFFFF'},'row_height':25}; sh.get_range('A:R').format.column_width=16
        for col,width in [('B',28),('D',65),('R',85)]: sh.get_range(f'{col}:{col}').format.column_width=width
        sh.freeze_panes.freeze_rows(1)
    summary=report.worksheets.add('Summary'); stats=Counter(r[2] for r in audit)
    data=[['Metric','Value'],['Catalogue rows',len(products)],['Farmer rows',len(farmers)],*[[k,stats[k]] for k in ['Matched','Unmatched','Review','Invalid']],['Verified catalogue cells',sum(map(len,actual))],['Stock rule','Add Delivered Qnty literally']]
    summary.get_range_by_indexes(0,0,len(data),2).values=data; summary.get_range('A1:B1').format={'fill':'#174A45','font':{'bold':True,'color':'#FFFFFF'}}; summary.get_range('A:B').format.column_width=35
    SpreadsheetFile.export_xlsx(report).save(str(out/'Exception_and_Audit_Report.xlsx'))
    print(dict(stats)); print([(r[1],r[2],r[3],r[4]) for r in audit])
    return audit

if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__); ap.add_argument('product'); ap.add_argument('farmer'); ap.add_argument('--out',default='output'); a=ap.parse_args(); run(a.product,a.farmer,a.out)
