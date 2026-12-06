import io
import tempfile
from pathlib import Path
from collections import Counter
import streamlit as st
from openpyxl import Workbook
from reconcile import run, P, F

st.set_page_config(page_title='AgriSync', page_icon='🌱', layout='wide')

def sample(sheet, headers, rows):
    w=Workbook(); s=w.active; s.title=sheet; s.append(headers)
    for row in rows: s.append(row)
    b=io.BytesIO(); w.save(b); return b.getvalue()

def demo():
    return (sample('Products',P,[['Spinach / Palak','Spinach',30,35,20,250,'g','S1'],['Yellow Capsicum','Capsicum',60,70,10,250,'g','S2'],['Papaya','Papaya',50,60,10,1,'pc','S3'],['Rose Apple','Rose Apple',80,90,5,500,'g','S4']]),sample('Product Orders',F,[['Palak',5,'g',250,32,35],['Capsicum Yellow',2,'g',250,55,60],['Papaya',5,'kg',1,45,50],['Rose Apple',2,'g',250,40,45],['Mango',10,'kg',1,70,80]]))

st.title('AgriSync')
st.caption('Intelligent product reconciliation • Pricing and inventory automation')
mode=st.radio('Data source',['Try synthetic demo','Upload Excel files'],horizontal=True)
if mode=='Upload Excel files':
    a,b=st.columns(2)
    p=a.file_uploader('Product catalogue',type=['xls','xlsx']); f=b.file_uploader('Farmer extract',type=['xls','xlsx'])
    inputs=(p.getvalue(),f.getvalue()) if p and f else None
else:
    inputs=demo(); st.info('Synthetic sample data — no company records are published.')
    a,b=st.columns(2); a.download_button('Sample catalogue',inputs[0],'sample_catalogue.xlsx'); b.download_button('Sample delivery',inputs[1],'sample_delivery.xlsx')
st.warning('Stock rule: adds Delivered Qnty literally, not pack count. Review unit discrepancies before operational use. Do not reapply a delivery to an already updated catalogue.')
if st.button('Run reconciliation',type='primary',disabled=inputs is None):
    st.session_state.pop('result',None)
    try:
        with st.spinner('Matching and verifying catalogue…'), tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp); p=root/'catalogue.xlsx'; f=root/'farmer.xlsx'; p.write_bytes(inputs[0]); f.write_bytes(inputs[1]); out=root/'output'
            audit=run(p,f,out)
            st.session_state.result=(audit,(out/'Updated_Product.xlsx').read_bytes(),(out/'Exception_and_Audit_Report.xlsx').read_bytes())
    except Exception as exc:
        st.error(f'Processing failed: {exc}. Check sheet names, headers and workbook format.')
if 'result' in st.session_state:
    audit,updated,report=st.session_state.result
    st.subheader('Last completed run')
    counts=Counter(r[2] for r in audit)
    for col,key in zip(st.columns(4),['Matched','Unmatched','Review','Invalid']): col.metric(key,counts[key])
    labels=['Farmer row','Product','Status','Reason','Catalogue row','Product ID','Name score','Delivered quantity','Pack count','Incoming sale','Incoming MRP','Old sale','New sale','Old MRP','New MRP','Old stock','New stock','Candidate evidence']
    for tab,subset in zip(st.tabs(['All results','Updated products','Manual review','Unmatched']),[audit,[r for r in audit if r[2]=='Matched'],[r for r in audit if r[2] in ('Review','Invalid')],[r for r in audit if r[2]=='Unmatched']]):
        with tab: st.dataframe([dict(zip(labels,r)) for r in subset],use_container_width=True,hide_index=True)
    a,b=st.columns(2); a.download_button('Download updated catalogue',updated,'Updated_Product.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'); b.download_button('Download audit and exceptions',report,'Exception_and_Audit_Report.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
