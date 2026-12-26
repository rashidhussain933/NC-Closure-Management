import io
import streamlit as st
from docx import Document
from docx.shared import Inches
from pypdf import PdfReader
import tracker

def report(meta, points):
    d=Document(); d.add_heading('NC Compliance Report — Draft',0)
    for k,v in meta.items(): d.add_paragraph(f'{k}: {v}')
    d.add_paragraph('Subject: Submission of non-conformity compliance for review')
    d.add_paragraph('The following observations and reported corrective actions are submitted for verification and further action. Re-inspection status must be confirmed by the authorized inspector.')
    t=d.add_table(rows=1,cols=6); t.style='Table Grid'
    for c,v in zip(t.rows[0].cells,['Sr No','Non-conformities Reported','Category','Location','Status after Re-inspection','Photographs Remarks']): c.text=v
    for i,p in enumerate(points,1):
        for c,v in zip(t.add_row().cells,[str(i),p['observation'],p['category'],meta['Location'],p['status'],f'Snap-{i} / Snap-{i}A']): c.text=v
        d.add_paragraph(f'Point {i} — Reported corrective action: {p["action"]}')
    d.add_heading('SNAPSHOTS OF COMPLIANCE',1)
    for i,p in enumerate(points,1):
        t=d.add_table(rows=2,cols=2); t.style='Table Grid'
        for j,label in enumerate(['Before','After']):
            t.cell(0,j).text=label
            f=p[label]
            if f: t.cell(1,j).paragraphs[0].add_run().add_picture(io.BytesIO(f),width=Inches(2.5))
            else: t.cell(1,j).text='Not supplied'
        d.add_paragraph(f'Snap-{i} / Snap-{i}A')
    d.add_paragraph('Prepared by: __________________    Verified by: __________________')
    out=io.BytesIO(); d.save(out); return out.getvalue()

def generator():
    st.header('Compliance report generator'); st.caption('Draft only. No automatic certification or fabricated evidence.')
    meta={k:st.text_input(k) for k in ['Recipient','TPI NC Letter No.','NC Date','TKC Compliance Letter No.','Compliance Date','Location','Contractor','Bill Number']}
    n=st.number_input('Number of NC points',1,30,1); points=[]
    for i in range(n):
        with st.expander(f'NC point {i+1}',expanded=True):
            p={'observation':st.text_area('Observation',key=f'o{i}'),'category':st.selectbox('Category',['Not specified','Critical','Major','Minor'],key=f'c{i}'),'status':st.selectbox('Re-inspection status',['Not verified','Complied','Not complied','Partially complied'],key=f's{i}'),'action':st.text_area('Actual corrective action',key=f'a{i}')}
            for label in ['Before','After']:
                f=st.file_uploader(label,type=['png','jpg','jpeg'],key=f'{label}{i}'); p[label]=f.getvalue() if f else None
            points.append(p)
    if st.button('Generate Word draft'):
        if not meta['TPI NC Letter No.'] or any(not p['observation'].strip() for p in points): st.error('Enter NC letter number and all observations.'); return
        try: st.session_state['report_bytes']=report(meta,points)
        except Exception as e: st.error(f'Report generation failed: {e}')
    if 'report_bytes' in st.session_state: st.download_button('Download last generated Word draft',st.session_state['report_bytes'],'NC_Compliance_Draft.docx')

def reader():
    st.header('NC letter reader'); f=st.file_uploader('PDF or Word letter',type=['pdf','docx'])
    if f:
        try:
            if f.name.lower().endswith('.pdf'): text='\n'.join(p.extract_text() or '' for p in PdfReader(f).pages)
            else:
                d=Document(f); text='\n'.join([p.text for p in d.paragraphs]+[' | '.join(c.text for c in r.cells) for t in d.tables for r in t.rows])
            st.text_area('Extracted text — review before copying',text,height=400)
            if not text.strip(): st.warning('No text found; scanned PDF OCR is not supported.')
        except Exception as e: st.error(str(e))

if __name__=='__main__':
    st.sidebar.title('NC & TPI Management v3')
    st.sidebar.warning('Public demo: use anonymized data only. No authentication or permanent storage.')
    page=st.sidebar.radio('Module',['Excel tracker','Word report generator','NC letter reader'])
    if page=='Excel tracker': tracker.main()
    elif page=='Word report generator': generator()
    else: reader()
