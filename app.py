import io
import pandas as pd
import streamlit as st
from docx import Document
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from xml.sax.saxutils import escape

st.set_page_config(page_title='NC Closure Management', layout='wide')
st.title('NC Closure & TPI Management')
columns = ['NC ID','Location','Observation','NC Status','TPI Status','Corrective Action']
if 'data' not in st.session_state:
    st.session_state.data = pd.DataFrame([['DEMO-001','Demo Site','Missing inspection record','Open','Pending','Collect inspection record']], columns=columns)
f = st.file_uploader('Import Excel or CSV (matching column names)', type=['xlsx','csv'])
if f and st.button('Load file'):
    try:
        df = pd.read_excel(f) if f.name.endswith('.xlsx') else pd.read_csv(f)
        if not set(columns).issubset(df.columns):
            st.error('Missing columns: '+', '.join(set(columns)-set(df.columns)))
        else:
            st.session_state.data = df[columns].fillna('').astype(str)
    except Exception as e:
        st.error(str(e))
df = st.data_editor(st.session_state.data, num_rows='dynamic', use_container_width=True, column_config={'NC Status':st.column_config.SelectboxColumn(options=['Open','In Progress','Closed']), 'TPI Status':st.column_config.SelectboxColumn(options=['Pending','Accepted','Rejected'])})
a,b,c=st.columns(3)
a.metric('Total NC',len(df)); b.metric('Closed',int((df['NC Status']=='Closed').sum())); c.metric('TPI accepted',int((df['TPI Status']=='Accepted').sum()))
st.bar_chart(df['NC Status'].value_counts())
buf=io.BytesIO(); df.to_excel(buf,index=False); st.download_button('Export Excel',buf.getvalue(),'nc-register.xlsx')
if len(df):
    i=st.selectbox('Select report row',range(len(df)),format_func=lambda i: str(df.iloc[i]['NC ID']))
    record=df.iloc[i]
    doc=Document(); doc.add_heading('NC Closure Report',0)
    styles=getSampleStyleSheet(); story=[Paragraph('NC Closure Report',styles['Title'])]
    for key,value in record.items():
        line=f'{key}: {value}'; doc.add_paragraph(line); story.extend([Paragraph(escape(line),styles['BodyText']),Spacer(1,8)])
    note='Draft report — verify evidence and obtain authorized approval before closure.'
    doc.add_paragraph(note); story.append(Paragraph(note,styles['BodyText']))
    out=io.BytesIO(); doc.save(out); st.download_button('Download Word report',out.getvalue(),'closure-report.docx')
    out=io.BytesIO(); SimpleDocTemplate(out).build(story); st.download_button('Download PDF report',out.getvalue(),'closure-report.pdf')
st.caption('Session-only editing. Export your register before leaving. Use authorized data only.')
