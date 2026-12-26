import io,re
import pandas as pd
import streamlit as st
from openpyxl import load_workbook
st.set_page_config(page_title='NC Closure Management',layout='wide')
ALIASES={'NC ID':['letter no','nc id','nc number'],'Location':['gp rv name','location','scheme name'],'Block':['block'],'Observation':['description','observation','details'],'NC Status':['status','nc status'],'NC Points':['no of nc point','nc points'],'Closed Points':['no of nc point closed','closed points'],'TPI Closure':['tpi closer no','tpi closure no'],'TPI Status':['tpi status'],'Corrective Action':['corrective action'],'Category':['category']}
def norm(x): return re.sub(r'[^a-z0-9]+',' ',str(x).lower()).strip()
def detect(rows):
    names={a for v in ALIASES.values() for a in v}
    return max(range(len(rows)),key=lambda i:sum(norm(x) in names for x in rows[i]))
def mapping(cols): return {k:next((c for c in cols if norm(c) in v),None) for k,v in ALIASES.items()}
def read_data(raw,sheet,header,is_excel):
    return (pd.read_excel(io.BytesIO(raw),sheet_name=sheet,header=header) if is_excel else pd.read_csv(io.BytesIO(raw),header=header)).dropna(how='all')
def export_original(raw,sheet,header,changes):
    wb=load_workbook(io.BytesIO(raw)); ws=wb[sheet]
    for row,col,value in changes:
        cell=ws.cell(row=row+header+2,column=col+1)
        if cell.data_type=='f': continue
        cell.value=None if pd.isna(value) else value
    out=io.BytesIO(); wb.save(out); return out.getvalue()
def main():
    st.title('NC Closure & TPI Management v2.0')
    st.caption('Use authorized or anonymized data only. Files are processed on the app server.')
    f=st.file_uploader('Import Excel or CSV',type=['xlsx','csv'])
    if not f: st.info('Upload a workbook to begin.'); return
    raw=f.getvalue(); excel=f.name.lower().endswith('.xlsx')
    try:
        if excel:
            book=pd.ExcelFile(io.BytesIO(raw)); sheets=book.sheet_names
            default=next((i for i,s in enumerate(sheets) if 'ncr vs compliances' in s.lower()),0)
            sheet=st.selectbox('Excel sheet',sheets,index=default)
            preview=pd.read_excel(book,sheet_name=sheet,header=None,nrows=20)
        else:
            sheet='CSV'; preview=pd.read_csv(io.BytesIO(raw),header=None,nrows=20)
        if preview.empty: st.warning('Empty sheet'); return
        header=int(st.number_input('Header row (Excel numbering)',1,len(preview),detect(preview.values.tolist())+1,key='header_'+sheet))-1
        df=read_data(raw,sheet,header,excel)
    except Exception as e: st.error(str(e)); return
    cols=list(df.columns); auto=mapping(cols); selected={}
    with st.expander('Column mapping',expanded=False):
        for k in ALIASES:
            selected[k]=st.selectbox(k,[None]+cols,index=cols.index(auto[k])+1 if auto[k] in cols else 0,key=sheet+str(header)+k)
    idcol=selected['NC ID']
    if idcol is None: st.warning('Select an NC ID column in Column mapping.'); st.dataframe(df); return
    data=df[df[idcol].notna() & df[idcol].astype(str).str.strip().ne('') & ~df[idcol].astype(str).str.strip().str.lower().isin(['total','grand total'])].copy()
    for k in ['Block','Location','NC Status','Category']:
        c=selected[k]
        if c is not None:
            choices=sorted(data[c].dropna().astype(str).unique()); chosen=st.multiselect(k,choices,key='filter'+sheet+k)
            if chosen: data=data[data[c].astype(str).isin(chosen)]
    def num(k):
        c=selected[k]; return pd.to_numeric(data[c],errors='coerce').sum(min_count=1) if c is not None else None
    status=selected['NC Status']; s=data[status].astype(str).str.strip().str.lower() if status is not None else pd.Series([],dtype=str)
    raised,closed=num('NC Points'),num('Closed Points')
    def fmt(x): return 'N/A' if x is None or pd.isna(x) else f'{x:g}'
    a,b,c,d=st.columns(4); a.metric('NC records',len(data)); b.metric('Raised points',fmt(raised)); c.metric('Closed points',fmt(closed)); d.metric('Open records',int(s.eq('open').sum()) if status is not None else 'N/A')
    if status is not None: st.bar_chart(s.value_counts()); st.caption('Status uses saved Excel values; formulas are not recalculated by this app.')
    if selected['Block'] is not None: st.dataframe(data.groupby(selected['Block'],dropna=False).size().rename('Records'))
    if selected['TPI Closure'] is not None: st.metric('Records with TPI closure reference',int(data[selected['TPI Closure']].fillna('').astype(str).str.strip().ne('').sum()))
    editable=[selected[k] for k in ['NC Status','Corrective Action','TPI Status','TPI Closure'] if selected[k] is not None]
    if excel:
        wb=load_workbook(io.BytesIO(raw),read_only=True); ws=wb[sheet]
        # Protect formula-driven columns from editing.
        formula_cols={cols[i] for row in ws.iter_rows(min_row=header+2,max_col=len(cols)) for i,cell in enumerate(row) if cell.data_type=='f'}; wb.close()
        editable=[c for c in editable if c not in formula_cols]
    edited=st.data_editor(data,disabled=[c for c in cols if c not in editable],num_rows='fixed',key='editor'+sheet+str(header),use_container_width=True)
    st.download_button('Download filtered CSV',edited.to_csv(index=False).encode('utf-8-sig'),'nc_filtered.csv','text/csv')
    if excel:
        changes=[]
        for r in edited.index:
            for c in editable:
                old,new=data.at[r,c],edited.at[r,c]
                if (pd.isna(old) and pd.isna(new)) or (not pd.isna(old) and not pd.isna(new) and old==new): continue
                changes.append((int(r),cols.index(c),new.item() if hasattr(new,'item') else new))
        st.download_button('Download original workbook with edits',export_original(raw,sheet,header,changes) if changes else raw,'nc_updated.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        st.caption('All sheets retained; openpyxl may not preserve every advanced Excel object. Open in Excel to recalculate formulas.')
if __name__=='__main__': main()
