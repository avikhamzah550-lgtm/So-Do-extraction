import streamlit as st
import pandas as pd
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED

SO_COLUMNS = ['PERIOD_ID','DEPO_NAME_ASTRON','SALESMAN_ID_DMS','SALESMAN_ID_ASTRON','SALESMAN_NAME_DMS','SALESMAN_NAME_ASTRON','SELLER_TYPE_ASTRON','QTY_DMS','GAP_CNT_SO_FLAG','GAP_QTY_FLAG','GAP_COUNT_PRODUCT_FLAG','GAP_TOTAL_AMOUNT_FLAG','ALL_METRICS_GAP_FLAG']
DO_COLUMNS = ['PERIOD_ID','DEPO NAME ASTRON','SALES ID DMS','SALES ID ASTRON','SALES NAME DMS','SALES NAME ASTRON','SELLER TYPE ASTRON','QTY DMS','DO GAP RATE STAGE','QTY GAP RATE STAGE','PRODUCT GAP RATE STAGE','TOTAL AMOUNT GAP RATE STAGE','ALL METRICS GAP']
SCHEMAS = {'SO': SO_COLUMNS, 'DO': DO_COLUMNS}

def read_file(content, filename):
    if Path(filename).suffix.lower() == '.csv':
        try:
            return pd.read_csv(BytesIO(content), dtype=str, keep_default_na=False, encoding='utf-8-sig')
        except UnicodeDecodeError:
            return pd.read_csv(BytesIO(content), dtype=str, keep_default_na=False, encoding='latin1')
    return pd.read_excel(BytesIO(content), dtype=object, keep_default_na=False)

def extract(df):
    data = df.copy()
    data.columns = data.columns.astype(str).str.strip().str.upper()
    matches = [kind for kind, cols in SCHEMAS.items() if set(cols).issubset(data.columns)]
    if len(matches) != 1:
        missing = {kind: [c for c in cols if c not in data.columns] for kind, cols in SCHEMAS.items()}
        raise ValueError(f'Dataset tidak terdeteksi secara unik. Kolom kurang: {missing}')
    kind = matches[0]
    result = data[SCHEMAS[kind]].copy()
    def date_only(value):
        if hasattr(value, 'strftime'):
            return value.strftime('%Y-%m-%d')
        if isinstance(value, str):
            import re
            if re.fullmatch(r'\d{4}-\d{2}-\d{2}[ T]00:00:00(?:\.0+)?', value):
                return value[:10]
        return value
    result['PERIOD_ID'] = result['PERIOD_ID'].map(date_only)
    return kind, result

def export_excel(df):
    out = BytesIO()
    with pd.ExcelWriter(out, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Extraction')
        ws = writer.sheets['Extraction']
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = ws.dimensions
        for cells in ws.columns:
            ws.column_dimensions[cells[0].column_letter].width = min(45, max(len(str(c.value or '')) for c in cells) + 3)
            for cell in cells:
                if cell.data_type == 'f':
                    cell.data_type = 's'
    return out.getvalue()

def main():
    st.set_page_config(page_title='ASTRON | SO & DO Data Extraction', page_icon='📊', layout='wide')
    st.title('ASTRON | SO & DO Data Extraction')
    st.caption('DI Automation • Automatic Dataset Detection • 13 Target Columns')
    with st.sidebar:
        st.header('Configuration')
        fmt = st.radio('Format ZIP', ['Excel', 'CSV'])
        for kind, cols in SCHEMAS.items():
            with st.expander(f'{kind} Target Columns'):
                st.write(cols)
    files = st.file_uploader('Upload Raw SO / DO', type=['xlsx','xls','csv'], accept_multiple_files=True)
    if not files:
        st.info('Upload satu atau beberapa file SO dan DO.')
        return
    results = []
    for i, f in enumerate(files):
        st.subheader(f.name)
        try:
            raw = read_file(f.getvalue(), f.name)
            kind, df = extract(raw)
            st.success(f'Dataset terdeteksi: {kind}')
            for col, label, val in zip(st.columns(4), ['Total Rows','Raw Columns','Output Columns','Removed Columns'], [len(df),len(raw.columns),len(df.columns),len(raw.columns)-len(df.columns)]):
                col.metric(label,val)
            a,b = st.tabs(['Extraction Result','Raw Data'])
            with a: st.dataframe(df, hide_index=True, use_container_width=True)
            with b: st.dataframe(raw, hide_index=True, use_container_width=True)
            name = f'{Path(f.name).stem}_{kind}_extracted'
            excel = export_excel(df)
            csv = df.to_csv(index=False).encode('utf-8-sig')
            a,b,c = st.columns(3)
            a.download_button('Download Excel', excel, f'{name}.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', key=f'x{i}')
            b.download_button('Download CSV', csv, f'{name}.csv', 'text/csv', key=f'c{i}')
            c.download_button('Download Raw', f.getvalue(), f.name, key=f'r{i}')
            results.append((name,kind,len(df),excel,csv))
        except Exception as e:
            st.error(f'Gagal memproses: {e}')
        st.divider()
    if results:
        st.subheader('Download All Results')
        st.write(f'{len(results)} file berhasil • {sum(r[2] for r in results)} baris')
        out = BytesIO()
        with ZipFile(out,'w',ZIP_DEFLATED) as z:
            used = set()
            for name,kind,n,excel,csv in results:
                ext = 'xlsx' if fmt == 'Excel' else 'csv'
                path = f'{kind}/{name}.{ext}'
                j = 2
                while path in used:
                    path = f'{kind}/{name}_{j}.{ext}'
                    j += 1
                used.add(path)
                z.writestr(path,excel if fmt == 'Excel' else csv)
        st.download_button('Download All as ZIP',out.getvalue(),'ASTRON_SO_DO_Extraction.zip','application/zip')

if __name__ == '__main__':
    main()
