import streamlit as st
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import io

st.set_page_config(page_title="Hindade Uuendaja", page_icon="💰")

st.title("💰 Hindade automaatne uuendaja")
st.write("Laadi üles failid ja süsteem uuendab 'vana' faili 'uue' faili andmete põhjal.")

def puhasta(v):
    return str(v).strip().lower() if pd.notna(v) and str(v).lower() != 'nan' else ""

# 1. FAILIDE ÜLESLAADIMINE
fail_uus = st.file_uploader("Laadi üles UUS fail (hinnad siit)", type=["xlsx"])
fail_vana = st.file_uploader("Laadi üles VANA fail (mida täiendame)", type=["xlsx"])

if fail_uus and fail_vana:
    if st.button("Käivita Magic ✨"):
        # Loe uus fail mällu
        df_uus = pd.read_excel(fail_uus, dtype=str)
        df_uus.columns = df_uus.columns.str.strip()
        
        uued_hinnad = {}
        for _, row in df_uus.iterrows():
            koodid = [puhasta(row.get('Kood')), puhasta(row.get('Ribakood'))]
            uhikud = [puhasta(row.get('Ühik')), puhasta(row.get('Ühiku kirjeldus'))]
            omahind = row.get('Omahind')
            
            if pd.isna(omahind): continue
            for k in koodid:
                if k:
                    for u in uhikud:
                        if u: uued_hinnad[(k, u)] = omahind

        # Töötle vana faili
        wb = load_workbook(fail_vana)
        ws = wb.active
        
        cols = {puhasta(ws.cell(row=1, column=c).value): c for c in range(1, ws.max_column + 1) if ws.cell(row=1, column=c).value}
        
        if not all(k in cols for k in ['product_code', 'unit', 'buying_price']):
            st.error(f"Vana faili tulbad puudu! Leidsin: {list(cols.keys())}")
        else:
            kollane = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
            muudetud = 0
            
            for r in range(2, ws.max_row + 1):
                k = puhasta(ws.cell(row=r, column=cols['product_code']).value)
                u = puhasta(ws.cell(row=r, column=cols['unit']).value)
                
                if (k, u) in uued_hinnad:
                    cell = ws.cell(row=r, column=cols['buying_price'])
                    cell.value = uued_hinnad[(k, u)]
                    cell.fill = kollane
                    muudetud += 1
            
            # Salvesta mälu-objekti, et saaks alla laadida
            buffer = io.BytesIO()
            wb.save(buffer)
            buffer.seek(0)
            
            st.success(f"Tehtud! Uuendati {muudetud} lahtrit.")
            st.download_button(
                label="Laadi uuendatud fail alla",
                data=buffer,
                file_name="uuendatud_hinnakiri.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )