import streamlit as st
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import io
import time

# Lehe konf
st.set_page_config(
    page_title="Roseni Hinnamaagia", 
    page_icon="🧙‍♂️", 
    layout="centered"
)

# --- DISAIN JA LOGO ---
col1, col2, col3 = st.columns([1, 2, 1])
with col2:
    try:
        st.image("rosen_logo.png", use_container_width=True)
    except:
        st.title("🏰 Roseni Torn")

st.markdown("<h1 style='text-align: center; color: #FF4B4B;'>🧙‍♂️ Hinnamaagia Labor</h1>", unsafe_allow_html=True)
st.divider()

# --- TARK SKANEERIMISE FUNKTSIOON ---
def skaneeri_fail(file_obj, vajalikud_tulbad):
    """Otsib failist rida, kus asuvad vajalikud pealkirjad (kontrollib esimesed 10 rida)."""
    for i in range(10):
        try:
            df = pd.read_excel(file_obj, skiprows=i, dtype=str)
            df.columns = df.columns.astype(str).str.strip()
            # Kontrollime, kas vähemalt üks vajalik tulp on selles reas olemas
            if any(tulp in df.columns for tulp in vajalikud_tulbad):
                return df
        except:
            continue
    # Kui midagi ei leitud, proovime tavalist laadimist
    return pd.read_excel(file_obj, dtype=str)

def puhasta(v):
    return str(v).strip().lower() if pd.notna(v) and str(v).lower() != 'nan' else ""

def formaadi_hind(hind):
    if pd.isna(hind): return ""
    return str(hind).replace('.', ',').replace(' ', '').replace('€', '').strip()

# --- PEALEHT ---
st.subheader("📦 Samm 1: Anna meile toormaterjal")
col_a, col_b = st.columns(2)

with col_a:
    fail_buum = st.file_uploader("📥 BUUMI fail (uued omahinnad)", type=["xlsx"])

with col_b:
    fail_scoro = st.file_uploader("📝 SCORO fail (uuendatav)", type=["xlsx"])

if fail_buum and fail_scoro:
    st.info("Kõik on valmis! Kas oled vaimselt valmis hindade plahvatuseks?")
    
    if st.button("LOE LOITS JA UUENDA ✨", use_container_width=True):
        progress_bar = st.progress(0)
        status_text = st.empty()
        
        for i in range(1, 101, 25):
            time.sleep(0.1)
            progress_bar.progress(i)
            status_text.text("Skaneerin peidetud ridu ja loen loitsu...")

        try:
            # 1. TARK BUUMI LUGEMINE
            # Otsime tulpi 'Kood', 'Omahind' jne esimese 10 rea hulgast
            df_uued = skaneeri_fail(fail_buum, ['Kood', 'Ribakood', 'Omahind'])
            
            uued_hinnad = {}
            for _, row in df_uued.iterrows():
                koodid = [puhasta(row.get('Kood')), puhasta(row.get('Ribakood'))]
                uhikud = [puhasta(row.get('Ühik')), puhasta(row.get('Ühiku kirjeldus'))]
                omahind = formaadi_hind(row.get('Omahind'))
                
                if omahind == "": continue
                for k in koodid:
                    if k:
                        for u in uhikud:
                            if u: uued_hinnad[(k, u)] = omahind

            # 2. SCORO FAILI TÖÖTLEMINE
            # Scoro puhul kasutame openpyxl-i, et säilitada algne formaat
            wb = load_workbook(fail_scoro)
            ws = wb.active
            
            # Scoro failis võib ka päis olla nihkes, leiame õige päise rea (max 10 rida)
            header_row = 1
            header = {}
            for r in range(1, 11):
                temp_header = {puhasta(ws.cell(row=r, column=c).value): c for c in range(1, ws.max_column + 1) if ws.cell(row=r, column=c).value}
                if all(k in temp_header for k in ['product_code', 'unit', 'buying_price']):
                    header = temp_header
                    header_row = r
                    break
            
            if not header:
                st.error("Scoro failist ei leitud päist 'product_code', 'unit' ja 'buying_price'.")
            else:
                kollane = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
                muudetud = 0
                
                # Uuendame andmeid alates päise-reast järgmisest
                for r in range(header_row + 1, ws.max_row + 1):
                    k = puhasta(ws.cell(row=r, column=header['product_code']).value)
                    u = puhasta(ws.cell(row=r, column=header['unit']).value)
                    
                    if (k, u) in uued_hinnad:
                        cell = ws.cell(row=r, column=header['buying_price'])
                        cell.value = uued_hinnad[(k, u)]
                        cell.fill = kollane
                        muudetud += 1
                
                buffer = io.BytesIO()
                wb.save(buffer)
                buffer.seek(0)
                
                st.balloons()
                st.success(f"MAAGIA ÕNNESTUS! 🎉 Uuendati {muudetud} toote hinda.")
                st.download_button(
                    label="⬇️ LAADI UUENDATUD FAIL ALLA",
                    data=buffer,
                    file_name="scoro_uuendatud.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
                st.snow()
        except Exception as e:
            st.error(f"Viga: {e}")

st.divider()
st.caption("🏰 Roseni Torn | Tark Hinnamaagia Labor 2.1")
