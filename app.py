import streamlit as st
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import io
import time

# Lehe konf - et see näeks ka mobiilis hea välja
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
st.markdown("<p style='text-align: center; font-style: italic;'>Söödan Buumi andmed Scorole sisse ja vaatan, mis saab...</p>", unsafe_allow_html=True)
st.divider()

# --- ABIFUNKTSIOONID ---
def puhasta(v):
    return str(v).strip().lower() if pd.notna(v) and str(v).lower() != 'nan' else ""

def formaadi_hind(hind):
    if pd.isna(hind): return ""
    # Puhastame igasugused tühikud ja valuutatähised, asendame punkti komaga
    hind_str = str(hind).replace('.', ',').replace(' ', '').replace('€', '').strip()
    return hind_str

# --- PEALEHT ---
st.subheader("📦 Samm 1: Anna meile toormaterjal")
col_a, col_b = st.columns(2)

with col_a:
    # Siin kastis laetakse üles fail, kust võetakse uued hinnad (Buum)
    fail_buum = st.file_uploader("📥 BUUMI fail (uued omahinnad)", type=["xlsx"])

with col_b:
    # Siin kastis laetakse üles fail, mida hakatakse täiendama (Scoro)
    fail_scoro = st.file_uploader("📝 SCORO fail (uuendatav)", type=["xlsx"])

# --- MAAGIA NUPP ---
if fail_buum and fail_scoro:
    st.info("Kõik on valmis! Kas oled vaimselt valmis hindade plahvatuseks?")
    
    if st.button("LOE LOITS JA UUENDA ✨", use_container_width=True):
        progress_bar = st.progress(0)
        status_text = st.empty()
        
        for i in range(1, 101, 25):
            time.sleep(0.2)
            progress_bar.progress(i)
            if i < 30: status_text.text("Segan jooki...")
            elif i < 60: status_text.text("Võrdlen koode (Scoro vs Buum)...")
            elif i < 90: status_text.text("Värvin lahtreid kollaseks...")
            else: status_text.text("Maagia on kohe valmis!")

        try:
            # 1. LOEME BUUMI ANDMED (Uued hinnad)
            # Kasutame otseselt üleslaetud faili objekti, nime me ei kontrolli
            df_uued = pd.read_excel(fail_buum, dtype=str)
            df_uued.columns = df_uued.columns.str.strip()
            
            # Kogume uued hinnad sõnastikku
            uued_hinnad = {}
            for _, row in df_uued.iterrows():
                # Kontrollime uue faili tulpade olemasolu
                koodid = [puhasta(row.get('Kood')), puhasta(row.get('Ribakood'))]
                uhikud = [puhasta(row.get('Ühik')), puhasta(row.get('Ühiku kirjeldus'))]
                omahind = formaadi_hind(row.get('Omahind'))
                
                if omahind == "": continue
                for k in koodid:
                    if k:
                        for u in uhikud:
                            if u: uued_hinnad[(k, u)] = omahind

            # 2. LOEME SCORO FAILI (Täiendatav fail)
            wb = load_workbook(fail_scoro)
            ws = wb.active
            
            # Leiame päise asukohad Scoro failis
            header = {puhasta(ws.cell(row=1, column=c).value): c for c in range(1, ws.max_column + 1) if ws.cell(row=1, column=c).value}
            
            if not all(k in header for k in ['product_code', 'unit', 'buying_price']):
                st.error(f"Scoro failis on midagi valesti! Puudu on tulbad: {[k for k in ['product_code', 'unit', 'buying_price'] if k not in header]}")
            else:
                kollane = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
                muudetud = 0
                
                # Käime läbi Scoro read
                for r in range(2, ws.max_row + 1):
                    k = puhasta(ws.cell(row=r, column=header['product_code']).value)
                    u = puhasta(ws.cell(row=r, column=header['unit']).value)
                    
                    if (k, u) in uued_hinnad:
                        cell = ws.cell(row=r, column=header['buying_price'])
                        cell.value = uued_hinnad[(k, u)]
                        cell.fill = kollane
                        muudetud += 1
                
                # Pakime tulemuse allalaadimiseks
                buffer = io.BytesIO()
                wb.save(buffer)
                buffer.seek(0)
                
                st.balloons()
                st.success(f"MAAGIA ÕNNESTUS! 🎉 Uuendati {muudetud} toote hinda.")
                
                st.download_button(
                    label="⬇️ LAADI UUENDATUD FAIL ALLA",
                    data=buffer,
                    file_name="scoro_uuendatud_omahindadega.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
                st.snow()
        except Exception as e:
            st.error(f"Loits purunes: {e}")

st.divider()
st.caption("🏰 Roseni Torn | Hinnamaagia Labor 2.0")
