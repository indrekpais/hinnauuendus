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
    return str(hind).replace('.', ',').replace(' ', '').strip()

# --- PEALEHT ---
st.subheader("📦 Samm 1: Anna meile toormaterjal")
col_a, col_b = st.columns(2)

with col_a:
    fail_uus = st.file_uploader("📥 Uued omahinnad (Buum/Ladu)", type=["xlsx"], help="Siit tulevad need värsked ja krabisevad numbrid")

with col_b:
    fail_vana = st.file_uploader("📝 Vana andmefail (Scoro/Süsteem)", type=["xlsx"], help="See fail, mis igatseb uusi hindu")

# --- MAAGIA NUPP ---
if fail_uus and fail_vana:
    st.info("Kõik on valmis! Kas oled vaimselt valmis hindade plahvatuseks?")
    
    if st.button("LOE LOITS JA UUENDA ✨", use_container_width=True):
        progress_bar = st.progress(0)
        status_text = st.empty()
        
        # Väike "dramaatiline" paus kasutaja lõbustamiseks
        for i in range(1, 101, 20):
            time.sleep(0.2)
            progress_bar.progress(i)
            if i < 30: status_text.text("Keedan andmeid...")
            elif i < 60: status_text.text("Võrdlen koode ja ühikuid (väga targalt)...")
            elif i < 90: status_text.text("Värvin lahtreid kollaseks (sest see on moes)...")
            else: status_text.text("Viimistlen võlukunsti...")

        try:
            # Töötlus
            df_uus = pd.read_excel(fail_uus, dtype=str)
            df_uus.columns = df_uus.columns.str.strip()
            
            uued_hinnad = {}
            for _, row in df_uus.iterrows():
                koodid = [puhasta(row.get('Kood')), puhasta(row.get('Ribakood'))]
                uhikud = [puhasta(row.get('Ühik')), puhasta(row.get('Ühiku kirjeldus'))]
                omahind = formaadi_hind(row.get('Omahind'))
                
                if omahind == "": continue
                for k in koodid:
                    if k:
                        for u in uhikud:
                            if u: uued_hinnad[(k, u)] = omahind

            wb = load_workbook(fail_vana)
            ws = wb.active
            header = {puhasta(ws.cell(row=1, column=c).value): c for c in range(1, ws.max_column + 1) if ws.cell(row=1, column=c).value}
            
            if not all(k in header for k in ['product_code', 'unit', 'buying_price']):
                st.error("Oih! Vanas failis on tulpade nimed puudu. Ma vajan 'product_code', 'unit' ja 'buying_price' tulpi.")
            else:
                kollane = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
                muudetud = 0
                
                for r in range(2, ws.max_row + 1):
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
                
                st.balloons() # Õhupallid!
                st.success(f"PUMM! 🎉 {muudetud} hinda lendasid oma kohale!")
                
                st.download_button(
                    label="⬇️ PÄÄSTA UUENDATUD FAIL VALDA (Laadi alla)",
                    data=buffer,
                    file_name="roseni_uuendatud_hinnad.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
                st.snow() # Lumesadu ka igaks juhuks!
        except Exception as e:
            st.error(f"Maagia läks untsu: {e}")

st.divider()
st.caption("🏰 Roseni Torn | Tehtud hoole ja armastusega (ning tilga maagiaga)")


