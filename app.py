import streamlit as st
import pandas as pd
import numpy as np
from io import BytesIO
import requests

# --- SOZLAMALAR ---
BOT_TOKEN = "8712429769:AAGJwbnzoFThHVcvpk60PuhGMvREX4ITgLM" # O'zingizning bot tokeningizni yozing

st.set_page_config(page_title="INN Solishtirish va Hisobot", layout="wide")
st.title("📊 Excel fayllarni solishtirish va Hisobot shakllantirish")

def send_to_telegram(file_bytes, filename, chat_id):
    url = f"https://api.telegram.org/bot{BOT_TOKEN}/sendDocument"
    files = {'document': (filename, file_bytes)}
    data = {'chat_id': chat_id, 'caption': "📊 <b>Siz so'ragan avtomatik hisobot tayyor!</b>\n\nJarayon muvaffaqiyatli yakunlandi.", 'parse_mode': 'HTML'}
    response = requests.post(url, files=files, data=data)
    return response.json()

col1, col2 = st.columns(2)
with col1:
    baza_file = st.file_uploader("1. Baza faylini yuklang (.xlsx)", type=['xlsx'])
with col2:
    sorovnoma_file = st.file_uploader("2. So'rovnoma faylini yuklang (.xlsx)", type=['xlsx'])

if baza_file and sorovnoma_file:
    st.divider()
    xls_baza = pd.ExcelFile(baza_file)
    xls_sorovnoma = pd.ExcelFile(sorovnoma_file)
    
    col3, col4 = st.columns(2)
    with col3:
        tanlangan_baza = st.multiselect("Baza listlari:", xls_baza.sheet_names, default=xls_baza.sheet_names)
    with col4:
        tanlangan_sorovnoma = st.multiselect("So'rovnoma listlari:", xls_sorovnoma.sheet_names, default=xls_sorovnoma.sheet_names)

    chat_id_input = st.text_input("Telegram Chat ID (Hisobot shu ID ga yuboriladi):", placeholder="Masalan: 123456789")

    if st.button("▶️ Solishtirish va Hisobot tayyorlash", type="primary"):
        if not chat_id_input:
            st.warning("Iltimos, Telegram Chat ID ni kiriting!")
        else:
            with st.spinner("⏳ Jarayon ketyapti (hisobot yasalmoqda), iltimos kuting..."):
                try:
                    # 1. Ma'lumotlarni o'qish (ustunlarni tozalash - probellar xalaqit bermasligi uchun)
                    df_baza_list = [pd.read_excel(baza_file, sheet_name=s) for s in tanlangan_baza]
                    df_baza = pd.concat(df_baza_list, ignore_index=True)
                    df_baza.columns = df_baza.columns.str.strip()
                    
                    baza_inns = set(df_baza['ИНН'].dropna().astype(str))
                    
                    df_sor_list = [pd.read_excel(sorovnoma_file, sheet_name=s) for s in tanlangan_sorovnoma]
                    df_sor = pd.concat(df_sor_list, ignore_index=True)
                    df_sor.columns = df_sor.columns.str.strip()
                    
                    # 2. Solishtirish
                    df_sor['Natija'] = np.where(df_sor['ИНН'].astype(str).isin(baza_inns), 'kiritilgan', 'kiritilmagan')
                    
                    # 3. RASMDAGI KABI HISOBOT YASASH
                    try:
                        # Null/bo'sh qiymatlarni tozalash
                        df_sor['Ҳолати'] = df_sor['Ҳолати'].fillna('').astype(str).str.strip().str.upper()
                        
                        # Guruhlash va hisob-kitob qilish
                        svod = df_sor.groupby('КОД БХМ').agg(
                            Jami_otkazilgan=('ИНН', 'count'),
                            Yuridik=('Ҳолати', lambda x: x.isin(['ЮРИДИК', 'YURIDIK']).sum()),
                            YATT=('Ҳолати', lambda x: x.isin(['ЯТТ', 'YATT']).sum()),
                            Togri_soni=('Natija', lambda x: (x == 'kiritilgan').sum()),
                            Kamchilik_soni=('Natija', lambda x: (x == 'kiritilmagan').sum())
                        ).reset_index()

                        # Foizlarni hisoblash
                        svod['Togri %'] = ((svod['Togri_soni'] / svod['Jami_otkazilgan']) * 100).round(1).astype(str) + '%'
                        svod['Kamchilik %'] = ((svod['Kamchilik_soni'] / svod['Jami_otkazilgan']) * 100).round(1).astype(str) + '%'

                        # Ustunlarni chiroyli ketma-ketlikda taxlash (Rasmdagidek)
                        svod = svod[['КОД БХМ', 'Jami_otkazilgan', 'Yuridik', 'YATT', 'Togri_soni', 'Togri %', 'Kamchilik_soni', 'Kamchilik %']]
                        
                        # Sarlavhalarni ruschaga/chiroyli holatga o'zgartirish
                        svod.columns = ['Худуд номи (Код БХМ)', 'Жами ўтказилган (сони)', 'Шундан: Юридик', 'Шундан: ЯТТ', 
                                        'Тўғри ўтказилган (сони)', 'Тўғри (%)', 'Камчилиги бор (сони)', 'Камчилиги (%)']
                                        
                        # Eng oxiriga "JAMI" qatorini qo'shish
                        jami_qator = pd.DataFrame([{
                            'Худуд номи (Код БХМ)': 'ЖАМИ',
                            'Жами ўтказилган (сони)': svod['Жами ўтказилган (сони)'].sum(),
                            'Шундан: Юридик': svod['Шундан: Юридик'].sum(),
                            'Шундан: ЯТТ': svod['Шундан: ЯТТ'].sum(),
                            'Тўғри ўтказилган (сони)': svod['Тўғри ўтказилган (сони)'].sum(),
                            'Тўғри (%)': str(round((svod['Тўғри ўтказилган (сони)'].sum() / svod['Жами ўтказилган (сони)'].sum()) * 100, 1)) + '%' if svod['Жами ўтказилган (сони)'].sum() > 0 else '0%',
                            'Камчилиги бор (сони)': svod['Камчилиги бор (сони)'].sum(),
                            'Камчилиги (%)': str(round((svod['Камчилиги бор (сони)'].sum() / svod['Жами ўтказилган (сони)'].sum()) * 100, 1)) + '%' if svod['Жами ўтказилган (сони)'].sum() > 0 else '0%'
                        }])
                        svod = pd.concat([svod, jami_qator], ignore_index=True)

                    except KeyError as k:
                        st.warning(f"Hisobot yasash uchun faylingizda quyidagi ustun topilmadi: {k}. Faqat solishtirilgan fayl yuboriladi.")
                        svod = pd.DataFrame() # Bo'sh qoldiramiz
                    
                    # 4. Tayyor faylni xotiraga saqlash
                    output = BytesIO()
                    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                        if not svod.empty:
                            svod.to_excel(writer, sheet_name='ХИСОБОТ (Свод)', index=False)
                        df_sor.to_excel(writer, sheet_name='Тўлиқ_Сoлиштирилган', index=False)
                        
                    file_bytes = output.getvalue()
                    st.success("✅ Jarayon yakunlandi! Fayl tayyor.")
                    
                    # 5. Telegramga jo'natish
                    st.info("Telegramga yuborilmoqda...")
                    res = send_to_telegram(file_bytes, "Hisobot_va_Natija.xlsx", chat_id_input)
                    
                    if res.get('ok'):
                        st.success("📨 Hisobot muvaffaqiyatli Telegramga yuborildi! Botingizni tekshiring.")
                    else:
                        st.error(f"❌ Telegramga yuborishda xatolik: {res.get('description')}")
                    
                    st.download_button("📥 Yoki shu yerdan yuklab olish", data=file_bytes, file_name="Hisobot_va_Natija.xlsx")
                    
                except Exception as e:
                    st.error(f"❌ Xatolik yuz berdi: {e}")