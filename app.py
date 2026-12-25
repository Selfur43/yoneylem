import io
import pandas as pd
import streamlit as st
from model import read_data, solve
from equation_audit import audit_rows

st.set_page_config(page_title='6.4 Yöneylem Araştırması', layout='wide')
st.title('6.4 | İki Aşamalı Üretim Planlama ve Çizelgeleme')
st.caption('Sentetik ticari araç hava yayı senaryosu. Sonuçlar fabrika performansını temsil etmez.')

up = st.file_uploader('Parametre Excel dosyasını yükleyin (.xlsx)', type=['xlsx'])
a, b, c = st.columns(3)
with a: t1 = st.number_input('MILP süre sınırı (sn)', 3, 120, 45)
with b: t2 = st.number_input('Hafta başı CP-SAT süre sınırı (sn)', 3, 120, 20)
with c: iterations = st.number_input('Geri besleme denemesi', 0, 5, 3)

if up is not None:
    try:
        data = read_data(up.getvalue())
        st.success(f"{len(data['_sets']['I'])} ürün, {len(data['_sets']['T'])} hafta, "
                   f"{len(data['_sets']['H'])} makine; parametreler okundu.")
        with st.expander('Veri kaynağı override log'):
            st.write('\n'.join(data.get('_override_log', [])))

        if st.button('Modeli çöz', type='primary'):
            with st.spinner('MILP ve CP-SAT modelleri çözülüyor...'):
                result = solve(data, t1, t2, iterations)

            # ---------- PLAN ----------
            st.subheader('Aşama 1: Üretim planı')
            st.write('Durum:', result['plan']['status'])
            if result['plan']['rows']:
                st.metric('Amaç fonksiyonu', f"{result['plan']['objective']:,.2f}")
                st.dataframe(pd.DataFrame(result['plan']['rows']), use_container_width=True)
                col1, col2 = st.columns(2)
                with col1:
                    st.subheader('Malzeme stokları')
                    st.dataframe(pd.DataFrame(result['plan']['material']), use_container_width=True)
                with col2:
                    st.subheader('Kaynak kapasitesi')
                    st.dataframe(pd.DataFrame(result['plan']['capacity']), use_container_width=True)
                st.subheader('Gecikme yaş kohortları (FIFO)')
                st.dataframe(pd.DataFrame(result['plan'].get('backlog_cohorts', [])), use_container_width=True)

            # ---------- SCHEDULE ----------
            if result['schedule']:
                st.subheader('Aşama 2: Vulkanizasyon lot çizelgesi')
                st.json(result['schedule']['status'])
                if result['schedule']['rows']:
                    sched = pd.DataFrame(result['schedule']['rows'])
                    st.dataframe(sched, use_container_width=True)
                    st.subheader('Eksik hedef (U_i)')
                    if result['schedule'].get('u_values'):
                        st.dataframe(pd.DataFrame(result['schedule']['u_values']), use_container_width=True)
                    st.subheader('Makine-pozisyon özeti')
                    pivot = sched.groupby(['machine', 'position']).agg(
                        total_min=('duration', 'sum'),
                        lots=('lot', 'count')).reset_index()
                    st.dataframe(pivot, use_container_width=True)

                if not result['schedule']['all_scheduled']:
                    st.error('Tüm lotlar çizelgelenemedi. Tanılama bilgisine bakın.')
                if result['schedule'].get('diagnostics'):
                    st.subheader('Çizelgeleme tanılama')
                    st.dataframe(pd.DataFrame(result['schedule']['diagnostics']), use_container_width=True)

            # ---------- FEEDBACK ----------
            st.subheader('Geri besleme kaydı')
            st.dataframe(pd.DataFrame(result['feedback']), use_container_width=True)

            st.subheader('Denklem denetimi (1)-(20)')
            st.dataframe(pd.DataFrame(audit_rows()), use_container_width=True)

            buffer = io.BytesIO()
            with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                pd.DataFrame(result['plan']['rows']).to_excel(writer, 'Plan', index=False)
                pd.DataFrame(result['plan'].get('material', [])).to_excel(writer, 'Malzeme', index=False)
                pd.DataFrame(result['plan'].get('capacity', [])).to_excel(writer, 'Kapasite', index=False)
                pd.DataFrame(result['plan'].get('backlog_cohorts', [])).to_excel(writer, 'Gecikme_Yas', index=False)
                pd.DataFrame(result['schedule']['rows'] if result['schedule'] else []).to_excel(writer, 'Cizelge', index=False)
                if result['schedule'] and result['schedule'].get('u_values'):
                    pd.DataFrame(result['schedule']['u_values']).to_excel(writer, 'EksikHedef', index=False)
                if result['schedule'] and result['schedule'].get('diagnostics'):
                    pd.DataFrame(result['schedule']['diagnostics']).to_excel(writer, 'Tanilama', index=False)
                pd.DataFrame(result['feedback']).to_excel(writer, 'GeriBesleme', index=False)
                pd.DataFrame(audit_rows()).to_excel(writer, 'DenklemDenetimi', index=False)
            st.download_button('Sonuçları Excel indir', buffer.getvalue(), '6_4_model_sonuc.xlsx')
    except Exception as exc:
        st.error(f'Girdi veya model hatası: {exc}')
