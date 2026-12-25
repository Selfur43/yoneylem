import io
import pandas as pd
import plotly.express as px
import streamlit as st
from equation_audit import audit_rows
from model import read_data, solve

st.set_page_config(page_title="6.4 Yöneylem Araştırması", layout="wide")
st.title("6.4 | İki Aşamalı Üretim Planlama ve Çizelgeleme")
st.caption("Sentetik ticari araç hava yayı senaryosu. Sonuçlar fabrika performansını temsil etmez.")

up = st.file_uploader("Parametre Excel dosyasını yükleyin (.xlsx)", type=["xlsx"])
c1, c2, c3 = st.columns(3)
with c1:
    t1 = st.number_input("MILP süre sınırı (sn)", 3, 120, 45)
with c2:
    t2 = st.number_input("Hafta başı CP-SAT süre sınırı (sn)", 3, 120, 20)
with c3:
    iterations = st.number_input("Geri besleme denemesi", 0, 5, 3)

if up is not None:
    try:
        data = read_data(up.getvalue())
        st.success(
            f"{len(data['_sets']['I'])} ürün, {len(data['_sets']['T'])} hafta, "
            f"{len(data['_sets']['H'])} makine, {len(data['_sets']['K'])} kalıp okundu."
        )
        with st.expander("Veri kaynağı override log"):
            st.code("\n".join(data.get("_override_log", [])) or "Kayıt yok")

        if st.button("Modeli çöz", type="primary"):
            with st.spinner("Aşama 1 (MILP) ve Aşama 2 (CP-SAT) çözülüyor..."):
                result = solve(data, t1, t2, iterations)
            st.session_state["result"] = result

        result = st.session_state.get("result")
        if result:
            plan = result["plan"]
            sched = result["schedule"]

            tabs = st.tabs(["Özet & Plan", "Aşama 2 Çizelge & Gantt", "Geri Besleme & Tanılama", "Denklem (1)-(20)"])

            with tabs[0]:
                st.write("Durum:", plan["status"])
                if plan["rows"]:
                    df_plan = pd.DataFrame(plan["rows"])
                    m1, m2, m3 = st.columns(3)
                    m1.metric("Amaç Fonksiyonu", f"{plan.get('objective', 0):,.2f}")
                    m2.metric("Toplam Üretim", f"{df_plan['production'].sum():,.0f}")
                    m3.metric("Toplam Backlog", f"{df_plan['backlog'].sum():,.0f}")

                    fig_p = px.bar(
                        df_plan, x="week", y="production", color="product",
                        barmode="group", title="Haftalık Üretim Planı (x_it)"
                    )
                    st.plotly_chart(fig_p, use_container_width=True)
                    st.dataframe(df_plan, use_container_width=True)

                    col_a, col_b = st.columns(2)
                    with col_a:
                        st.subheader("Malzeme stokları (S_ct)")
                        st.dataframe(pd.DataFrame(plan.get("material", [])), use_container_width=True)
                    with col_b:
                        st.subheader("Kaynak kapasitesi")
                        st.dataframe(pd.DataFrame(plan.get("capacity", [])), use_container_width=True)

                    st.subheader("Gecikme yaş kohortları (FIFO)")
                    st.dataframe(pd.DataFrame(plan.get("backlog_cohorts", [])), use_container_width=True)

            with tabs[1]:
                if sched:
                    st.json(sched["status"])
                    if sched["rows"]:
                        df_s = pd.DataFrame(sched["rows"])
                        week_sel = st.selectbox("Hafta filtresi", sorted(df_s["week"].unique()))
                        df_w = df_s[df_s["week"] == week_sel].copy()
                        df_w["resource_pos"] = df_w["machine"] + " - P" + df_w["position"].astype(str)
                        fig_g = px.timeline(
                            df_w,
                            x_start=pd.to_datetime("2026-01-01") + pd.to_timedelta(df_w["start_min"], unit="m"),
                            x_end=pd.to_datetime("2026-01-01") + pd.to_timedelta(df_w["end_min"], unit="m"),
                            y="resource_pos",
                            color="product",
                            hover_data=["lot", "mold", "quantity", "duration", "w_slots"],
                            title=f"{week_sel} Vulkanizasyon Gantt Çizelgesi",
                        )
                        st.plotly_chart(fig_g, use_container_width=True)
                        st.dataframe(df_s, use_container_width=True)

                    if sched.get("u_values"):
                        st.subheader("Eksik hedef (U_i)")
                        st.dataframe(pd.DataFrame(sched["u_values"]), use_container_width=True)
                    if not sched["all_scheduled"]:
                        st.warning("Bazı haftalarda hedef tamamen çizelgelenemedi; Tanılama sekmesini inceleyin.")

            with tabs[2]:
                st.subheader("Geri besleme kaydı")
                st.dataframe(pd.DataFrame(result.get("feedback", [])), use_container_width=True)
                if sched and sched.get("diagnostics"):
                    st.subheader("Çizelgeleme tanılama")
                    st.dataframe(pd.DataFrame(sched["diagnostics"]), use_container_width=True)

            with tabs[3]:
                st.dataframe(pd.DataFrame(audit_rows()), use_container_width=True)

            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                pd.DataFrame(plan.get("rows", [])).to_excel(writer, "Plan", index=False)
                pd.DataFrame(plan.get("material", [])).to_excel(writer, "Malzeme", index=False)
                pd.DataFrame(plan.get("capacity", [])).to_excel(writer, "Kapasite", index=False)
                pd.DataFrame(plan.get("backlog_cohorts", [])).to_excel(writer, "Gecikme_Yas", index=False)
                pd.DataFrame(sched.get("rows", []) if sched else []).to_excel(writer, "Cizelge", index=False)
                pd.DataFrame(sched.get("u_values", []) if sched else []).to_excel(writer, "EksikHedef", index=False)
                pd.DataFrame(sched.get("diagnostics", []) if sched else []).to_excel(writer, "Tanilama", index=False)
                pd.DataFrame(result.get("feedback", [])).to_excel(writer, "GeriBesleme", index=False)
                pd.DataFrame(audit_rows()).to_excel(writer, "DenklemDenetimi", index=False)
            st.download_button("Sonuçları Excel indir", buf.getvalue(), "6_4_model_sonuc.xlsx")
    except Exception as exc:
        st.error(f"Girdi veya model hatası: {exc}")
