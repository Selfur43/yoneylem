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
    t1 = st.number_input("MILP süre sınırı (sn)", min_value=3, max_value=120, value=45)
with c2:
    t2 = st.number_input("Hafta başı CP-SAT süre sınırı (sn)", min_value=3, max_value=120, value=20)
with c3:
    iterations = st.number_input("Geri besleme denemesi", min_value=0, max_value=5, value=3)


def _build_excel_bytes(plan: dict, sched: dict | None, feedback: list) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        sheets = {
            "Plan": pd.DataFrame(plan.get("rows", [])),
            "Malzeme": pd.DataFrame(plan.get("material", [])),
            "Malzeme_Acigi": pd.DataFrame(plan.get("material_shortage", [])),
            "Kapasite": pd.DataFrame(plan.get("capacity", [])),
            "Gecikme_Yas": pd.DataFrame(plan.get("backlog_cohorts", [])),
            "Cizelge": pd.DataFrame(sched.get("rows", []) if sched else []),
            "EksikHedef": pd.DataFrame(sched.get("u_values", []) if sched else []),
            "Tanilama": pd.DataFrame(sched.get("diagnostics", []) if sched else []),
            "GeriBesleme": pd.DataFrame(feedback),
            "DenklemDenetimi": pd.DataFrame(audit_rows()),
        }
        for sheet_name, df in sheets.items():
            df.to_excel(writer, sheet_name=sheet_name, index=False)

        wb = writer.book
        if wb.worksheets and all(ws.sheet_state != "visible" for ws in wb.worksheets):
            wb.worksheets[0].sheet_state = "visible"

    return buf.getvalue()


if up is not None:
    try:
        file_bytes = up.getvalue()
        file_sig = (up.name, len(file_bytes))
        if st.session_state.get("file_sig") != file_sig:
            st.session_state["file_sig"] = file_sig
            st.session_state.pop("result", None)

        data = read_data(file_bytes)
        sets = data.get("_sets", {})
        st.success(
            f"{len(sets.get('I', []))} ürün, {len(sets.get('T', []))} hafta, "
            f"{len(sets.get('H', []))} makine, {len(sets.get('K', []))} kalıp okundu."
        )

        override_log = data.get("_override_log", [])
        if override_log:
            with st.expander("Veri kaynağı override log"):
                st.code("\n".join(str(x) for x in override_log))

        if st.button("Modeli çöz", type="primary"):
            with st.spinner("Aşama 1 (MILP) ve Aşama 2 (CP-SAT) çözülüyor..."):
                st.session_state["result"] = solve(data, int(t1), int(t2), int(iterations))

        result = st.session_state.get("result")
        if result:
            plan = result.get("plan") or {}
            sched = result.get("schedule")
            feedback = result.get("feedback") or []

            tabs = st.tabs([
                "Özet & Plan",
                "Aşama 2 Çizelge & Gantt",
                "Geri Besleme & Tanılama",
                "Denklem (1)-(20)",
            ])

            with tabs[0]:
                st.write("Durum:", plan.get("status", "Bilinmiyor"))
                if plan.get("relaxed_material"):
                    st.warning("Girdi dosyasındaki malzeme açığı (örn. MAT-02) nedeniyle açık değişkeni devreye alındı.")
                if plan.get("relaxed_terminal"):
                    st.warning("Terminal/emniyet stok kısıtları fizibilite için gevşetildi.")

                plan_rows = plan.get("rows") or []
                if plan_rows:
                    df_plan = pd.DataFrame(plan_rows)
                    m1, m2, m3 = st.columns(3)
                    m1.metric("Amaç Fonksiyonu", f"{float(plan.get('objective', 0.0)):,.2f}")
                    m2.metric("Toplam Üretim", f"{df_plan['production'].sum():,.0f}")
                    m3.metric("Toplam Backlog", f"{df_plan['backlog'].sum():,.0f}")

                    fig_p = px.bar(
                        df_plan,
                        x="week",
                        y="production",
                        color="product",
                        barmode="group",
                        title="Haftalık Üretim Planı (x_it)",
                    )
                    st.plotly_chart(fig_p, width="stretch")
                    st.dataframe(df_plan, width="stretch")

                    col_a, col_b = st.columns(2)
                    with col_a:
                        st.subheader("Malzeme stokları (S_ct)")
                        st.dataframe(pd.DataFrame(plan.get("material", [])), width="stretch")
                        if plan.get("material_shortage"):
                            st.subheader("Malzeme açıkları")
                            st.dataframe(pd.DataFrame(plan["material_shortage"]), width="stretch")
                    with col_b:
                        st.subheader("Kaynak kapasitesi")
                        st.dataframe(pd.DataFrame(plan.get("capacity", [])), width="stretch")

                    st.subheader("Gecikme yaş kohortları (FIFO)")
                    st.dataframe(pd.DataFrame(plan.get("backlog_cohorts", [])), width="stretch")

            with tabs[1]:
                if sched:
                    st.json(sched.get("status", {}))
                    sched_rows = sched.get("rows") or []
                    if sched_rows:
                        df_s = pd.DataFrame(sched_rows)
                        week_sel = st.selectbox("Hafta filtresi", sorted(df_s["week"].unique()))
                        df_w = df_s[df_s["week"] == week_sel].copy()
                        df_w["resource_pos"] = (
                            df_w["machine"].astype(str) + " - P" + df_w["position"].astype(str)
                        )
                        base_dt = pd.Timestamp("2026-01-01")
                        fig_g = px.timeline(
                            df_w,
                            x_start=base_dt + pd.to_timedelta(df_w["start_min"], unit="m"),
                            x_end=base_dt + pd.to_timedelta(df_w["end_min"], unit="m"),
                            y="resource_pos",
                            color="product",
                            hover_data=[c for c in ["lot", "mold", "quantity", "duration", "w_slots"] if c in df_w.columns],
                            title=f"{week_sel} Vulkanizasyon Gantt Çizelgesi",
                        )
                        st.plotly_chart(fig_g, width="stretch")
                        st.dataframe(df_s, width="stretch")

                    if sched.get("u_values"):
                        st.subheader("Eksik hedef (U_i)")
                        st.dataframe(pd.DataFrame(sched["u_values"]), width="stretch")
                    if not sched.get("all_scheduled", False):
                        st.warning("Bazı haftalarda hedef tamamen çizelgelenemedi; Tanılama sekmesini inceleyin.")
                else:
                    st.info("Aşama 2 çizelge çıktısı oluşmadı.")

            with tabs[2]:
                st.subheader("Geri besleme kaydı")
                st.dataframe(pd.DataFrame(feedback), width="stretch")
                if sched and sched.get("diagnostics"):
                    st.subheader("Çizelgeleme tanılama")
                    st.dataframe(pd.DataFrame(sched["diagnostics"]), width="stretch")

            with tabs[3]:
                st.dataframe(pd.DataFrame(audit_rows()), width="stretch")

            excel_bytes = _build_excel_bytes(plan, sched, feedback)
            st.download_button(
                "Sonuçları Excel indir",
                data=excel_bytes,
                file_name="6_4_model_sonuc.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
    except Exception as exc:
        st.error(f"Girdi veya model hatası: {exc}")
