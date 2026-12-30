"""
Dashboard interativo Streamlit para análise das recolhas de campo
(trabalhadores de linhas de muito alta tensão - Polar H10 + Tarefas + Questionários).

Executar com:
    streamlit run app.py
ou (no Windows caso 'streamlit' não esteja no PATH):
    py -m streamlit run app.py
"""

from __future__ import annotations

import hashlib
import io
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from plotly.subplots import make_subplots
from scipy import stats

from pipeline import (
    TIMEZONE,
    RecolhaDataset,
    build_dataset,
    build_dataset_from_zips,
    compute_rolling_rmssd,
    compute_task_summary,
    enrich_intervals_with_hrv,
    has_local_recolhas,
    link_borg_to_physiology,
)

st.set_page_config(
    page_title="Análise de Recolhas",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Estilo leve e limpo
st.markdown(
    """
    <style>
    .block-container { padding-top: 1.5rem; padding-bottom: 2rem; }
    div[data-testid="stMetric"] {
        background-color: rgba(128, 128, 128, 0.08);
        border: 1px solid rgba(128, 128, 128, 0.18);
        border-radius: 10px;
        padding: 0.7rem 0.9rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# Cache e helpers
# ---------------------------------------------------------------------------

@st.cache_data(show_spinner="A carregar e alinhar recolhas...")
def load_cached_local_dataset(root_dir: str, _cache_buster: int = 0) -> RecolhaDataset:
    return build_dataset(root_dir)


@st.cache_data(show_spinner="A processar ficheiros .zip carregados...")
def load_cached_zip_dataset(zip_blobs: list[tuple[str, bytes]], _signature: str, _cache_buster: int = 0) -> RecolhaDataset:
    return build_dataset_from_zips(zip_blobs)


def _compute_zip_signature(zip_blobs: list[tuple[str, bytes]]) -> str:
    h = hashlib.sha256()
    for name, raw in zip_blobs:
        h.update(name.encode("utf-8", errors="ignore"))
        h.update(raw)
    return h.hexdigest()


def _to_naive_local(s: pd.Series) -> pd.Series:
    """Converte série temporal aware para hora local Europe/Lisbon naive (evita conversões de fuso no Plotly)."""
    if s.empty:
        return s
    dt = pd.to_datetime(s, errors="coerce")
    if getattr(dt.dt, "tz", None) is not None:
        return dt.dt.tz_convert(TIMEZONE).dt.tz_localize(None)
    return dt


def _build_color_map(labels: list[str]) -> dict[str, str]:
    palette = (
        px.colors.qualitative.Set2
        + px.colors.qualitative.Plotly
        + px.colors.qualitative.Pastel
        + px.colors.qualitative.Dark24
    )
    unique_sorted = sorted(set(labels))
    return {lbl: palette[i % len(palette)] for i, lbl in enumerate(unique_sorted)}


def _build_excel_export(
    summary_label: pd.DataFrame,
    summary_fase: pd.DataFrame,
    intervals_df: pd.DataFrame,
    quality_df: pd.DataFrame,
    borg_linked: pd.DataFrame,
) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        if not summary_label.empty:
            summary_label.to_excel(writer, sheet_name="Resumo_Activity_Label", index=False)
        if not summary_fase.empty:
            summary_fase.to_excel(writer, sheet_name="Resumo_Fase_Atividade", index=False)
        if not intervals_df.empty:
            cols_keep = [
                c for c in [
                    "Recolha", "Data_Str", "Participant_ID", "Session_ID", "Poste", "Tipo_Poste",
                    "Sensor_Polar_ID", "Event_ID", "Fase_Atividade", "Activity_Label",
                    "Posicao", "Altura_m", "Periodo", "Start_Time", "End_Time", "Duration_s",
                    "N_HR", "HR_Mean", "HR_Median", "HR_Std", "HR_Min", "HR_Max",
                    "RMSSD_ms", "SDNN_ms", "N_RR_Valid", "Pct_RR_Valid",
                ]
                if c in intervals_df.columns
            ]
            exp_int = intervals_df[cols_keep].copy()
            for tc in ("Start_Time", "End_Time"):
                if tc in exp_int.columns:
                    exp_int[tc] = _to_naive_local(exp_int[tc])
            exp_int.to_excel(writer, sheet_name="Intervalos_Detalhados", index=False)
        if not quality_df.empty:
            quality_df.to_excel(writer, sheet_name="Qualidade_Dados", index=False)
        if not borg_linked.empty:
            b_exp = borg_linked.copy()
            if "Timestamp_Local" in b_exp.columns:
                b_exp["Timestamp_Local"] = _to_naive_local(b_exp["Timestamp_Local"])
            b_exp.to_excel(writer, sheet_name="Cruzamento_Borg", index=False)
    buf.seek(0)
    return buf.getvalue()


def _format_summary_for_display(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df
    out = df.copy()
    round_1 = [
        "Duracao_Total_min", "Duracao_Media_min", "FC_Media_bpm", "FC_Mediana_bpm",
        "FC_DP_bpm", "FC_Min_bpm", "FC_Max_bpm", "RMSSD_ms", "SDNN_ms", "RR_Validos_%",
    ]
    for c in round_1:
        if c in out.columns:
            out[c] = out[c].round(1)
    return out


# ---------------------------------------------------------------------------
# Sidebar - Carregamento de dados & Filtros Globais
# ---------------------------------------------------------------------------

if "cache_buster" not in st.session_state:
    st.session_state["cache_buster"] = 0

local_root = Path(__file__).resolve().parent
local_available = has_local_recolhas(local_root)

with st.sidebar:
    st.title("Análise de Recolhas")

    st.subheader("Dados")
    uploaded_zips = st.file_uploader(
        "Carregar recolhas (.zip)",
        type=["zip"],
        accept_multiple_files=True,
        help="Pode carregar um ficheiro recolhas_upload.zip ou vários ficheiros .zip (um por recolha/dia). Ficheiros de vídeo, fotos, PDFs, _acc e _ecg são ignorados automaticamente.",
    )
    col_reload, col_info = st.columns([1, 1])
    with col_reload:
        if st.button("🔄 Recarregar", width="stretch"):
            st.session_state["cache_buster"] += 1
            st.cache_data.clear()
            st.rerun()

# Modo híbrido: ZIP carregado > dados locais automáticos > recolhas_upload.zip no repositório > ecrã inicial de upload
bundled_zip = local_root / "recolhas_upload.zip"
ds: RecolhaDataset | None = None
data_source_label = ""

if uploaded_zips:
    zip_blobs = [(uf.name, uf.getvalue()) for uf in uploaded_zips]
    sig = _compute_zip_signature(zip_blobs)
    try:
        ds = load_cached_zip_dataset(zip_blobs, sig, st.session_state["cache_buster"])
        data_source_label = f"{len(zip_blobs)} ficheiro(s) .zip carregado(s)"
    except Exception as exc:
        st.error(f"Não foi possível processar os ficheiros .zip enviados: {exc}")
        st.stop()
elif local_available:
    ds = load_cached_local_dataset(str(local_root), st.session_state["cache_buster"])
    data_source_label = "dados locais carregados"
elif bundled_zip.is_file():
    raw_bundled = bundled_zip.read_bytes()
    zip_blobs = [(bundled_zip.name, raw_bundled)]
    sig = _compute_zip_signature(zip_blobs)
    try:
        ds = load_cached_zip_dataset(zip_blobs, sig, st.session_state["cache_buster"])
        data_source_label = "base de dados integrada"
    except Exception as exc:
        st.error(f"Não foi possível processar recolhas_upload.zip: {exc}")
        st.stop()

if ds is None:
    st.title("Análise de Recolhas")
    st.info("Carregue um ou mais ficheiros **.zip** com as subpastas das recolhas (`YYYY_MM_DD/`) para iniciar a análise.")
    main_upload = st.file_uploader(
        "Arraste aqui o ficheiro recolhas_upload.zip (ou vários .zip por data)",
        type=["zip"],
        accept_multiple_files=True,
        key="main_zip_uploader",
    )
    if main_upload:
        zip_blobs = [(uf.name, uf.getvalue()) for uf in main_upload]
        sig = _compute_zip_signature(zip_blobs)
        ds = load_cached_zip_dataset(zip_blobs, sig, st.session_state["cache_buster"])
        data_source_label = f"{len(zip_blobs)} ficheiro(s) .zip carregado(s)"
    else:
        st.markdown(
            """
            **Dica para preparar o ficheiro de upload:**
            - Execute `py empacotar_recolhas.py` na pasta das recolhas para gerar `recolhas_upload.zip` (~25 MB, apenas os `.xlsx` e `.csv` necessários).
            - Também pode carregar diretamente um `.zip` das pastas `YYYY_MM_DD/` - vídeos, fotos, PDFs, `WBGT`, `_acc.csv` e `_ecg.csv` são filtrados automaticamente.
            """
        )
        st.stop()

with st.sidebar:
    with col_info:
        st.caption(f"⏱️ {ds.load_seconds:.1f}s")

    st.divider()
    st.subheader("Filtros Globais")

    base_int = ds.intervals_df.copy()

    all_recolhas = sorted(base_int["Recolha"].dropna().unique().tolist()) if not base_int.empty else ds.recolhas_found
    sel_recolhas = st.multiselect(
        "Data / Recolha",
        options=all_recolhas,
        default=[],
        placeholder="Todas as recolhas",
    )

    df_step = base_int.copy()
    if sel_recolhas:
        df_step = df_step[df_step["Recolha"].isin(sel_recolhas)]

    all_pids = sorted(df_step["Participant_ID"].dropna().unique().tolist()) if not df_step.empty else []
    sel_pids = st.multiselect(
        "Participant_ID (trabalhador)",
        options=all_pids,
        default=[],
        placeholder="Todos os trabalhadores",
        help="Selecione um trabalhador (ex.: ID14) para o acompanhar ao longo de vários dias.",
    )
    if sel_pids:
        df_step = df_step[df_step["Participant_ID"].isin(sel_pids)]

    all_postes = sorted([str(p) for p in df_step["Poste"].dropna().unique().tolist() if str(p).strip()]) if not df_step.empty else []
    sel_postes = st.multiselect(
        "Poste",
        options=all_postes,
        default=[],
        placeholder="Todos os postes",
    )
    if sel_postes:
        df_step = df_step[df_step["Poste"].astype(str).isin(sel_postes)]

    all_fases = sorted(df_step["Fase_Atividade"].dropna().unique().tolist()) if not df_step.empty else []
    sel_fases = st.multiselect(
        "Fase_Atividade",
        options=all_fases,
        default=[],
        placeholder="Todas as fases",
    )
    if sel_fases:
        df_step = df_step[df_step["Fase_Atividade"].isin(sel_fases)]

    hide_tech = st.checkbox(
        "Ocultar marcadores técnicos",
        value=False,
        help="Oculta início_recolhas, fim_recolhas e sem_visibilidade da análise de tarefas.",
    )
    if hide_tech and not df_step.empty:
        df_step = df_step[~df_step["Is_Technical"]]

    all_labels = sorted(df_step["Activity_Label"].dropna().unique().tolist()) if not df_step.empty else []
    sel_labels = st.multiselect(
        "Activity_Label (tarefa)",
        options=all_labels,
        default=[],
        placeholder="Todas as tarefas",
    )
    if sel_labels:
        df_step = df_step[df_step["Activity_Label"].isin(sel_labels)]

    st.divider()
    with st.expander("⚙️ Filtro de Artefactos RR (HRV)", expanded=False):
        rr_enabled = st.checkbox("Ativar filtro de artefactos RR", value=True)
        rr_min = st.number_input("RR mínimo (ms)", min_value=200, max_value=800, value=300, step=20)
        rr_max = st.number_input("RR máximo (ms)", min_value=1000, max_value=3000, value=2000, step=50)
        rr_jump = st.slider(
            "Salto máximo consecutivo (%)",
            min_value=5,
            max_value=60,
            value=20,
            step=5,
            help="Remove batimentos cujo salto relativo face ao anterior exceda este limiar.",
        )

    st.caption(f"Fuso horário de alinhamento: **{TIMEZONE}**")

filtered_int = df_step.copy()
max_jump_frac = rr_jump / 100.0

qual_f = ds.quality_sessions_df.copy()
if not qual_f.empty:
    if sel_recolhas:
        qual_f = qual_f[qual_f["Recolha"].isin(sel_recolhas)]
    if sel_pids:
        qual_f = qual_f[qual_f["Participant_ID"].isin(sel_pids)]

alerts_f = ds.alerts_df.copy()
if not alerts_f.empty and sel_recolhas:
    alerts_f = alerts_f[alerts_f["Recolha"].isin(sel_recolhas)]


# ---------------------------------------------------------------------------
# Cabeçalho principal
# ---------------------------------------------------------------------------

st.title("Análise de Recolhas")
st.caption(
    f"{len(ds.recolhas_found)} recolhas carregadas ({data_source_label}) · "
    f"Fuso horário `{TIMEZONE}` (verão/inverno automático)"
)

tab1, tab2, tab3, tab4 = st.tabs([
    "📊 Visão Geral & Qualidade",
    "❤️ Análise por Tarefa (FC & HRV)",
    "🕒 Timeline por Trabalhador",
    "📝 Cruzamento com Questionários",
])


# ===========================================================================
# SEPARADOR 1 - Visão Geral & Qualidade dos Dados
# ===========================================================================

with tab1:
    n_recolhas_tot = len(sel_recolhas) if sel_recolhas else len(ds.recolhas_found)
    n_recolhas_tasks = int(qual_f["Recolha"].nunique()) if not qual_f.empty else 0
    n_workers = int(qual_f["Participant_ID"].nunique()) if not qual_f.empty else 0
    n_sessions = len(qual_f)
    n_matched = int(qual_f["Estado_Match"].isin(["OK", "COBERTURA_PARCIAL", "ID_DIVERGENTE"]).sum()) if not qual_f.empty else 0
    pct_match = (100.0 * n_matched / n_sessions) if n_sessions > 0 else 0.0
    total_hours = float(filtered_int["Duration_s"].sum() / 3600.0) if not filtered_int.empty else 0.0

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Dias / Recolhas", f"{n_recolhas_tot}", help=f"{n_recolhas_tasks} com registo de tarefas")
    c2.metric("Trabalhadores Únicos", f"{n_workers}")
    c3.metric("Intervalos de Tarefas", f"{len(filtered_int):,}".replace(",", " "))
    c4.metric("% Match Tarefas ↔ Polar", f"{pct_match:.1f}%", help=f"{n_matched}/{n_sessions} sessões trabalhador×dia")
    c5.metric("Horas Analisadas", f"{total_hours:.1f} h")

    st.subheader("Auditoria de Sessões (Recolha × Trabalhador)")
    if qual_f.empty:
        st.info("Não existem sessões de registo de tarefas para os filtros selecionados.")
    else:
        st.dataframe(
            qual_f,
            width="stretch",
            hide_index=True,
            column_config={
                "Cobertura_%": st.column_config.ProgressColumn(
                    "Cobertura (%)", format="%.1f%%", min_value=0, max_value=100
                ),
                "RR_Validos_%": st.column_config.NumberColumn("RR Válidos (%)", format="%.1f%%"),
                "Amostras_HR": st.column_config.NumberColumn("Amostras HR", format="%d"),
                "Amostras_RR": st.column_config.NumberColumn("Amostras RR", format="%d"),
            },
        )

    st.subheader("Alertas de Ficheiros em Falta e Sincronização")
    if alerts_f.empty:
        st.success("Sem alertas para os filtros selecionados!")
    else:
        n_err = int((alerts_f["Severidade"] == "Erro").sum())
        n_warn = int((alerts_f["Severidade"] == "Aviso").sum())
        n_info = int((alerts_f["Severidade"] == "Info").sum())
        ac1, ac2, ac3 = st.columns(3)
        ac1.error(f"🔴 Erros: {n_err}")
        ac2.warning(f"🟠 Avisos: {n_warn}")
        ac3.info(f"🔵 Notas (Manifesto): {n_info}")
        st.dataframe(alerts_f, width="stretch", hide_index=True)

    with st.expander("📅 Inventário de todas as recolhas YYYY_MM_DD", expanded=False):
        inv_rows = []
        for rec in ds.recolhas_found:
            n_pol = sum(1 for (r, _) in ds.polar_sessions.keys() if r == rec)
            n_reg = int((ds.quality_sessions_df["Recolha"] == rec).sum()) if not ds.quality_sessions_df.empty else 0
            has_q = (
                (not ds.borg_df.empty and (ds.borg_df["Recolha"] == rec).any())
                or (not ds.rof_df.empty and (ds.rof_df["Recolha"] == rec).any())
            )
            inv_rows.append({
                "Recolha": rec,
                "Sessões_Polar_Com_Timestamp": n_pol,
                "Trabalhadores_Com_Registo": n_reg,
                "Questionários": "Sim" if has_q else "Não",
            })
        st.dataframe(pd.DataFrame(inv_rows), width="stretch", hide_index=True)


# ===========================================================================
# SEPARADOR 2 - Análise por Tarefa (FC e HRV)
# ===========================================================================

with tab2:
    if filtered_int.empty:
        st.info("Sem intervalos de tarefas para os filtros selecionados.")
    else:
        group_choice = st.radio(
            "Agrupar análise por:",
            options=["Activity_Label", "Fase_Atividade", "Fase_Atividade × Activity_Label"],
            horizontal=True,
        )
        if group_choice == "Activity_Label":
            group_cols = ["Activity_Label"]
        elif group_choice == "Fase_Atividade":
            group_cols = ["Fase_Atividade"]
        else:
            group_cols = ["Fase_Atividade", "Activity_Label"]

        summary_current = compute_task_summary(
            filtered_int, ds.polar_sessions, group_cols, rr_enabled, rr_min, rr_max, max_jump_frac
        )
        summary_label = compute_task_summary(
            filtered_int, ds.polar_sessions, ["Activity_Label"], rr_enabled, rr_min, rr_max, max_jump_frac
        )
        summary_fase = compute_task_summary(
            filtered_int, ds.polar_sessions, ["Fase_Atividade"], rr_enabled, rr_min, rr_max, max_jump_frac
        )

        st.subheader(f"Tabela Resumo - {group_choice}")
        disp_sum = _format_summary_for_display(summary_current)
        st.dataframe(
            disp_sum,
            width="stretch",
            hide_index=True,
            column_config={
                "Duracao_Total_min": st.column_config.NumberColumn("Duração Total (min)", format="%.1f"),
                "Duracao_Media_min": st.column_config.NumberColumn("Duração Média (min)", format="%.1f"),
                "FC_Media_bpm": st.column_config.NumberColumn("FC Média (bpm)", format="%.1f"),
                "FC_Mediana_bpm": st.column_config.NumberColumn("FC Mediana (bpm)", format="%.1f"),
                "FC_DP_bpm": st.column_config.NumberColumn("FC DP (bpm)", format="%.1f"),
                "FC_Min_bpm": st.column_config.NumberColumn("FC Mín (bpm)", format="%.0f"),
                "FC_Max_bpm": st.column_config.NumberColumn("FC Máx (bpm)", format="%.0f"),
                "RMSSD_ms": st.column_config.NumberColumn("RMSSD (ms)", format="%.1f"),
                "SDNN_ms": st.column_config.NumberColumn("SDNN (ms)", format="%.1f"),
                "RR_Validos_%": st.column_config.NumberColumn("RR Válidos (%)", format="%.1f%%"),
            },
        )

        with st.spinner("A preparar opções de exportação..."):
            borg_for_export = link_borg_to_physiology(
                ds.borg_df[ds.borg_df["Recolha"].isin(sel_recolhas)] if (not ds.borg_df.empty and sel_recolhas) else ds.borg_df,
                filtered_int,
                ds.polar_sessions,
                rr_enabled,
                rr_min,
                rr_max,
                max_jump_frac,
            ) if not ds.borg_df.empty else pd.DataFrame()

        exp1, exp2, _ = st.columns([1.2, 1.2, 2.6])
        with exp1:
            xlsx_bytes = _build_excel_export(
                _format_summary_for_display(summary_label),
                _format_summary_for_display(summary_fase),
                enrich_intervals_with_hrv(filtered_int, ds.polar_sessions, rr_enabled, rr_min, rr_max, max_jump_frac),
                qual_f,
                borg_for_export,
            )
            st.download_button(
                "📥 Descarregar Resumo (.xlsx)",
                data=xlsx_bytes,
                file_name="resumo_recolhas_fc_hrv.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
            )
        with exp2:
            csv_bytes = disp_sum.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
            st.download_button(
                "📥 Descarregar Tabela Atual (.csv)",
                data=csv_bytes,
                file_name="resumo_tarefas_atual.csv",
                mime="text/csv",
                width="stretch",
            )

        st.divider()

        g_left, g_right = st.columns(2)
        valid_lbl = summary_label.dropna(subset=["FC_Media_bpm"]).copy()
        if not valid_lbl.empty:
            valid_lbl_sorted = valid_lbl.sort_values("FC_Media_bpm", ascending=True)
            with g_left:
                fig_hr = go.Figure(
                    go.Bar(
                        x=valid_lbl_sorted["FC_Media_bpm"],
                        y=valid_lbl_sorted["Activity_Label"],
                        orientation="h",
                        error_x=dict(type="data", array=valid_lbl_sorted["FC_DP_bpm"].fillna(0), visible=True),
                        marker_color="#EF553B",
                        hovertemplate=(
                            "<b>%{y}</b><br>"
                            "FC Média: %{x:.1f} bpm<br>"
                            "Duração Total: %{customdata[0]:.1f} min<br>"
                            "Ocorrências: %{customdata[1]}<extra></extra>"
                        ),
                        customdata=np.stack(
                            [valid_lbl_sorted["Duracao_Total_min"], valid_lbl_sorted["N_Ocorrencias"]],
                            axis=-1,
                        ),
                    )
                )
                fig_hr.update_layout(
                    title="FC Média ± DP por Activity_Label",
                    xaxis_title="FC (bpm)",
                    yaxis_title="",
                    height=max(380, 26 * len(valid_lbl_sorted)),
                    margin=dict(l=10, r=20, t=45, b=40),
                )
                st.plotly_chart(fig_hr, width="stretch")

            with g_right:
                int_with_hr = filtered_int.dropna(subset=["HR_Mean"]).copy()
                if not int_with_hr.empty:
                    order_labels = valid_lbl_sorted["Activity_Label"].tolist()
                    fig_box = px.box(
                        int_with_hr,
                        x="HR_Mean",
                        y="Activity_Label",
                        category_orders={"Activity_Label": list(reversed(order_labels))},
                        color="Fase_Atividade",
                        title="Distribuição da FC Média por Ocorrência",
                        labels={"HR_Mean": "FC Média da Ocorrência (bpm)", "Activity_Label": ""},
                    )
                    fig_box.update_layout(
                        height=max(380, 26 * len(valid_lbl_sorted)),
                        margin=dict(l=10, r=20, t=45, b=40),
                        legend=dict(orientation="h", yanchor="bottom", y=-0.25),
                    )
                    st.plotly_chart(fig_box, width="stretch")

        st.subheader("Comparação por Fase de Atividade")
        valid_fase = summary_fase.dropna(subset=["FC_Media_bpm"]).copy()
        if not valid_fase.empty:
            fc_col, hrv_col = st.columns(2)
            with fc_col:
                fig_f_hr = px.bar(
                    valid_fase,
                    x="Fase_Atividade",
                    y="FC_Media_bpm",
                    error_y="FC_DP_bpm",
                    color="Fase_Atividade",
                    title="FC Média (± DP) por Fase_Atividade",
                    labels={"FC_Media_bpm": "FC Média (bpm)", "Fase_Atividade": ""},
                    text_auto=".1f",
                )
                fig_f_hr.update_layout(showlegend=False, height=380)
                st.plotly_chart(fig_f_hr, width="stretch")

            with hrv_col:
                hrv_melt = valid_fase.melt(
                    id_vars=["Fase_Atividade"],
                    value_vars=["RMSSD_ms", "SDNN_ms"],
                    var_name="Métrica",
                    value_name="Valor (ms)",
                ).dropna(subset=["Valor (ms)"])
                if not hrv_melt.empty:
                    fig_f_hrv = px.bar(
                        hrv_melt,
                        x="Fase_Atividade",
                        y="Valor (ms)",
                        color="Métrica",
                        barmode="group",
                        title="HRV (RMSSD & SDNN) por Fase_Atividade",
                        labels={"Fase_Atividade": ""},
                        text_auto=".1f",
                    )
                    fig_f_hrv.update_layout(height=380)
                    st.plotly_chart(fig_f_hrv, width="stretch")

        st.subheader("Variabilidade da Frequência Cardíaca (HRV) e Carga Fisiológica")
        h1, h2 = st.columns(2)
        with h1:
            scatter_df = compute_task_summary(
                filtered_int, ds.polar_sessions, ["Fase_Atividade", "Activity_Label"],
                rr_enabled, rr_min, rr_max, max_jump_frac,
            ).dropna(subset=["FC_Media_bpm", "RMSSD_ms"])
            if not scatter_df.empty:
                fig_scat = px.scatter(
                    scatter_df,
                    x="FC_Media_bpm",
                    y="RMSSD_ms",
                    size="Duracao_Total_min",
                    color="Fase_Atividade",
                    hover_name="Activity_Label",
                    hover_data={"Duracao_Total_min": ":.1f", "SDNN_ms": ":.1f", "N_Ocorrencias": True},
                    title="Mapa de Carga: FC Média vs. RMSSD (tamanho = duração)",
                    labels={"FC_Media_bpm": "FC Média (bpm)", "RMSSD_ms": "RMSSD (ms)"},
                )
                fig_scat.update_layout(height=420)
                st.plotly_chart(fig_scat, width="stretch")
            else:
                st.info("Dados RR insuficientes para o mapa FC vs. RMSSD.")

        with h2:
            valid_hrv_lbl = summary_label.dropna(subset=["RMSSD_ms"]).sort_values("RMSSD_ms", ascending=True)
            if not valid_hrv_lbl.empty:
                fig_rmssd = go.Figure()
                fig_rmssd.add_trace(
                    go.Bar(
                        x=valid_hrv_lbl["RMSSD_ms"],
                        y=valid_hrv_lbl["Activity_Label"],
                        name="RMSSD (ms)",
                        orientation="h",
                        marker_color="#00CC96",
                    )
                )
                fig_rmssd.add_trace(
                    go.Bar(
                        x=valid_hrv_lbl["SDNN_ms"],
                        y=valid_hrv_lbl["Activity_Label"],
                        name="SDNN (ms)",
                        orientation="h",
                        marker_color="#636EFA",
                    )
                )
                fig_rmssd.update_layout(
                    title="RMSSD e SDNN por Activity_Label",
                    xaxis_title="ms",
                    yaxis_title="",
                    barmode="group",
                    height=max(420, 26 * len(valid_hrv_lbl)),
                    legend=dict(orientation="h", yanchor="bottom", y=-0.2),
                )
                st.plotly_chart(fig_rmssd, width="stretch")
            else:
                st.info("Sem intervalos RR válidos suficientes para calcular HRV.")


# ===========================================================================
# SEPARADOR 3 - Acompanhamento Temporal (Timeline por Trabalhador)
# ===========================================================================

with tab3:
    avail_pairs = (
        filtered_int[filtered_int["Polar_Key"] != ""][["Participant_ID", "Recolha", "Polar_Key"]]
        .drop_duplicates()
        .sort_values(["Participant_ID", "Recolha"])
    ) if not filtered_int.empty else pd.DataFrame()

    if avail_pairs.empty:
        st.info("Não existem sessões com dados Polar alinhados nos filtros atuais.")
    else:
        tc1, tc2, tc3, tc4 = st.columns([1.1, 1.1, 1.2, 1.2])
        pids_tl = sorted(avail_pairs["Participant_ID"].unique().tolist())
        with tc1:
            tl_pid = st.selectbox("Trabalhador (Participant_ID)", options=pids_tl)
        recs_for_pid = sorted(avail_pairs[avail_pairs["Participant_ID"] == tl_pid]["Recolha"].unique().tolist())
        with tc2:
            tl_rec = st.selectbox(
                f"Dia / Recolha ({len(recs_for_pid)} disponível)",
                options=recs_for_pid,
            )
        with tc3:
            smooth_opt = st.selectbox(
                "Suavização FC",
                options=["Média móvel 10s", "Média móvel 30s", "Sem suavização (1s)"],
            )
        with tc4:
            show_rmssd_sub = st.checkbox("Sub-gráfico RMSSD móvel (60s)", value=True)
            show_q_marks = st.checkbox("Marcadores Borg / ROF", value=True)

        polar_key = avail_pairs[
            (avail_pairs["Participant_ID"] == tl_pid) & (avail_pairs["Recolha"] == tl_rec)
        ]["Polar_Key"].iloc[0]
        rec_k, dev_k = polar_key.split("|", 1)
        ps = ds.polar_sessions.get((rec_k, dev_k))

        day_ints = filtered_int[
            (filtered_int["Participant_ID"] == tl_pid) & (filtered_int["Recolha"] == tl_rec)
        ].sort_values("Start_Time").copy()
        day_ints_hrv = enrich_intervals_with_hrv(
            day_ints, ds.polar_sessions, rr_enabled, rr_min, rr_max, max_jump_frac
        )

        hr_df = ps.get_hr_dataframe() if ps is not None else pd.DataFrame()
        if hr_df.empty:
            st.warning("Sem amostras de FC para esta sessão.")
        else:
            hr_plot = hr_df.copy()
            hr_plot["ts_naive"] = _to_naive_local(hr_plot["timestamp_local"])
            hr_plot["hr_clean"] = hr_plot["hr_bpm"].where(hr_plot["hr_bpm"].between(30, 220))
            if smooth_opt == "Média móvel 10s":
                hr_plot = hr_plot.set_index("ts_naive").sort_index()
                hr_plot["hr_show"] = hr_plot["hr_clean"].rolling("10s", min_periods=1).mean()
                hr_plot = hr_plot.reset_index()
            elif smooth_opt == "Média móvel 30s":
                hr_plot = hr_plot.set_index("ts_naive").sort_index()
                hr_plot["hr_show"] = hr_plot["hr_clean"].rolling("30s", min_periods=1).mean()
                hr_plot = hr_plot.reset_index()
            else:
                hr_plot["hr_show"] = hr_plot["hr_clean"]

            if len(hr_plot) > 20000:
                step = max(1, len(hr_plot) // 15000)
                hr_disp = hr_plot.iloc[::step]
            else:
                hr_disp = hr_plot

            color_map = _build_color_map(day_ints_hrv["Activity_Label"].unique().tolist())

            if show_rmssd_sub:
                fig_tl = make_subplots(
                    rows=3,
                    cols=1,
                    shared_xaxes=True,
                    vertical_spacing=0.04,
                    row_heights=[0.56, 0.22, 0.22],
                    subplot_titles=(
                        f"Frequência Cardíaca (bpm) - {tl_pid} ({tl_rec} · Sensor {dev_k})",
                        "RMSSD móvel (ms, janela 60s)",
                        "Linha temporal de tarefas (Swimlane)",
                    ),
                )
                swim_row = 3
            else:
                fig_tl = make_subplots(
                    rows=2,
                    cols=1,
                    shared_xaxes=True,
                    vertical_spacing=0.05,
                    row_heights=[0.74, 0.26],
                    subplot_titles=(
                        f"Frequência Cardíaca (bpm) - {tl_pid} ({tl_rec} · Sensor {dev_k})",
                        "Linha temporal de tarefas (Swimlane)",
                    ),
                )
                swim_row = 2

            for r in day_ints_hrv.itertuples(index=False):
                x0 = r.Start_Time.tz_convert(TIMEZONE).tz_localize(None)
                x1 = r.End_Time.tz_convert(TIMEZONE).tz_localize(None)
                col_hex = color_map.get(r.Activity_Label, "#888888")
                fig_tl.add_vrect(
                    x0=x0, x1=x1, fillcolor=col_hex, opacity=0.14, line_width=0, row=1, col=1
                )

            fig_tl.add_trace(
                go.Scatter(
                    x=hr_disp["ts_naive"],
                    y=hr_disp["hr_show"],
                    mode="lines",
                    name="FC (bpm)",
                    line=dict(color="#1f2937", width=1.6),
                    hovertemplate="%{x|%H:%M:%S}<br>FC: %{y:.1f} bpm<extra></extra>",
                ),
                row=1,
                col=1,
            )

            day_date = hr_disp["ts_naive"].iloc[0].date()
            midday = pd.Timestamp(f"{day_date} 13:00:00")
            if hr_disp["ts_naive"].min() < midday < hr_disp["ts_naive"].max():
                fig_tl.add_vline(
                    x=midday, line_dash="dash", line_color="#6b7280", line_width=1.2, row="all", col=1
                )
                fig_tl.add_annotation(
                    x=midday, y=1.02, yref="y domain", text="13:00 (Manhã / Tarde)",
                    showarrow=False, font=dict(size=10, color="#4b5563"), row=1, col=1,
                )

            if show_q_marks:
                if not ds.rof_df.empty:
                    r_sub = ds.rof_df[(ds.rof_df["Recolha"] == tl_rec) & (ds.rof_df["Participant_ID"] == tl_pid)].dropna(subset=["Timestamp_Local"])
                    if not r_sub.empty:
                        y_top = float(np.nanpercentile(hr_disp["hr_show"].dropna(), 99)) + 8 if hr_disp["hr_show"].notna().any() else 140
                        fig_tl.add_trace(
                            go.Scatter(
                                x=_to_naive_local(r_sub["Timestamp_Local"]),
                                y=[y_top] * len(r_sub),
                                mode="markers+text",
                                name="ROF (0-10)",
                                marker=dict(symbol="diamond", size=10, color="#D97706"),
                                text=[f"ROF {v:.0f}" if pd.notna(v) else "ROF" for v in r_sub["ROF_Score"]],
                                textposition="top center",
                                hovertemplate="<b>ROF</b> %{x|%H:%M:%S}<br>%{text}<extra></extra>",
                            ),
                            row=1,
                            col=1,
                        )

            if show_rmssd_sub:
                rr_df = ps.get_rr_dataframe()
                rmssd_roll = compute_rolling_rmssd(
                    rr_df, window_s=60, step_s=20,
                    rr_filter_enabled=rr_enabled, min_rr=rr_min, max_rr=rr_max, max_jump_pct=max_jump_frac,
                )
                if not rmssd_roll.empty:
                    fig_tl.add_trace(
                        go.Scatter(
                            x=_to_naive_local(rmssd_roll["timestamp_local"]),
                            y=rmssd_roll["rmssd_ms"],
                            mode="lines",
                            name="RMSSD 60s (ms)",
                            line=dict(color="#00A878", width=1.6),
                            hovertemplate="%{x|%H:%M:%S}<br>RMSSD: %{y:.1f} ms<extra></extra>",
                        ),
                        row=2,
                        col=1,
                    )
                    fig_tl.update_yaxes(title_text="ms", row=2, col=1)

            seen_legend: set[str] = set()
            for r in day_ints_hrv.itertuples(index=False):
                x0 = r.Start_Time.tz_convert(TIMEZONE).tz_localize(None)
                x1 = r.End_Time.tz_convert(TIMEZONE).tz_localize(None)
                dur_ms = max(1000.0, (x1 - x0).total_seconds() * 1000.0)
                lbl = r.Activity_Label
                show_leg = lbl not in seen_legend
                seen_legend.add(lbl)
                rmssd_txt = f"{r.RMSSD_ms:.1f} ms" if pd.notna(r.RMSSD_ms) else "N/D"
                hr_m_txt = f"{r.HR_Mean:.1f} bpm" if pd.notna(r.HR_Mean) else "N/D"
                hr_x_txt = f"{r.HR_Max:.0f} bpm" if pd.notna(r.HR_Max) else "N/D"
                fig_tl.add_trace(
                    go.Bar(
                        x=[dur_ms],
                        y=["Tarefa"],
                        base=[x0],
                        orientation="h",
                        name=lbl,
                        legendgroup=lbl,
                        showlegend=show_leg,
                        marker=dict(color=color_map.get(lbl, "#888888"), line=dict(color="white", width=0.6)),
                        hovertemplate=(
                            f"<b>{lbl}</b><br>"
                            f"Fase: {r.Fase_Atividade}<br>"
                            f"Horário: {x0.strftime('%H:%M:%S')} - {x1.strftime('%H:%M:%S')}<br>"
                            f"Duração: {r.Duration_s / 60.0:.1f} min<br>"
                            f"FC média: {hr_m_txt} | FC máx: {hr_x_txt}<br>"
                            f"RMSSD: {rmssd_txt}<extra></extra>"
                        ),
                    ),
                    row=swim_row,
                    col=1,
                )

            fig_tl.update_layout(
                barmode="overlay",
                height=720 if show_rmssd_sub else 560,
                hovermode="closest",
                legend=dict(orientation="h", yanchor="top", y=-0.08, font=dict(size=10)),
                margin=dict(l=45, r=20, t=40, b=80),
            )
            fig_tl.update_yaxes(title_text="bpm", row=1, col=1)
            fig_tl.update_xaxes(title_text=f"Hora local ({TIMEZONE})", type="date", row=swim_row, col=1)
            st.plotly_chart(fig_tl, width="stretch")

            st.subheader("Comparação Manhã (< 13:00) vs. Tarde (≥ 13:00)")
            hr_plot["Periodo"] = np.where(hr_plot["ts_naive"].dt.hour < 13, "Manhã (<13h)", "Tarde (≥13h)")
            m_df = hr_plot[hr_plot["Periodo"] == "Manhã (<13h)"]["hr_clean"].dropna()
            t_df = hr_plot[hr_plot["Periodo"] == "Tarde (≥13h)"]["hr_clean"].dropna()
            mc1, mc2, mc3, mc4 = st.columns(4)
            mc1.metric("FC Média Manhã", f"{m_df.mean():.1f} bpm" if not m_df.empty else "-")
            mc2.metric("FC Máx Manhã", f"{m_df.max():.0f} bpm" if not m_df.empty else "-")
            mc3.metric("FC Média Tarde", f"{t_df.mean():.1f} bpm" if not t_df.empty else "-")
            mc4.metric("FC Máx Tarde", f"{t_df.max():.0f} bpm" if not t_df.empty else "-")

            with st.expander("📋 Tabela cronológica das tarefas do turno", expanded=False):
                tbl = day_ints_hrv[[
                    "Event_ID", "Start_Time", "End_Time", "Duration_s", "Fase_Atividade",
                    "Activity_Label", "Poste", "HR_Mean", "HR_Max", "RMSSD_ms", "SDNN_ms",
                ]].copy()
                tbl["Início"] = _to_naive_local(tbl["Start_Time"]).dt.strftime("%H:%M:%S")
                tbl["Fim"] = _to_naive_local(tbl["End_Time"]).dt.strftime("%H:%M:%S")
                tbl["Duração (min)"] = (tbl["Duration_s"] / 60.0).round(1)
                tbl["FC Média"] = tbl["HR_Mean"].round(1)
                tbl["FC Máx"] = tbl["HR_Max"].round(0)
                tbl["RMSSD (ms)"] = tbl["RMSSD_ms"].round(1)
                tbl["SDNN (ms)"] = tbl["SDNN_ms"].round(1)
                st.dataframe(
                    tbl[["Event_ID", "Início", "Fim", "Duração (min)", "Fase_Atividade", "Activity_Label", "Poste", "FC Média", "FC Máx", "RMSSD (ms)", "SDNN (ms)"]],
                    width="stretch",
                    hide_index=True,
                )


# ===========================================================================
# SEPARADOR 4 - Cruzamento com Questionários
# ===========================================================================

with tab4:
    q_dates = sorted(
        set(ds.borg_df["Recolha"].unique().tolist() if not ds.borg_df.empty else [])
        | set(ds.rof_df["Recolha"].unique().tolist() if not ds.rof_df.empty else [])
    )

    def _filter_q(df: pd.DataFrame) -> pd.DataFrame:
        if df.empty:
            return df
        out = df.copy()
        if sel_recolhas:
            out = out[out["Recolha"].isin(sel_recolhas)]
        if sel_pids:
            out = out[out["Participant_ID"].isin(sel_pids)]
        return out

    borg_f = _filter_q(ds.borg_df)
    rof_f = _filter_q(ds.rof_df)
    therm_f = _filter_q(ds.thermal_df)
    sleep_f = _filter_q(ds.sleep_coffee_df)

    if borg_f.empty and rof_f.empty:
        st.info(
            "Não existem questionários de terreno para os filtros selecionados. "
            f"Datas com `Questionários_Terreno_*.xlsx` disponíveis: **{', '.join(q_dates) if q_dates else 'Nenhuma'}**."
        )
    else:
        st.caption(f"Recolhas com questionários nos ficheiros: **{', '.join(q_dates)}**")

        st.subheader("Perceção de Esforço (Borg CR10) vs. Frequência Cardíaca")
        if borg_f.empty:
            st.info("Sem registos BORG para os filtros selecionados.")
        else:
            borg_linked = link_borg_to_physiology(
                borg_f,
                filtered_int if not filtered_int.empty else ds.intervals_df,
                ds.polar_sessions,
                rr_enabled,
                rr_min,
                rr_max,
                max_jump_frac,
            )
            valid_b = borg_linked.dropna(subset=["Borg_Score", "FC_Media_bpm"]).copy()
            n_tot_b = len(borg_linked)
            n_exact = int((borg_linked["Tipo_Match"] == "Event_ID").sum())
            n_fb = int((borg_linked["Tipo_Match"] == "Atividade/Dia").sum())

            bc1, bc2, bc3, bc4 = st.columns(4)
            bc1.metric("Registos BORG", f"{n_tot_b}")
            bc2.metric("Match Exato (Event_ID)", f"{n_exact}")
            bc3.metric("Match Fallback (Atividade/Dia)", f"{n_fb}")
            if len(valid_b) >= 3:
                r_p, p_p = stats.pearsonr(valid_b["FC_Media_bpm"], valid_b["Borg_Score"])
                r_s, p_s = stats.spearmanr(valid_b["FC_Media_bpm"], valid_b["Borg_Score"])
                bc4.metric("Correlação FC × Borg", f"r = {r_p:.2f} (ρ = {r_s:.2f})", help=f"Pearson p={p_p:.4f} | Spearman p={p_s:.4f}")
            else:
                bc4.metric("Correlação FC × Borg", "N/D")

            col_b1, col_b2 = st.columns([1.25, 1])
            with col_b1:
                if not valid_b.empty:
                    color_by = st.radio("Colorir pontos por:", ["Atividade_Label", "Participant_ID", "Tipo_Match"], horizontal=True)
                    fig_b = px.scatter(
                        valid_b,
                        x="FC_Media_bpm",
                        y="Borg_Score",
                        color=color_by,
                        hover_data=["Recolha", "Participant_ID", "Atividade_Label", "Event_ID", "Tipo_Match", "RMSSD_ms"],
                        title="FC Média (bpm) vs. Borg CR10",
                        labels={"FC_Media_bpm": "FC Média da Tarefa (bpm)", "Borg_Score": "Pontuação Borg CR10"},
                    )
                    if len(valid_b) >= 2 and valid_b["FC_Media_bpm"].std() > 0:
                        slope, intercept = np.polyfit(valid_b["FC_Media_bpm"], valid_b["Borg_Score"], 1)
                        x_line = np.linspace(valid_b["FC_Media_bpm"].min(), valid_b["FC_Media_bpm"].max(), 50)
                        fig_b.add_trace(
                            go.Scatter(
                                x=x_line,
                                y=slope * x_line + intercept,
                                mode="lines",
                                name="Tendência linear",
                                line=dict(color="#111827", dash="dash", width=1.6),
                            )
                        )
                    fig_b.update_layout(height=420)
                    st.plotly_chart(fig_b, width="stretch")
                else:
                    st.info("Sem pares válidos (Borg + FC) para o gráfico de dispersão.")

            with col_b2:
                b_grp = (
                    borg_linked.dropna(subset=["Borg_Score"])
                    .groupby("Atividade_Label")["Borg_Score"]
                    .agg(["count", "mean", "std"])
                    .reset_index()
                    .sort_values("mean", ascending=True)
                )
                if not b_grp.empty:
                    fig_b_bar = go.Figure(
                        go.Bar(
                            x=b_grp["mean"],
                            y=b_grp["Atividade_Label"],
                            orientation="h",
                            error_x=dict(type="data", array=b_grp["std"].fillna(0), visible=True),
                            marker_color="#AB63FA",
                            hovertemplate="<b>%{y}</b><br>Borg médio: %{x:.2f}<br>n=%{customdata}<extra></extra>",
                            customdata=b_grp["count"],
                        )
                    )
                    fig_b_bar.update_layout(
                        title="Borg CR10 Médio (± DP) por Tarefa",
                        xaxis_title="Borg CR10",
                        xaxis=dict(range=[0, 10.5]),
                        height=max(420, 26 * len(b_grp)),
                    )
                    st.plotly_chart(fig_b_bar, width="stretch")

            with st.expander("📋 Ver tabela completa do cruzamento BORG ↔ Fisiologia", expanded=False):
                show_cols = [
                    c for c in [
                        "Recolha", "Participant_ID", "Event_ID", "Tipo_Match", "Fase_Atividade",
                        "Atividade_Label", "Borg_Score", "FC_Media_bpm", "FC_Max_bpm",
                        "RMSSD_ms", "SDNN_ms", "Duracao_min",
                    ]
                    if c in borg_linked.columns
                ]
                st.dataframe(borg_linked[show_cols], width="stretch", hide_index=True)

        st.divider()
        st.subheader("Evolução da Fadiga Percebida - ROF (0-10)")
        if rof_f.empty:
            st.info("Sem registos ROF para os filtros selecionados.")
        else:
            rof_plot = rof_f.dropna(subset=["ROF_Score", "Timestamp_Local"]).copy()
            if not rof_plot.empty:
                rof_plot["ts_naive"] = _to_naive_local(rof_plot["Timestamp_Local"])
                rof_plot["Hora_Num"] = rof_plot["ts_naive"].dt.hour + rof_plot["ts_naive"].dt.minute / 60.0
                rof_plot["Serie"] = rof_plot["Participant_ID"] + " (" + rof_plot["Recolha"] + ")"
                rof_plot = rof_plot.sort_values(["Recolha", "Participant_ID", "ts_naive"])

                fig_rof = px.line(
                    rof_plot,
                    x="Hora_Num",
                    y="ROF_Score",
                    color="Serie",
                    markers=True,
                    hover_data=["Recolha", "Participant_ID", "Horário", "ROF_Score"],
                    title="Evolução da Fadiga (ROF) ao longo do turno",
                    labels={"Hora_Num": "Hora do dia (Europe/Lisbon)", "ROF_Score": "Fadiga ROF (0-10)"},
                )
                fig_rof.update_yaxes(range=[-0.3, 10.5])
                fig_rof.update_xaxes(tickmode="linear", dtick=1)
                fig_rof.update_layout(height=420)
                st.plotly_chart(fig_rof, width="stretch")

                rof_plot["Momento"] = pd.cut(
                    rof_plot["Hora_Num"],
                    bins=[0, 10.5, 14.5, 24],
                    labels=["Início/Manhã (<10:30)", "Meio-dia (10:30-14:30)", "Fim/Tarde (>14:30)"],
                )
                rof_avg = rof_plot.groupby("Momento", observed=True)["ROF_Score"].agg(["count", "mean", "std"]).reset_index()
                if not rof_avg.empty:
                    fig_rof_avg = px.bar(
                        rof_avg,
                        x="Momento",
                        y="mean",
                        error_y="std",
                        text_auto=".2f",
                        title="ROF Médio da Equipa por Momento do Turno",
                        labels={"mean": "ROF Médio (0-10)", "Momento": ""},
                    )
                    fig_rof_avg.update_yaxes(range=[0, 10.5])
                    fig_rof_avg.update_layout(height=340)
                    st.plotly_chart(fig_rof_avg, width="stretch")

        if not therm_f.empty or not sleep_f.empty:
            with st.expander("🌡️ Contexto adicional: Conforto Térmico & Sono/Cafeína", expanded=False):
                tc_a, tc_b = st.columns(2)
                with tc_a:
                    if not therm_f.empty:
                        st.markdown("**THERMAL**")
                        t_cols = [c for c in ["Recolha", "Participant_ID", "Horário", "Sensação Atual", "Condições Térmicas"] if c in therm_f.columns]
                        st.dataframe(therm_f[t_cols], width="stretch", hide_index=True)
                with tc_b:
                    if not sleep_f.empty:
                        st.markdown("**SLEEP_COFFEE**")
                        s_cols = [c for c in ["Recolha", "Participant_ID", "Horário", "Cafés hoje", "Horas desde último café", "Horas de sono hoje"] if c in sleep_f.columns]
                        st.dataframe(sleep_f[s_cols], width="stretch", hide_index=True)
