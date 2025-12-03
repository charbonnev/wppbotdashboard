from pathlib import Path

import pandas as pd
import streamlit as st

from lead_analysis import (
    StageMapping,
    build_funnel,
    build_workbook,
    load_data as load_raw_data,
    normalize_stages,
    summarize_leads,
)

DATA_PATH = Path(__file__).parent / "DadosBot.xlsx"


def apply_filters(df: pd.DataFrame) -> pd.DataFrame:
    """Filter the dataset based on sidebar inputs."""
    st.sidebar.header("Filtros")

    min_date = df["Data"].min().date()
    max_date = df["Data"].max().date()
    start_date, end_date = st.sidebar.date_input(
        "Intervalo de datas",
        (min_date, max_date),
        min_value=min_date,
        max_value=max_date,
    )

    selected_directions = st.sidebar.multiselect(
        "Direção da mensagem",
        options=sorted(df["In/Out"].unique()),
        default=sorted(df["In/Out"].unique()),
    )

    selected_types = st.sidebar.multiselect(
        "Tipo de mensagem",
        options=sorted(df["Tipo de mensagem"].dropna().unique()),
        default=sorted(df["Tipo de mensagem"].dropna().unique()),
    )

    filtered = df[
        (df["Data"].dt.date >= start_date)
        & (df["Data"].dt.date <= end_date)
        & df["In/Out"].isin(selected_directions)
        & df["Tipo de mensagem"].isin(selected_types)
    ]

    return filtered


def render_kpis(df: pd.DataFrame) -> None:
    """Render headline metrics for the filtered dataset."""
    total_messages = len(df)
    inbound = (df["In/Out"] == "In").sum()
    outbound = (df["In/Out"] == "Out").sum()
    unique_leads = df["Fone Lead"].nunique()

    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Mensagens totais", f"{total_messages:,}".replace(",", "."))
    col2.metric("Mensagens recebidas", f"{inbound:,}".replace(",", "."))
    col3.metric("Mensagens enviadas", f"{outbound:,}".replace(",", "."))
    col4.metric("Leads únicos", f"{unique_leads:,}".replace(",", "."))


def render_volume_chart(df: pd.DataFrame) -> None:
    """Plot message volume over time."""
    st.subheader("Volume diário de mensagens")
    daily = (
        df.set_index("Data")
        .resample("D")
        .size()
        .rename("Mensagens")
        .reset_index()
    )
    st.bar_chart(daily, x="Data", y="Mensagens")


def render_direction_breakdown(df: pd.DataFrame) -> None:
    """Show the inbound vs outbound split."""
    st.subheader("Distribuição por direção")
    direction_counts = (
        df.groupby("In/Out")
        .size()
        .rename("Mensagens")
        .reset_index()
        .sort_values("Mensagens", ascending=False)
    )
    st.bar_chart(direction_counts, x="In/Out", y="Mensagens")


def render_type_breakdown(df: pd.DataFrame) -> None:
    """Show distribution by message type."""
    st.subheader("Distribuição por tipo de mensagem")
    type_counts = (
        df.groupby("Tipo de mensagem")
        .size()
        .rename("Mensagens")
        .reset_index()
        .sort_values("Mensagens", ascending=False)
    )
    st.bar_chart(type_counts, x="Tipo de mensagem", y="Mensagens")


def render_stage_table(df: pd.DataFrame) -> None:
    """Highlight the most common journey stages."""
    st.subheader("Etapas mais frequentes")
    stage_counts = (
        df.groupby(["Etapa (número)", "Nome etapa Atual"])
        .size()
        .rename("Mensagens")
        .reset_index()
        .sort_values("Mensagens", ascending=False)
    )
    st.dataframe(stage_counts.head(10), use_container_width=True)


def render_recent_messages(df: pd.DataFrame) -> None:
    """Show the latest messages for quick context."""
    st.subheader("Mensagens recentes")
    st.dataframe(
        df.sort_values("Data", ascending=False)[
            [
                "Data",
                "In/Out",
                "Fone Robô",
                "ID Campanha/Roteiro",
                "Fone Lead",
                "Conteúdo da Mensagem",
                "Tipo de mensagem",
                "Nome etapa Atual",
            ]
        ].head(25),
        use_container_width=True,
    )


def render_lead_summary(leads: pd.DataFrame) -> None:
    """Display the per-lead table with furthest step information."""
    st.subheader("Leads (uma linha por número)")
    display_cols = [
        "Fone Lead",
        "Primeira mensagem",
        "Última mensagem",
        "Lead respondeu?",
        "Total de mensagens",
        "Mensagens recebidas",
        "Mensagens enviadas",
        "Etapa mais avançada (número)",
        "Etapa mais avançada",
        "Conteúdo na etapa mais avançada",
    ]
    st.dataframe(leads[display_cols], use_container_width=True)


def render_funnel(leads: pd.DataFrame, mapping: StageMapping) -> None:
    """Show how many leads arrive at each stage."""
    st.subheader("Funil de avanço por etapa")
    funnel = build_funnel(leads, mapping)
    st.dataframe(funnel, use_container_width=True)
    st.bar_chart(funnel, x="Etapa", y="Leads que chegaram")


def render_download() -> None:
    """Offer a ready-to-use Excel workbook for download."""
    st.subheader("Planilha pronta para marketing/vendas")
    workbook_bytes = build_workbook(DATA_PATH)
    st.download_button(
        label="Baixar Excel com abas resumidas",
        data=workbook_bytes.getvalue(),
        file_name="DadosBot_enriquecido.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        help="Inclui aba de mensagens, aba de leads (uma linha por contato), KPIs e funil",
    )


def main() -> None:
    st.set_page_config(page_title="Dashboard do Bot do WhatsApp", layout="wide")
    st.title("Dashboard do Bot do WhatsApp")
    st.caption("Visualize o desempenho das conversas registradas em DadosBot.xlsx")

    df, mapping = normalize_stages(load_raw_data(DATA_PATH))
    filtered = apply_filters(df)

    render_kpis(filtered)

    chart_col1, chart_col2 = st.columns(2)
    with chart_col1:
        render_volume_chart(filtered)
    with chart_col2:
        render_direction_breakdown(filtered)

    chart_col3, chart_col4 = st.columns(2)
    with chart_col3:
        render_type_breakdown(filtered)
    with chart_col4:
        render_stage_table(filtered)

    leads = summarize_leads(filtered, mapping)
    render_lead_summary(leads)
    render_funnel(leads, mapping)
    render_recent_messages(filtered)
    render_download()


if __name__ == "__main__":
    main()
