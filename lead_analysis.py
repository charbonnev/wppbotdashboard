from __future__ import annotations

from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from typing import Dict, Tuple

import pandas as pd

DATA_PATH = Path(__file__).parent / "DadosBot.xlsx"


@dataclass
class StageMapping:
    number_to_name: Dict[int, str]
    name_to_number: Dict[str, int]


def load_data(path: Path = DATA_PATH) -> pd.DataFrame:
    """Load and clean the raw message log."""
    df = pd.read_excel(path)
    df["Data"] = pd.to_datetime(df["Data"], errors="coerce", utc=True).dt.tz_convert(None)
    return df.dropna(subset=["Data"])


def _build_stage_mapping(df: pd.DataFrame) -> StageMapping:
    """Infer stage number/name mappings from the dataset."""
    stage_num = pd.to_numeric(df["Etapa atual"], errors="coerce")

    # Map stage names to the most common numeric stage value when it exists.
    name_to_number = (
        df.assign(etapa_num=stage_num)
        .dropna(subset=["etapa_num"])
        .groupby("Nome etapa Atual")["etapa_num"]
        .agg(lambda s: int(s.mode().iloc[0]))
        .to_dict()
    )

    # Fill missing numeric stages using the inferred mapping.
    filled_stage_num = stage_num.copy()
    missing_mask = filled_stage_num.isna()
    filled_stage_num[missing_mask] = df.loc[missing_mask, "Nome etapa Atual"].map(name_to_number)

    # Build the reverse mapping (number -> name) using the most frequent label per stage.
    number_to_name = (
        df.assign(etapa_num=filled_stage_num)
        .dropna(subset=["etapa_num"])
        .groupby("etapa_num")["Nome etapa Atual"]
        .agg(lambda s: s.mode().iloc[0] if not s.mode().empty else s.iloc[0])
        .rename_axis("etapa_num")
        .apply(str)
        .to_dict()
    )

    return StageMapping(number_to_name=number_to_name, name_to_number=name_to_number)


def normalize_stages(df: pd.DataFrame) -> Tuple[pd.DataFrame, StageMapping]:
    """Return a copy of df with a numeric stage column and the inferred mapping."""
    mapping = _build_stage_mapping(df)
    stage_num = pd.to_numeric(df["Etapa atual"], errors="coerce")
    stage_num[stage_num.isna()] = df.loc[stage_num.isna(), "Nome etapa Atual"].map(mapping.name_to_number)
    normalized = df.copy()
    normalized["Etapa (número)"] = stage_num
    return normalized, mapping


def summarize_leads(df: pd.DataFrame, mapping: StageMapping) -> pd.DataFrame:
    """Return one row per lead with their furthest step and basic engagement stats."""
    ordered = df.sort_values("Data")
    summaries = []

    for phone, lead_df in ordered.groupby("Fone Lead"):
        lead_stage_num = lead_df["Etapa (número)"].dropna()
        max_stage_num = int(lead_stage_num.max()) if not lead_stage_num.empty else None

        furthest_rows = lead_df
        if max_stage_num is not None:
            furthest_rows = lead_df[lead_df["Etapa (número)"] == max_stage_num]
        furthest_message = furthest_rows.tail(1)

        inbound = (lead_df["In/Out"] == "In").sum()
        outbound = (lead_df["In/Out"] == "Out").sum()
        total_messages = len(lead_df)

        summaries.append(
            {
                "Fone Lead": phone,
                "Primeira mensagem": lead_df["Data"].iloc[0],
                "Última mensagem": lead_df["Data"].iloc[-1],
                "Total de mensagens": total_messages,
                "Mensagens recebidas": inbound,
                "Mensagens enviadas": outbound,
                "Lead respondeu?": inbound > 0,
                "Etapa mais avançada (número)": max_stage_num,
                "Etapa mais avançada": mapping.number_to_name.get(max_stage_num, "Desconhecida")
                if max_stage_num is not None
                else "Desconhecida",
                "Conteúdo na etapa mais avançada": furthest_message["Conteúdo da Mensagem"].iloc[0],
                "Direção da etapa mais avançada": furthest_message["In/Out"].iloc[0],
            }
        )

    summary_df = pd.DataFrame(summaries)
    summary_df["Taxa de resposta (mensagens recebidas / total)"] = (
        summary_df["Mensagens recebidas"] / summary_df["Total de mensagens"]
    ).fillna(0)
    return summary_df.sort_values("Primeira mensagem")


def build_funnel(leads: pd.DataFrame, mapping: StageMapping) -> pd.DataFrame:
    """Create a funnel-style table showing how many leads reach each stage."""
    total_leads = len(leads)
    stage_numbers = sorted({n for n in mapping.number_to_name if pd.notna(n)})

    records = []
    previous_count = total_leads
    for stage_number in stage_numbers:
        reached = leads["Etapa mais avançada (número)"].fillna(-1)
        reached_count = (reached >= stage_number).sum()
        stage_name = mapping.number_to_name.get(stage_number, f"Etapa {stage_number}")
        conversion = reached_count / previous_count if previous_count else 0
        records.append(
            {
                "Etapa (número)": int(stage_number),
                "Etapa": stage_name,
                "Leads que chegaram": reached_count,
                "% dos leads totais": reached_count / total_leads if total_leads else 0,
                "Conversão a partir da etapa anterior": conversion,
            }
        )
        previous_count = max(reached_count, 1)

    return pd.DataFrame(records)


def build_kpis(leads: pd.DataFrame) -> pd.DataFrame:
    """Return a compact KPI table for the Excel workbook."""
    total_leads = len(leads)
    responded = leads["Lead respondeu?"].sum()
    response_rate = responded / total_leads if total_leads else 0
    median_messages = leads["Total de mensagens"].median() if total_leads else 0

    return pd.DataFrame(
        {
            "Indicador": ["Leads únicos", "Leads que responderam", "Taxa de resposta", "Mediana de mensagens por lead"],
            "Valor": [total_leads, responded, response_rate, median_messages],
        }
    )


def build_workbook(input_path: Path = DATA_PATH) -> BytesIO:
    """Create an enriched workbook with lead and funnel views and return it as bytes."""
    raw = load_data(input_path)
    normalized, mapping = normalize_stages(raw)
    leads = summarize_leads(normalized, mapping)
    funnel = build_funnel(leads, mapping)
    kpis = build_kpis(leads)

    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        raw.to_excel(writer, sheet_name="Mensagens", index=False)
        leads.to_excel(writer, sheet_name="Leads resumidos", index=False)
        funnel.to_excel(writer, sheet_name="Funil", index=False)
        kpis.to_excel(writer, sheet_name="KPIs", index=False)
    buffer.seek(0)
    return buffer
