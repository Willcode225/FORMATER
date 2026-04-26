import io
import re
from typing import Any

import pandas as pd
import streamlit as st


st.set_page_config(page_title="Dashboard d'Automatisation Excel", layout="wide")


def normalize_text(value: Any) -> str:
    if pd.isna(value):
        return ""
    return str(value).strip()


def extract_domain(value: Any) -> str:
    text = normalize_text(value)
    if "@" not in text:
        return "invalide_ou_vide"
    domain = text.split("@")[-1].lower()
    return domain if domain else "invalide_ou_vide"


def is_valid_email(value: Any) -> bool:
    text = normalize_text(value)
    if "@" not in text:
        return False
    local, _, domain = text.rpartition("@")
    return bool(local and domain)


def email_stats(df: pd.DataFrame, selected_column: str) -> tuple[int, int]:
    non_empty_count = df[selected_column].apply(lambda v: normalize_text(v) != "").sum()
    valid_count = df[selected_column].apply(is_valid_email).sum()
    return int(non_empty_count), int(valid_count)


def extract_bic_bank(value: Any) -> str:
    text = normalize_text(value).upper()
    cleaned = "".join(ch for ch in text if ch.isalnum())
    if len(cleaned) < 3:
        return "invalide_ou_vide"
    return cleaned[:3]


def guess_bic_column(columns: list[str]) -> str | None:
    for col in columns:
        lowered = normalize_text(col).lower()
        if "bic" in lowered or "swift" in lowered:
            return col
    return None


def format_phone(value: Any, prefix: str) -> str:
    text = normalize_text(value)
    if not text:
        return ""

    cleaned = "".join(ch for ch in text if ch.isdigit())
    if not cleaned:
        return text

    if cleaned.startswith("0") and len(cleaned) > 1:
        cleaned = cleaned[1:]

    return f"{prefix}{cleaned}"


def process_dataframe(
    df: pd.DataFrame,
    selected_column: str,
    action: str,
    phone_prefix: str = "+33",
    bic_column: str | None = None,
) -> pd.DataFrame:
    if df.empty:
        raise ValueError("Le fichier est vide.")
    if action != "Filtre par Banque (BIC 3 lettres)" and selected_column not in df.columns:
        raise ValueError("La colonne selectionnee est introuvable.")
    if action == "Filtre par Banque (BIC 3 lettres)":
        if not bic_column or bic_column not in df.columns:
            raise ValueError("La colonne BIC est introuvable.")

    result = df.copy()

    if action == "Tri par Domaine Mail":
        result["Domaine_Mail"] = result[selected_column].apply(extract_domain)
        result = result.sort_values(by=["Domaine_Mail"], na_position="last")
    elif action == "Formatage Telephonique":
        result[selected_column] = result[selected_column].apply(
            lambda val: format_phone(val, phone_prefix)
        )
    elif action == "Filtre par Banque (BIC 3 lettres)":
        result["Banque_BIC"] = result[bic_column].apply(extract_bic_bank)
        result = result.sort_values(by=["Banque_BIC"], na_position="last")
    elif action == "Regroupement par Categorie":
        result = result.sort_values(
            by=[selected_column],
            key=lambda s: s.astype(str).str.lower(),
            na_position="last",
        )
    else:
        raise ValueError("Action non reconnue.")

    return result


def to_excel_bytes(df: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Resultat")
    output.seek(0)
    return output.getvalue()


def sanitize_sheet_name(name: str) -> str:
    safe = re.sub(r"[\\/*?:\[\]]", "_", name).strip()
    if not safe:
        safe = "Sheet"
    return safe[:31]


def to_excel_multi_sheets(sheets: dict[str, pd.DataFrame]) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        used_names: set[str] = set()
        for raw_name, df_sheet in sheets.items():
            base_name = sanitize_sheet_name(raw_name)
            sheet_name = base_name
            idx = 1
            while sheet_name in used_names:
                suffix = f"_{idx}"
                sheet_name = f"{base_name[: 31 - len(suffix)]}{suffix}"
                idx += 1
            used_names.add(sheet_name)
            df_sheet.to_excel(writer, index=False, sheet_name=sheet_name)
    output.seek(0)
    return output.getvalue()


st.title("Dashboard d'Automatisation Excel")
st.write("Charge un fichier Excel, applique un traitement, puis telecharge le resultat.")

uploaded_file = st.file_uploader(
    "Glisse-depose un fichier Excel (.xlsx)",
    type=["xlsx"],
    accept_multiple_files=False,
)

if uploaded_file is None:
    st.info("Ajoute un fichier `.xlsx` pour commencer.")
    st.stop()

try:
    df_source = pd.read_excel(uploaded_file)
except Exception as exc:
    st.error(f"Impossible de lire le fichier Excel: {exc}")
    st.stop()

st.subheader("Apercu des donnees chargees")
st.dataframe(df_source.head(50), use_container_width=True)

if df_source.empty:
    st.warning("Le fichier contient 0 ligne.")
    st.stop()

with st.sidebar:
    st.header("Configuration")
    columns = list(df_source.columns)
    selected_column = st.selectbox("Selection de la colonne", options=columns)
    action = st.radio(
        "Choix de l'action",
        options=[
            "Tri par Domaine Mail",
            "Formatage Telephonique",
            "Filtre par Banque (BIC 3 lettres)",
            "Regroupement par Categorie",
        ],
    )

    phone_prefix = "+33"
    bic_column = None
    if action == "Formatage Telephonique":
        phone_prefix = st.text_input("Prefixe personnalise", value="+33")
        if not phone_prefix.startswith("+"):
            st.warning("Astuce: un prefixe international commence souvent par `+`.")
    if action == "Filtre par Banque (BIC 3 lettres)":
        suggested_bic = guess_bic_column(columns)
        default_bic_index = columns.index(suggested_bic) if suggested_bic in columns else 0
        bic_column = st.selectbox(
            "Colonne BIC a utiliser",
            options=columns,
            index=default_bic_index,
            help="Le regroupement banque est base sur les 3 premieres lettres de cette colonne BIC.",
        )

run_processing = st.button("Appliquer le traitement", type="primary")

if not run_processing:
    st.stop()

try:
    df_result = process_dataframe(
        df=df_source,
        selected_column=selected_column,
        action=action,
        phone_prefix=phone_prefix,
        bic_column=bic_column,
    )
except Exception as exc:
    st.error(f"Erreur pendant le traitement: {exc}")
    st.stop()

st.subheader("Tableau transforme")
df_export = df_result.copy()
excel_data = b""

if action == "Tri par Domaine Mail":
    total_non_empty, total_valid = email_stats(df_source, selected_column)
    c1, c2 = st.columns(2)
    c1.metric("Total emails detectes (base source)", total_non_empty)
    c2.metric("Total emails valides (base source)", total_valid)

    st.write("Affichage par domaine:")
    domains = sorted(df_result["Domaine_Mail"].astype(str).unique())
    domain_sheets: dict[str, pd.DataFrame] = {}
    for domain in domains:
        domain_df = (
            df_result[df_result["Domaine_Mail"].astype(str) == domain]
            .drop(columns=["Domaine_Mail"])
            .reset_index(drop=True)
        )
        domain_sheets[domain] = domain_df
        st.markdown(f"### Domaine: `{domain}` ({len(domain_df)} lignes)")
        st.dataframe(domain_df, use_container_width=True)

    excel_data = to_excel_multi_sheets(domain_sheets)
elif action == "Filtre par Banque (BIC 3 lettres)":
    bank_codes = sorted(
        code for code in df_result["Banque_BIC"].astype(str).unique() if code != "invalide_ou_vide"
    )
    total_bic_non_empty = df_source[bic_column].apply(lambda v: normalize_text(v) != "").sum()
    c1, c2 = st.columns(2)
    c1.metric("BIC detectes (base source)", int(total_bic_non_empty))
    c2.metric("Banques detectees (3 lettres)", len(bank_codes))

    selected_banks = st.multiselect(
        "Filtrer les banques (3 premieres lettres du BIC)",
        options=bank_codes,
        default=bank_codes,
    )

    if selected_banks:
        filtered_df = df_result[df_result["Banque_BIC"].isin(selected_banks)].copy()
    else:
        filtered_df = df_result.iloc[0:0].copy()

    df_export = filtered_df.copy()
    st.write("Affichage par banque:")
    bank_sheets: dict[str, pd.DataFrame] = {}
    for bank in selected_banks:
        bank_df = (
            filtered_df[filtered_df["Banque_BIC"] == bank]
            .drop(columns=["Banque_BIC"])
            .reset_index(drop=True)
        )
        bank_sheets[bank] = bank_df
        st.markdown(f"### Banque: `{bank}` ({len(bank_df)} lignes)")
        st.dataframe(bank_df, use_container_width=True)

    if bank_sheets:
        excel_data = to_excel_multi_sheets(bank_sheets)
    else:
        excel_data = to_excel_bytes(df_export)
else:
    st.dataframe(df_result, use_container_width=True)
    excel_data = to_excel_bytes(df_export)

st.download_button(
    label="Telecharger le fichier modifie (.xlsx)",
    data=excel_data,
    file_name="resultat_transforme.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
