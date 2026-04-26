import io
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
) -> pd.DataFrame:
    if df.empty:
        raise ValueError("Le fichier est vide.")
    if selected_column not in df.columns:
        raise ValueError("La colonne selectionnee est introuvable.")

    result = df.copy()

    if action == "Tri par Domaine Mail":
        result["Domaine_Mail"] = result[selected_column].apply(extract_domain)
        result = result.sort_values(by=["Domaine_Mail"], na_position="last")
    elif action == "Formatage Telephonique":
        result[selected_column] = result[selected_column].apply(
            lambda val: format_phone(val, phone_prefix)
        )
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
    selected_column = st.selectbox("Selection de la colonne", options=list(df_source.columns))
    action = st.radio(
        "Choix de l'action",
        options=[
            "Tri par Domaine Mail",
            "Formatage Telephonique",
            "Regroupement par Categorie",
        ],
    )

    phone_prefix = "+33"
    if action == "Formatage Telephonique":
        phone_prefix = st.text_input("Prefixe personnalise", value="+33")
        if not phone_prefix.startswith("+"):
            st.warning("Astuce: un prefixe international commence souvent par `+`.")

run_processing = st.button("Appliquer le traitement", type="primary")

if not run_processing:
    st.stop()

try:
    df_result = process_dataframe(
        df=df_source,
        selected_column=selected_column,
        action=action,
        phone_prefix=phone_prefix,
    )
except Exception as exc:
    st.error(f"Erreur pendant le traitement: {exc}")
    st.stop()

st.subheader("Tableau transforme")
if action == "Tri par Domaine Mail":
    total_non_empty, total_valid = email_stats(df_source, selected_column)
    c1, c2 = st.columns(2)
    c1.metric("Total emails detectes (base source)", total_non_empty)
    c2.metric("Total emails valides (base source)", total_valid)

    st.write("Affichage par domaine:")
    domains = sorted(df_result["Domaine_Mail"].astype(str).unique())
    for domain in domains:
        domain_df = (
            df_result[df_result["Domaine_Mail"].astype(str) == domain]
            .drop(columns=["Domaine_Mail"])
            .reset_index(drop=True)
        )
        st.markdown(f"### Domaine: `{domain}` ({len(domain_df)} lignes)")
        st.dataframe(domain_df, use_container_width=True)
else:
    st.dataframe(df_result, use_container_width=True)

excel_data = to_excel_bytes(df_result)
st.download_button(
    label="Telecharger le fichier modifie (.xlsx)",
    data=excel_data,
    file_name="resultat_transforme.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
