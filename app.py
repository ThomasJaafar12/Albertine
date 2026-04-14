from __future__ import annotations

from html import escape
from pathlib import Path

import streamlit as st
import streamlit.components.v1 as components

from das_dash.data import build_diagnostic_report, load_workbook_bundle
from das_dash.export import build_template_registry, render_vaccinations_export
from das_dash.models import VaccinationExportConfig

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_SOURCE = BASE_DIR / "Data_source" / "vaccinations_data.xlsx"
DICTIONARY_SOURCE = BASE_DIR / "Data_source" / "dico_data.xlsm"
GEOJSON_PATH = BASE_DIR / "assets" / "france-regions.geojson"

PAGE_CSS = """
<style>
    :root {
        --dash-bg: linear-gradient(135deg, #f4ebff 0%, #e0e7ff 50%, #fce7f3 100%);
        --dash-card: rgba(255, 255, 255, 0.58);
        --dash-border: rgba(255, 255, 255, 0.68);
        --dash-shadow: 0 18px 50px rgba(31, 38, 135, 0.12);
        --dash-text: #1e1b4b;
        --dash-subtle: #4338ca;
        --dash-accent: #ec4899;
        --dash-warning: #b45309;
        --dash-success: #047857;
        --dash-error: #be123c;
    }
    .stApp { background: var(--dash-bg); }
    .block-container { max-width: 1320px; padding-top: 2.4rem; padding-bottom: 2.4rem; }
    .dash-hero, .dash-panel, .dash-issue, .dash-metric {
        background: var(--dash-card);
        border: 1px solid var(--dash-border);
        border-radius: 24px;
        box-shadow: var(--dash-shadow);
        backdrop-filter: blur(18px);
        -webkit-backdrop-filter: blur(18px);
    }
    .dash-hero { padding: 28px 30px; margin-bottom: 1rem; }
    .dash-panel { padding: 24px 24px 18px; margin-bottom: 1rem; }
    .dash-panel h2, .dash-hero h1, .dash-metric strong { color: var(--dash-text); margin-top: 0; }
    .dash-caption, .dash-note, .dash-label { color: var(--dash-subtle); }
    .dash-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 14px; margin-bottom: 0.75rem; }
    .dash-metric { padding: 18px 20px; }
    .dash-metric strong { display: block; font-size: 1.65rem; line-height: 1.1; margin-bottom: 0.35rem; }
    .dash-badge-row { display: flex; flex-wrap: wrap; gap: 10px; margin: 0.7rem 0 0.4rem; }
    .dash-badge {
        padding: 8px 12px;
        border-radius: 999px;
        background: rgba(255, 255, 255, 0.72);
        border: 1px solid rgba(255, 255, 255, 0.7);
        font-size: 0.86rem;
        font-weight: 600;
    }
    .dash-badge.good { color: var(--dash-success); }
    .dash-badge.warn { color: var(--dash-warning); }
    .dash-badge.bad { color: var(--dash-error); }
    .dash-issue { padding: 16px 18px; margin-bottom: 0.7rem; border-left: 5px solid transparent; }
    .dash-issue strong { display: block; margin-bottom: 0.25rem; color: var(--dash-text); }
    .dash-issue.error { border-left-color: var(--dash-error); }
    .dash-issue.warning { border-left-color: var(--dash-warning); }
    .dash-note {
        background: rgba(255, 255, 255, 0.5);
        border-radius: 16px;
        padding: 12px 14px;
        margin-bottom: 0.75rem;
    }
    .stDownloadButton button, .stButton button {
        background: linear-gradient(135deg, #ec4899, #8b5cf6);
        color: white;
        border: none;
        border-radius: 999px;
        padding: 0.65rem 1.1rem;
        font-weight: 700;
        box-shadow: 0 14px 24px rgba(139, 92, 246, 0.22);
    }
    div[data-testid="stFileUploaderDropzone"] {
        background: rgba(255, 255, 255, 0.42);
        border: 1px dashed rgba(99, 102, 241, 0.35);
        border-radius: 20px;
    }
    div[data-testid="stDataFrame"] {
        background: rgba(255, 255, 255, 0.38);
        border-radius: 18px;
        padding: 10px;
    }
    .dash-table-shell {
        background: rgba(255, 255, 255, 0.38);
        border: 1px solid rgba(255, 255, 255, 0.7);
        border-radius: 18px;
        padding: 10px;
        overflow: auto;
        max-height: 440px;
    }
    .dash-table {
        width: 100%;
        border-collapse: collapse;
        font-size: 0.9rem;
        color: var(--dash-text);
    }
    .dash-table thead th {
        position: sticky;
        top: 0;
        background: rgba(255, 255, 255, 0.82);
        backdrop-filter: blur(12px);
        -webkit-backdrop-filter: blur(12px);
        text-align: left;
        padding: 10px 12px;
        border-bottom: 1px solid rgba(99, 102, 241, 0.18);
        white-space: nowrap;
    }
    .dash-table tbody td {
        padding: 9px 12px;
        border-bottom: 1px solid rgba(99, 102, 241, 0.08);
        white-space: nowrap;
    }
    .dash-table tbody tr:nth-child(even) {
        background: rgba(255, 255, 255, 0.22);
    }
</style>
"""


@st.cache_data(show_spinner=False)
def load_bundle_cached(
    source_name: str,
    source_bytes: bytes,
    selected_sheet: str | None,
    region_mapping_mode: str,
):
    return load_workbook_bundle(
        source_name=source_name,
        source_bytes=source_bytes,
        dictionary_path=DICTIONARY_SOURCE,
        selected_sheet=selected_sheet,
        region_mapping_mode=region_mapping_mode,
    )


def issue_box(level: str, title: str, message: str) -> str:
    return f"<div class='dash-issue {level}'><strong>{title}</strong><span>{message}</span></div>"


def badge_tone(rate: float) -> str:
    if rate >= 0.99:
        return "good"
    if rate >= 0.8:
        return "warn"
    return "bad"


def render_sample_table(rows: list[dict[str, object]]) -> None:
    if not rows:
        st.markdown("<div class='dash-note'>Aucune ligne à afficher.</div>", unsafe_allow_html=True)
        return

    columns = list(rows[0].keys())
    header_html = "".join(f"<th>{escape(str(column))}</th>" for column in columns)
    body_html = "".join(
        "<tr>"
        + "".join(f"<td>{escape(str(row.get(column, '')))}</td>" for column in columns)
        + "</tr>"
        for row in rows
    )
    st.markdown(
        (
            "<div class='dash-table-shell'>"
            "<table class='dash-table'>"
            f"<thead><tr>{header_html}</tr></thead>"
            f"<tbody>{body_html}</tbody>"
            "</table>"
            "</div>"
        ),
        unsafe_allow_html=True,
    )


def render_diagnostics(report) -> None:
    st.markdown(
        """
        <div class="dash-panel">
            <h2>2. Diagnostic des données</h2>
            <p class="dash-caption">Contrôle des colonnes requises, parsing, couverture dictionnaire et anomalies structurelles.</p>
        """,
        unsafe_allow_html=True,
    )
    metrics = [
        ("Lignes chargées", f"{report.row_count:,}".replace(",", " ")),
        ("Colonnes détectées", str(report.column_count)),
        ("Doublons exacts", str(report.duplicate_rows)),
        ("Champs actifs", str(len(report.available_dimensions))),
    ]
    st.markdown(
        "<div class='dash-grid'>"
        + "".join(
            f"<div class='dash-metric'><strong>{value}</strong><span class='dash-label'>{label}</span></div>"
            for label, value in metrics
        )
        + "</div>",
        unsafe_allow_html=True,
    )
    parse_badges = "".join(
        f"<span class='dash-badge {badge_tone(rate)}'>{label}: {rate:.0%}</span>"
        for label, rate in report.parse_rates.items()
    )
    dictionary_badges = "".join(
        f"<span class='dash-badge {badge_tone(rate)}'>{label}: {rate:.0%}</span>"
        for label, rate in report.dictionary_match_rates.items()
    )
    st.markdown("<div class='dash-note'><strong>Taux de parsing</strong></div>", unsafe_allow_html=True)
    st.markdown(f"<div class='dash-badge-row'>{parse_badges}</div>", unsafe_allow_html=True)
    st.markdown("<div class='dash-note'><strong>Couverture dictionnaire</strong></div>", unsafe_allow_html=True)
    st.markdown(f"<div class='dash-badge-row'>{dictionary_badges}</div>", unsafe_allow_html=True)

    if report.errors:
        st.markdown("".join(issue_box("error", issue.title, issue.message) for issue in report.errors), unsafe_allow_html=True)
    if report.warnings:
        st.markdown("".join(issue_box("warning", issue.title, issue.message) for issue in report.warnings), unsafe_allow_html=True)

    render_sample_table(report.sample_rows)
    st.markdown("</div>", unsafe_allow_html=True)


def build_export_config(bundle) -> VaccinationExportConfig:
    st.markdown(
        """
        <div class="dash-panel">
            <h2>3. Configuration de l'export</h2>
            <p class="dash-caption">Le template Vaccinations reprend la structure du mockup et embarque les données filtrées dans un HTML interactif.</p>
        """,
        unsafe_allow_html=True,
    )
    col_a, col_b = st.columns(2)
    with col_a:
        title = st.text_input("Titre du rapport", value="Campagne Grippe & Prévention")
        campaign = st.selectbox("Année de campagne", options=bundle.available_filters["campaigns"], index=0)
        disease = st.selectbox("Maladie", options=bundle.available_filters["diseases"], index=0)
        age_bucket = st.selectbox("Tranche d'âge", options=bundle.available_filters["ages"], index=0)
    with col_b:
        subtitle = st.text_input("Sous-titre", value="Analyse des recours et de la couverture vaccinale nationale")
        geo_level = st.selectbox("Niveau géographique", options=bundle.available_filters["geo_levels"], index=0)
        default_region = st.selectbox("Région initiale", options=bundle.available_filters["regions"], index=0)
        primo = st.selectbox("Primo-vaccination", options=bundle.available_filters["primo"], index=0)

    filename_default = (
        f"das_dash_vaccinations_{campaign.replace(' ', '_').replace('/', '-')}.html"
        if campaign != "Toutes"
        else "das_dash_vaccinations.html"
    )
    output_filename = st.text_input("Nom du fichier", value=filename_default)
    st.markdown("</div>", unsafe_allow_html=True)
    return VaccinationExportConfig(
        template_id="vaccinations",
        title=title,
        subtitle=subtitle,
        campaign=campaign,
        disease=disease,
        age_bucket=age_bucket,
        primo_filter=primo,
        geographic_level=geo_level,
        default_region=default_region,
        output_filename=output_filename or "das_dash_vaccinations.html",
    )


def render_preview(template_registry) -> None:
    template = template_registry["vaccinations"]
    st.markdown(
        """
        <div class="dash-panel">
            <h2>4. Aperçu statique</h2>
            <p class="dash-caption">Aperçu de style uniquement, alimenté par des données synthétiques et non lié aux filtres courants.</p>
        """,
        unsafe_allow_html=True,
    )
    components.html(template.preview_builder(template, geojson_path=GEOJSON_PATH), height=940, scrolling=True)
    st.markdown("</div>", unsafe_allow_html=True)


def main() -> None:
    st.set_page_config(page_title="Das_dash", layout="wide", page_icon="📊")
    st.markdown(PAGE_CSS, unsafe_allow_html=True)
    st.markdown(
        """
        <div class="dash-hero">
            <h1>Das_dash</h1>
            <p>Pipeline Streamlit pour diagnostiquer un fichier Excel, configurer un template premium et exporter un HTML interactif.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown(
        """
        <div class="dash-panel">
            <h2>1. Source Excel</h2>
            <p class="dash-caption">Le fichier local est utilisé par défaut. Un upload utilisateur peut le remplacer pour la session en cours.</p>
        """,
        unsafe_allow_html=True,
    )
    uploaded = st.file_uploader("Remplacer la source locale", type=["xlsx", "xlsm"])
    use_code_region = st.toggle(
        "Code_region",
        value=True,
        help="Utilise strictement `Code_dash -> Label_groupe_dash` de `ref_tableau` pour mapper `Code caisse` vers la région.",
    )
    region_mapping_mode = "code_region" if use_code_region else "hybrid"
    if uploaded is None:
        source_name = DEFAULT_SOURCE.name
        source_bytes = DEFAULT_SOURCE.read_bytes()
    else:
        source_name = uploaded.name
        source_bytes = uploaded.getvalue()

    probe = load_bundle_cached(source_name, source_bytes, None, region_mapping_mode)
    selected_sheet = probe.selected_sheet
    if len(probe.sheet_names) > 1:
        selected_sheet = st.selectbox(
            "Feuille à utiliser",
            options=probe.sheet_names,
            index=probe.sheet_names.index(probe.selected_sheet),
        )
    st.markdown(
        (
            f"<div class='dash-note'><strong>Source active</strong><br>{source_name} / feuille "
            f"<strong>{selected_sheet}</strong><br>Mode région: <strong>{region_mapping_mode}</strong></div>"
        ),
        unsafe_allow_html=True,
    )
    st.markdown("</div>", unsafe_allow_html=True)

    bundle = load_bundle_cached(source_name, source_bytes, selected_sheet, region_mapping_mode)
    report = build_diagnostic_report(bundle)
    template_registry = build_template_registry()

    render_diagnostics(report)
    export_config = build_export_config(bundle)
    render_preview(template_registry)

    st.markdown(
        """
        <div class="dash-panel">
            <h2>5. Téléchargement</h2>
            <p class="dash-caption">Le fichier généré embarque les données filtrées, le GeoJSON France et les bibliothèques front via CDN.</p>
        """,
        unsafe_allow_html=True,
    )
    artifact = render_vaccinations_export(bundle, export_config, geojson_path=GEOJSON_PATH)
    st.markdown(
        f"<div class='dash-note'><strong>Export prêt</strong><br>{artifact.filename} / {artifact.metadata['record_count']} lignes intégrées / {artifact.metadata['region_count']} régions cartographiées</div>",
        unsafe_allow_html=True,
    )
    st.download_button(
        label="Télécharger le HTML Vaccinations",
        data=artifact.content,
        file_name=artifact.filename,
        mime="text/html",
    )
    st.markdown("</div>", unsafe_allow_html=True)


if __name__ == "__main__":
    main()
