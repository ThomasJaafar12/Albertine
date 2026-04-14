from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from jinja2 import Environment, FileSystemLoader, select_autoescape

from .models import ExportArtifact, TemplateDefinition, VaccinationExportConfig, WorkbookBundle

ExportTemplateRegistry = dict[str, TemplateDefinition]


def _template_environment() -> Environment:
    templates_dir = Path(__file__).resolve().parent / "templates"
    return Environment(
        loader=FileSystemLoader(str(templates_dir)),
        autoescape=select_autoescape(("html", "xml")),
    )


def _matches_filter(row: dict[str, Any], config: VaccinationExportConfig) -> bool:
    if config.campaign != "Toutes" and row["campaign"] != config.campaign:
        return False
    if config.disease != "Toutes" and row["disease"] != config.disease:
        return False
    if config.age_bucket != "Toutes" and row["age"] != config.age_bucket:
        return False
    if config.primo_filter != "Toutes" and row["primo"] != config.primo_filter:
        return False
    return True


def _build_client_records(bundle: WorkbookBundle) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    for row in bundle.rows:
        week_number = row.get("week_number")
        quantity = row.get("quantite_value")
        if quantity is None:
            continue
        records.append(
            {
                "campaign": row.get("annee_campagne", ""),
                "disease": row.get("maladie_label") or row.get("maladie", ""),
                "age": row.get("age_label") or row.get("code_age", ""),
                "primo": row.get("primo_label") or "",
                "region": row.get("region_label") or "",
                "cpam": row.get("cpam_label") or "",
                "week": int(week_number) if isinstance(week_number, int) else None,
                "week_label": row.get("week_label") or "",
                "prestation": row.get("nature_presta_label") or row.get("nature_presta", ""),
                "prestation_code": row.get("nature_presta", ""),
                "quantity": float(quantity),
            }
        )
    return records


def _build_template_payload(
    bundle: WorkbookBundle,
    config: VaccinationExportConfig,
    geojson_path: Path,
    preview_mode: bool = False,
    preview_records: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    records = preview_records if preview_records is not None else _build_client_records(bundle)
    geojson = json.loads(geojson_path.read_text(encoding="utf-8"))

    campaigns = bundle.available_filters["campaigns"] if not preview_mode else ["Toutes", "2025-2026"]
    regions = bundle.available_filters["regions"] if not preview_mode else ["France entière", "Île-de-France", "Occitanie", "Nouvelle-Aquitaine"]
    diseases = bundle.available_filters["diseases"] if not preview_mode else ["Toutes", "Grippe", "Covid"]
    ages = bundle.available_filters["ages"] if not preview_mode else ["Toutes", "[18 - 64]", "[75 et +]"]
    primo_options = bundle.available_filters["primo"] if not preview_mode else ["Toutes", "Primo", "Non Primo"]

    initial_filtered_records = [record for record in records if _matches_filter(record, config)] if not preview_mode else records
    mapped_regions = sorted({feature["properties"]["nom"] for feature in geojson["features"]})
    mapped_record_regions = sorted({record["region"] for record in records if record["region"] in mapped_regions})

    return {
        "title": config.title,
        "subtitle": config.subtitle,
        "records": records,
        "geojson": geojson,
        "options": {
            "campaigns": campaigns,
            "regions": regions,
            "diseases": diseases,
            "ages": ages,
            "primo": primo_options,
        },
        "initial_state": {
            "campaign": config.campaign,
            "region": config.default_region,
            "disease": config.disease,
            "age": config.age_bucket,
            "primo": config.primo_filter,
        },
        "preview_mode": preview_mode,
        "synthetic_profession_distribution": {
            "labels": ["Pharmaciens", "Infirmiers", "Médecins"],
            "values": [45, 35, 20],
        },
        "metadata": {
            "record_count": len(records),
            "initial_record_count": len(initial_filtered_records),
            "region_count": len(mapped_record_regions),
        },
    }


def render_vaccinations_export(
    bundle: WorkbookBundle,
    config: VaccinationExportConfig,
    geojson_path: Path,
    preview_mode: bool = False,
    preview_records: list[dict[str, Any]] | None = None,
) -> ExportArtifact:
    env = _template_environment()
    template = env.get_template("vaccinations.html.j2")
    payload = _build_template_payload(
        bundle=bundle,
        config=config,
        geojson_path=geojson_path,
        preview_mode=preview_mode,
        preview_records=preview_records,
    )
    html = template.render(app_data=payload)
    return ExportArtifact(
        filename=config.output_filename,
        content=html.encode("utf-8"),
        metadata=payload["metadata"],
    )


def build_template_registry() -> ExportTemplateRegistry:
    from .preview import build_preview_html

    return {
        "vaccinations": TemplateDefinition(
            id="vaccinations",
            label="Vaccinations",
            renderer=render_vaccinations_export,
            preview_builder=build_preview_html,
        )
    }
