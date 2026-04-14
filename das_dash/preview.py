from __future__ import annotations

from pathlib import Path

from .export import render_vaccinations_export
from .models import TemplateDefinition, VaccinationExportConfig, WorkbookBundle


def _preview_records() -> list[dict[str, object]]:
    rows: list[dict[str, object]] = []
    weekly_pairs = [
        ("Île-de-France", [310000, 275000, 180000, 92000], [25000, 48000, 101000, 136000]),
        ("Occitanie", [180000, 155000, 120000, 85000], [12000, 23000, 44000, 69000]),
        ("Nouvelle-Aquitaine", [170000, 143000, 118000, 74000], [9000, 21000, 38500, 58000]),
    ]
    for region, invitations, reimbursements in weekly_pairs:
        for week_index, invitation in enumerate(invitations, start=2):
            disease = "Covid" if week_index % 2 == 0 else "Grippe"
            age = "[18 - 64]" if week_index % 2 == 0 else "[75 et +]"
            primo = "Primo" if week_index % 2 == 0 else "Non Primo"
            rows.append(
                {
                    "campaign": "2025-2026",
                    "disease": disease,
                    "age": age,
                    "primo": primo,
                    "region": region,
                    "cpam": f"CPAM {region}",
                    "week": week_index,
                    "week_label": f"S{week_index:02d}",
                    "prestation": "Invitation",
                    "prestation_code": "INV",
                    "quantity": float(invitation),
                }
            )
            rows.append(
                {
                    "campaign": "2025-2026",
                    "disease": disease,
                    "age": age,
                    "primo": primo,
                    "region": region,
                    "cpam": f"CPAM {region}",
                    "week": week_index,
                    "week_label": f"S{week_index:02d}",
                    "prestation": "Vaccin",
                    "prestation_code": "VACREMB",
                    "quantity": float(reimbursements[week_index - 2]),
                }
            )
    return rows


def build_preview_html(template: TemplateDefinition, geojson_path: Path) -> str:
    preview_bundle = WorkbookBundle(
        source_name="preview.xlsx",
        source_bytes=b"",
        selected_sheet="preview",
        sheet_names=("preview",),
        raw_rows=[],
        rows=[],
        reference_tables={},
        metadata={},
        available_filters={
            "campaigns": ["Toutes", "2025-2026"],
            "diseases": ["Toutes", "Grippe", "Covid"],
            "ages": ["Toutes", "[18 - 64]", "[75 et +]"],
            "primo": ["Toutes", "Primo", "Non Primo"],
            "regions": ["France entière", "Île-de-France", "Occitanie", "Nouvelle-Aquitaine"],
            "geo_levels": ["Région"],
        },
    )
    config = VaccinationExportConfig(
        template_id="vaccinations",
        title="Campagne Grippe & Prévention",
        subtitle="Aperçu synthétique figé pour validation visuelle",
        campaign="Toutes",
        disease="Toutes",
        age_bucket="Toutes",
        primo_filter="Toutes",
        geographic_level="Région",
        default_region="France entière",
        output_filename="preview.html",
    )
    artifact = render_vaccinations_export(
        bundle=preview_bundle,
        config=config,
        geojson_path=geojson_path,
        preview_mode=True,
        preview_records=_preview_records(),
    )
    return artifact.content.decode("utf-8")
