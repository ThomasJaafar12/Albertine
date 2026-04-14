from __future__ import annotations

import io
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl

from .models import DiagnosticIssue, DiagnosticReport, WorkbookBundle

REQUIRED_COLUMNS = (
    "date_import",
    "nature_presta",
    "maladie",
    "code_caisse",
    "annee_campagne",
    "semaine_campagne",
    "code_age",
    "ald_nonald",
    "primo_nonprimo",
    "ext_nonext",
    "quantite",
)

CANONICAL_COLUMNS = {
    "date_import": "date_import",
    "nature_presta": "nature_presta",
    "maladie": "maladie",
    "code_caisse": "code_caisse",
    "annee_campagne": "annee_campagne",
    "semaine_campagne": "semaine_campagne",
    "code_age": "code_age",
    "ald_nonald": "ald_nonald",
    "primo_nonprimo": "primo_nonprimo",
    "ext_nonext": "ext_nonext",
    "quantite": "quantite",
}

FILTER_PLACEHOLDER_CODES = {
    "ald_nonald": {"0"},
    "ext_nonext": {"0"},
    "primo_nonprimo": {"0"},
}


@dataclass(frozen=True)
class StructuralAnomaly:
    title: str
    message: str


def _clean_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _normalize_caisse_key(value: Any) -> str:
    text = _clean_text(value)
    if not text:
        return ""
    return text.zfill(3) if text.isdigit() else text


def _canonicalize_header(value: str) -> str:
    normalized = re.sub(r"[^0-9a-zA-Z]+", "_", _clean_text(value).lower()).strip("_")
    return CANONICAL_COLUMNS.get(normalized, normalized)


def _parse_numeric(value: str) -> float | None:
    if value == "":
        return None
    try:
        return float(value.replace(",", "."))
    except ValueError:
        return None


def _parse_week_number(value: str) -> int | None:
    match = re.search(r"(\d+)", value)
    if not match:
        return None
    return int(match.group(1))


def _read_sheet_rows_from_workbook(workbook, sheet_name: str) -> tuple[list[str], list[dict[str, str]]]:
    worksheet = workbook[sheet_name]
    rows = worksheet.iter_rows(values_only=True)
    header_values = next(rows, None)
    if header_values is None:
        return [], []

    headers = [_clean_text(value) for value in header_values]
    while headers and headers[-1] == "":
        headers.pop()
    parsed_rows: list[dict[str, str]] = []
    for row in rows:
        row_values = [_clean_text(value) for value in row[: len(headers)]]
        if not any(value != "" for value in row_values):
            continue
        parsed_rows.append({headers[index]: row_values[index] if index < len(row_values) else "" for index in range(len(headers))})
    return headers, parsed_rows


def _load_source_rows(source_bytes: bytes, selected_sheet: str | None) -> tuple[tuple[str, ...], str, list[str], list[dict[str, str]]]:
    workbook = openpyxl.load_workbook(io.BytesIO(source_bytes), read_only=True, data_only=True)
    sheet_names = tuple(workbook.sheetnames)
    active_sheet = selected_sheet if selected_sheet in sheet_names else sheet_names[0]
    headers, rows = _read_sheet_rows_from_workbook(workbook, active_sheet)
    workbook.close()
    return sheet_names, active_sheet, headers, rows


def _load_reference_tables(dictionary_path: Path) -> dict[str, list[dict[str, str]]]:
    workbook = openpyxl.load_workbook(dictionary_path, read_only=True, data_only=True)
    reference_tables: dict[str, list[dict[str, str]]] = {}
    for sheet_name in workbook.sheetnames:
        headers, rows = _read_sheet_rows_from_workbook(workbook, sheet_name)
        normalized_rows: list[dict[str, str]] = []
        normalized_headers = [_canonicalize_header(header) for header in headers]
        for row in rows:
            normalized_row = {
                normalized_headers[index]: _clean_text(row.get(headers[index], ""))
                for index in range(len(headers))
            }
            normalized_rows.append(normalized_row)
        reference_tables[sheet_name] = normalized_rows
    workbook.close()
    return reference_tables


def _normalize_rows(raw_rows: list[dict[str, str]]) -> tuple[list[dict[str, str]], dict[str, str]]:
    if not raw_rows:
        return [], {}

    raw_headers = list(raw_rows[0].keys())
    rename_map: dict[str, str] = {}
    seen: dict[str, int] = {}
    for header in raw_headers:
        normalized = _canonicalize_header(header)
        seen[normalized] = seen.get(normalized, -1) + 1
        if seen[normalized]:
            normalized = f"{normalized}_{seen[normalized]}"
        rename_map[header] = normalized

    normalized_rows: list[dict[str, str]] = []
    for raw_row in raw_rows:
        normalized_row = {normalized: _clean_text(raw_row.get(original, "")) for original, normalized in rename_map.items()}
        for column in REQUIRED_COLUMNS:
            normalized_row.setdefault(column, "")
        normalized_rows.append(normalized_row)
    return normalized_rows, rename_map


def _code_map(rows: list[dict[str, str]], variable_name: str) -> dict[str, str]:
    return {
        row["code_dash"]: row["modalite"]
        for row in rows
        if row.get("nom_variable") == variable_name and row.get("code_dash")
    }


def _label_maps(
    reference_tables: dict[str, list[dict[str, str]]],
    region_mapping_mode: str = "hybrid",
) -> dict[str, dict[str, str]]:
    ref_tableau = reference_tables["ref_tableau"]
    ref_tab2 = reference_tables.get("ref_tab2", [])
    cpam_rows = [row for row in ref_tableau if row.get("nom_variable") == "CPAM"]
    etab_rows = [row for row in ref_tab2 if row.get("univers") == "ETAB"]

    code_to_cpam: dict[str, str] = {}
    code_to_region: dict[str, str] = {}

    for row in cpam_rows:
        code = _normalize_caisse_key(row.get("code_dash"))
        if not code:
            continue
        if row.get("modalite"):
            code_to_cpam[code] = row["modalite"]
        if row.get("label_groupe_dash"):
            code_to_region[code] = row["label_groupe_dash"]

    for row in etab_rows:
        code = _normalize_caisse_key(row.get("code_dash"))
        label_sas = _normalize_caisse_key(row.get("label_sas"))
        type_groupe = row.get("type_groupe")
        label = row.get("label_groupe_dash", "")

        if type_groupe == "CPAM":
            if label:
                if code:
                    code_to_cpam.setdefault(code, label)
                if label_sas:
                    code_to_cpam.setdefault(label_sas, label)
            elif label_sas:
                if code:
                    code_to_cpam.setdefault(code, label_sas)
                code_to_cpam.setdefault(label_sas, label_sas)

        if region_mapping_mode != "code_region" and type_groupe == "Region" and label:
            if code:
                code_to_region.setdefault(code, label)
            if label_sas:
                code_to_region.setdefault(label_sas, label)

    return {
        "nature_presta": _code_map(ref_tableau, "Nature_presta"),
        "maladie": _code_map(ref_tableau, "Maladie"),
        "code_age": _code_map(ref_tableau, "Tranche_age"),
        "ald_nonald": _code_map(ref_tableau, "ALD_NonALD"),
        "primo_nonprimo": _code_map(ref_tableau, "Primo_NonPrimo"),
        "ext_nonext": _code_map(ref_tableau, "Ext_NonExt"),
        "code_caisse_cpam": code_to_cpam,
        "code_caisse_region": code_to_region,
    }


def _detect_structural_anomalies(source_bytes: bytes, selected_sheet: str, header_count: int) -> list[StructuralAnomaly]:
    workbook = openpyxl.load_workbook(io.BytesIO(source_bytes), read_only=True, data_only=True)
    worksheet = workbook[selected_sheet]
    anomalies: list[StructuralAnomaly] = []

    extra_cells: list[tuple[int, int, Any, Any]] = []
    for row in worksheet.iter_rows(min_row=2, values_only=False):
        quantite_value = row[10].value if len(row) > 10 else None
        for cell in row[header_count:]:
            if cell.value not in (None, ""):
                extra_cells.append((cell.row, cell.column, cell.value, quantite_value))

    if extra_cells:
        divergences = [
            (row_index, value, reference)
            for row_index, _, value, reference in extra_cells
            if reference not in (None, "") and _clean_text(value) != _clean_text(reference)
        ]
        anomalies.append(
            StructuralAnomaly(
                title="Colonnes sans en-tête détectées",
                message=(
                    f"{len(extra_cells)} cellule(s) non vides se trouvent au-delà des {header_count} colonnes nommées. "
                    f"Exemple: colonne {openpyxl.utils.get_column_letter(extra_cells[0][1])} ligne {extra_cells[0][0]}."
                ),
            )
        )
        if divergences:
            row_index, value, reference = divergences[0]
            anomalies.append(
                StructuralAnomaly(
                    title="Valeur divergente dans la colonne fantôme",
                    message=(
                        f"La colonne additionnelle contient au moins une valeur différente de `Quantite`: ligne {row_index}, "
                        f"colonne fantôme={value}, quantite={reference}."
                    ),
                )
            )
    workbook.close()
    return anomalies


def _augment_rows(rows: list[dict[str, str]], label_maps: dict[str, dict[str, str]]) -> list[dict[str, Any]]:
    augmented: list[dict[str, Any]] = []
    for row in rows:
        current = dict(row)
        current["code_caisse"] = _normalize_caisse_key(current["code_caisse"])
        current["week_number"] = _parse_week_number(current["semaine_campagne"])
        current["week_label"] = f"S{current['week_number']:02d}" if current["week_number"] is not None else ""
        current["quantite_value"] = _parse_numeric(current["quantite"])
        current["nature_presta_label"] = label_maps["nature_presta"].get(current["nature_presta"], "")
        current["maladie_label"] = label_maps["maladie"].get(current["maladie"], "")
        current["age_label"] = label_maps["code_age"].get(current["code_age"], "")
        current["ald_label"] = label_maps["ald_nonald"].get(current["ald_nonald"], "")
        current["primo_label"] = label_maps["primo_nonprimo"].get(current["primo_nonprimo"], "")
        current["ext_label"] = label_maps["ext_nonext"].get(current["ext_nonext"], "")
        current["cpam_label"] = label_maps["code_caisse_cpam"].get(current["code_caisse"], "")
        current["region_label"] = label_maps["code_caisse_region"].get(current["code_caisse"], "")
        augmented.append(current)
    return augmented


def _unique_options(rows: list[dict[str, Any]], label_key: str, raw_key: str | None = None) -> list[str]:
    values: set[str] = set()
    for row in rows:
        label = _clean_text(row.get(label_key, ""))
        raw_value = _clean_text(row.get(raw_key, "")) if raw_key else ""
        if not label:
            continue
        if raw_key and raw_key in FILTER_PLACEHOLDER_CODES and raw_value in FILTER_PLACEHOLDER_CODES[raw_key]:
            continue
        values.add(label)
    return ["Toutes"] + sorted(values)


def _build_available_filters(rows: list[dict[str, Any]]) -> dict[str, list[str]]:
    campaigns = sorted({_clean_text(row.get("annee_campagne", "")) for row in rows if _clean_text(row.get("annee_campagne", ""))})
    regions = sorted({_clean_text(row.get("region_label", "")) for row in rows if _clean_text(row.get("region_label", ""))})
    return {
        "campaigns": ["Toutes"] + campaigns,
        "diseases": _unique_options(rows, "maladie_label", "maladie"),
        "ages": _unique_options(rows, "age_label", "code_age"),
        "primo": _unique_options(rows, "primo_label", "primo_nonprimo"),
        "regions": ["France entière"] + regions,
        "geo_levels": ["Région"],
    }


def load_workbook_bundle(
    source_name: str,
    source_bytes: bytes,
    dictionary_path: Path,
    selected_sheet: str | None = None,
    region_mapping_mode: str = "hybrid",
) -> WorkbookBundle:
    sheet_names, active_sheet, headers, raw_rows = _load_source_rows(source_bytes, selected_sheet)
    normalized_rows, header_map = _normalize_rows(raw_rows)
    reference_tables = _load_reference_tables(dictionary_path)
    label_maps = _label_maps(reference_tables, region_mapping_mode=region_mapping_mode)
    rows = _augment_rows(normalized_rows, label_maps)

    return WorkbookBundle(
        source_name=source_name,
        source_bytes=source_bytes,
        selected_sheet=active_sheet,
        sheet_names=sheet_names,
        raw_rows=raw_rows,
        rows=rows,
        reference_tables=reference_tables,
        metadata={
            "header_map": header_map,
            "region_mapping_mode": region_mapping_mode,
            "structural_anomalies": _detect_structural_anomalies(source_bytes, active_sheet, len(headers)),
        },
        available_filters=_build_available_filters(rows),
    )


def _series_match_rate(rows: list[dict[str, Any]], raw_key: str, label_key: str) -> float:
    populated = [row for row in rows if _clean_text(row.get(raw_key, ""))]
    if not populated:
        return 1.0
    matched = [row for row in populated if _clean_text(row.get(label_key, ""))]
    return len(matched) / len(populated)


def build_diagnostic_report(bundle: WorkbookBundle) -> DiagnosticReport:
    rows = bundle.rows
    available_columns = set(rows[0].keys()) if rows else set()
    required_columns = {column: column in available_columns for column in REQUIRED_COLUMNS}

    errors: list[DiagnosticIssue] = []
    warnings: list[DiagnosticIssue] = []

    missing_required = [column for column, present in required_columns.items() if not present]
    if missing_required:
        errors.append(
            DiagnosticIssue(
                level="error",
                title="Colonnes requises manquantes",
                message=", ".join(missing_required),
            )
        )

    row_count = len(rows)
    parse_rates = {
        "Quantité": (sum(1 for row in rows if row.get("quantite_value") is not None) / row_count) if row_count else 1.0,
        "Semaine": (sum(1 for row in rows if row.get("week_number") is not None) / row_count) if row_count else 1.0,
        "Campagne": (sum(1 for row in rows if _clean_text(row.get("annee_campagne", ""))) / row_count) if row_count else 1.0,
    }

    dictionary_match_rates = {
        "Prestation": _series_match_rate(rows, "nature_presta", "nature_presta_label"),
        "Maladie": _series_match_rate(rows, "maladie", "maladie_label"),
        "CPAM": _series_match_rate(rows, "code_caisse", "cpam_label"),
        "Région": _series_match_rate(rows, "code_caisse", "region_label"),
        "Âge": _series_match_rate(rows, "code_age", "age_label"),
        "Primo": _series_match_rate(rows, "primo_nonprimo", "primo_label"),
    }

    seen: set[tuple[str, ...]] = set()
    duplicate_rows = 0
    for row in rows:
        signature = tuple(_clean_text(row.get(column, "")) for column in REQUIRED_COLUMNS)
        if signature in seen:
            duplicate_rows += 1
        else:
            seen.add(signature)
    if duplicate_rows:
        warnings.append(
            DiagnosticIssue(
                level="warning",
                title="Doublons exacts",
                message=f"{duplicate_rows} ligne(s) possèdent exactement la même signature métier.",
            )
        )

    campaign_values = sorted({_clean_text(row.get("annee_campagne", "")) for row in rows if _clean_text(row.get("annee_campagne", ""))})
    has_single_year = any(re.fullmatch(r"\d{4}", value) for value in campaign_values)
    has_year_span = any(re.fullmatch(r"\d{4}-\d{4}", value) for value in campaign_values)
    if has_single_year and has_year_span:
        warnings.append(
            DiagnosticIssue(
                level="warning",
                title="Formats de campagne mixtes",
                message="Le fichier mélange des campagnes au format année simple et année glissante.",
            )
        )

    for anomaly in bundle.metadata["structural_anomalies"]:
        warnings.append(DiagnosticIssue(level="warning", title=anomaly.title, message=anomaly.message))

    if rows and all(_clean_text(row.get("ald_nonald", "")) in {"", "0"} for row in rows):
        warnings.append(
            DiagnosticIssue(
                level="warning",
                title="ALD non exploitable",
                message="Le champ ALD_NonALD ne contient que des valeurs de placeholder et ne sera pas proposé dans la configuration v1.",
            )
        )
    if rows and all(_clean_text(row.get("ext_nonext", "")) in {"", "0"} for row in rows):
        warnings.append(
            DiagnosticIssue(
                level="warning",
                title="Statut externe non exploitable",
                message="Le champ Ext_NonExt ne contient pas de segmentation actionnable pour v1.",
            )
        )

    available_dimensions = tuple(
        label
        for label, options in {
            "Campagne": bundle.available_filters["campaigns"],
            "Maladie": bundle.available_filters["diseases"],
            "Âge": bundle.available_filters["ages"],
            "Primo": bundle.available_filters["primo"],
            "Région": bundle.available_filters["regions"],
        }.items()
        if len(options) > 1
    )

    sample_rows = [
        {column: row.get(column, "") for column in REQUIRED_COLUMNS}
        for row in rows[:100]
    ]

    return DiagnosticReport(
        required_columns=required_columns,
        parse_rates=parse_rates,
        dictionary_match_rates=dictionary_match_rates,
        warnings=tuple(warnings),
        errors=tuple(errors),
        sample_rows=sample_rows,
        duplicate_rows=duplicate_rows,
        row_count=row_count,
        column_count=len(available_columns),
        available_dimensions=available_dimensions,
    )
