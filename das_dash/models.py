from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Callable


@dataclass(frozen=True)
class DiagnosticIssue:
    level: str
    title: str
    message: str


@dataclass(frozen=True)
class WorkbookBundle:
    source_name: str
    source_bytes: bytes
    selected_sheet: str
    sheet_names: tuple[str, ...]
    raw_rows: list[dict[str, Any]]
    rows: list[dict[str, Any]]
    reference_tables: dict[str, list[dict[str, Any]]]
    metadata: dict[str, Any]
    available_filters: dict[str, list[str]]


@dataclass(frozen=True)
class DiagnosticReport:
    required_columns: dict[str, bool]
    parse_rates: dict[str, float]
    dictionary_match_rates: dict[str, float]
    warnings: tuple[DiagnosticIssue, ...]
    errors: tuple[DiagnosticIssue, ...]
    sample_rows: list[dict[str, Any]]
    duplicate_rows: int
    row_count: int
    column_count: int
    available_dimensions: tuple[str, ...]


@dataclass(frozen=True)
class VaccinationExportConfig:
    template_id: str
    title: str
    subtitle: str
    campaign: str
    disease: str
    age_bucket: str
    primo_filter: str
    geographic_level: str
    default_region: str
    output_filename: str


@dataclass(frozen=True)
class ExportArtifact:
    filename: str
    content: bytes
    metadata: dict[str, Any] = field(default_factory=dict)


@dataclass(frozen=True)
class TemplateDefinition:
    id: str
    label: str
    renderer: Callable[..., ExportArtifact]
    preview_builder: Callable[..., str]
