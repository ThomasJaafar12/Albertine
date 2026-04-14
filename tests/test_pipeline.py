from __future__ import annotations

from pathlib import Path
import unittest

from das_dash.data import build_diagnostic_report, load_workbook_bundle
from das_dash.export import render_vaccinations_export
from das_dash.models import VaccinationExportConfig

BASE_DIR = Path(__file__).resolve().parents[1]
DEFAULT_SOURCE = BASE_DIR / "Data_source" / "vaccinations_data.xlsx"
DICTIONARY_SOURCE = BASE_DIR / "Data_source" / "dico_data.xlsm"
GEOJSON_PATH = BASE_DIR / "assets" / "france-regions.geojson"


class PipelineTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.bundle = load_workbook_bundle(
            source_name=DEFAULT_SOURCE.name,
            source_bytes=DEFAULT_SOURCE.read_bytes(),
            dictionary_path=DICTIONARY_SOURCE,
        )
        cls.bundle_code_region = load_workbook_bundle(
            source_name=DEFAULT_SOURCE.name,
            source_bytes=DEFAULT_SOURCE.read_bytes(),
            dictionary_path=DICTIONARY_SOURCE,
            region_mapping_mode="code_region",
        )

    def test_bundle_normalizes_expected_columns(self) -> None:
        self.assertIn("maladie", self.bundle.rows[0])
        self.assertIn("quantite_value", self.bundle.rows[0])
        self.assertEqual(self.bundle.selected_sheet, "24_25_26")
        self.assertEqual(self.bundle.rows[0]["maladie_label"], "Covid")

    def test_dictionary_fallback_maps_named_caisses(self) -> None:
        sample_row = next(row for row in self.bundle.rows if row["code_caisse"] == "CAMIEG")
        self.assertEqual(sample_row["cpam_label"], "CAMIEG")

    def test_code_region_mode_maps_region_from_ref_tableau(self) -> None:
        sample_row = next(row for row in self.bundle_code_region.rows if row["code_caisse"] == "011")
        self.assertEqual(sample_row["region_label"], "Auvergne-Rhône-Alpes")

    def test_diagnostics_detects_structural_anomaly(self) -> None:
        report = build_diagnostic_report(self.bundle)
        warning_titles = {warning.title for warning in report.warnings}
        self.assertIn("Colonnes sans en-tête détectées", warning_titles)
        self.assertIn("Valeur divergente dans la colonne fantôme", warning_titles)

    def test_export_renders_expected_html(self) -> None:
        artifact = render_vaccinations_export(
            bundle=self.bundle,
            config=VaccinationExportConfig(
                template_id="vaccinations",
                title="Titre test",
                subtitle="Sous-titre test",
                campaign="Toutes",
                disease="Toutes",
                age_bucket="Toutes",
                primo_filter="Toutes",
                geographic_level="Région",
                default_region="France entière",
                output_filename="test.html",
            ),
            geojson_path=GEOJSON_PATH,
        )
        content = artifact.content.decode("utf-8")
        self.assertIn("Titre test", content)
        self.assertIn("Campagne Grippe", content)
        self.assertIn("const appData =", content)
        self.assertIn("Taux de recours cumulé", content)
        self.assertIn("flyToBounds", content)
        self.assertIn("France entière", content)
        self.assertIn("filterBaseRecords", content)
        self.assertIn("filterRegionRecords", content)
        self.assertIn("getRecoursScale", content)
        self.assertIn("interpolateColor", content)
        self.assertIn("Math.log1p", content)


if __name__ == "__main__":
    unittest.main()
