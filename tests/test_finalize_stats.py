import tempfile
import unittest
from pathlib import Path

import openpyxl

from main import export_stats_report, finalize_stats, new_stats


class FinalizeStatsTest(unittest.TestCase):
    def test_summary_maps_count_matches_exported_maps(self) -> None:
        stats = new_stats()
        locations = {"1": {"id": "1", "point_geometry": None}}
        maps = [
            {"id": 1, "title": "Map 1", "text": "Text 1"},
            {"id": 2, "title": "Map 2", "text": "Text 2"},
            {"id": 3, "title": "Map 3", "text": "Text 3"},
        ]

        stats["maps"]["1"] = {
            "points": 1,
            "areas": 0,
            "reflexes": 0,
            "non_empty_reflexes": 0,
            "points_by_area": {},
            "locations_per_area": {},
        }
        stats["maps"]["3"] = {
            "points": 1,
            "areas": 0,
            "reflexes": 0,
            "non_empty_reflexes": 0,
            "points_by_area": {},
            "locations_per_area": {},
        }

        finalize_stats(locations, maps, {}, [], stats)

        self.assertEqual(stats["summary"]["maps"], 2)

    def test_summary_counts_missing_maps_geometry(self) -> None:
        stats = new_stats()
        locations = {
            "001": {"id": "001", "point_geometry": None},
            "002": {"id": "002", "point_geometry": None},
        }
        maps = [
            {"id": 51, "title": "Map 51", "text": "Text 51"},
            {"id": 67, "title": "Map 67", "text": "Text 67"},
        ]

        stats["missing_area_for_reflex"].extend(
            [
                {"sheet": "Karta št. 51", "row": 2, "map_id": 51, "location_id": "001"},
                {"sheet": "Karta št. 67", "row": 3, "map_id": 67, "location_id": "002"},
            ]
        )
        stats["missing_area_geometry_for_reflex"].append(
            {
                "sheet": "Karta št. 51",
                "row": 4,
                "map_id": 51,
                "location_id": "001",
                "area_id": "51_6",
            }
        )

        finalize_stats(locations, maps, {}, [], stats)

        self.assertEqual(stats["summary"]["missing_maps_geometry"], 2)
        self.assertEqual(len(stats["missing_maps_geometry"]), 2)

    def test_export_stats_report_includes_geometry_conflicts_sheet(self) -> None:
        stats = new_stats()
        stats["geometry_conflicts"].append(
            {
                "location_id": "001",
                "location_name": "Kranj",
                "map_id": 5,
                "file": "sample.geojson",
                "existing_geometry": {"type": "Point", "coordinates": [1.0, 2.0]},
                "new_geometry": {"type": "Point", "coordinates": [3.0, 4.0]},
            }
        )

        with tempfile.TemporaryDirectory() as tmpdir:
            output_path = Path(tmpdir) / "stats_report.xlsx"
            export_stats_report(stats, output_path)
            workbook = openpyxl.load_workbook(output_path, data_only=True)
            sheet = workbook["Geometry conflicts"]
            rows = list(sheet.iter_rows(values_only=True))

        self.assertEqual(
            rows[0],
            (
                "location_id",
                "location_name",
                "map_id",
                "source_file",
                "existing_geometry_type",
                "new_geometry_type",
                "existing_coordinates",
                "new_coordinates",
            ),
        )
        self.assertEqual(rows[1][0], "001")
        self.assertEqual(rows[1][1], "Kranj")
        self.assertEqual(rows[1][2], 5)
        self.assertEqual(rows[1][3], "sample.geojson")
        self.assertEqual(rows[1][4], "Point")

    def test_export_stats_report_includes_missing_map_files_sheet(self) -> None:
        stats = new_stats()
        stats["maps"]["51"] = {
            "points": 12,
            "areas": 0,
            "reflexes": 4,
            "non_empty_reflexes": 4,
            "points_by_area": {},
            "locations_per_area": {},
            "source_sheets": ["Karta št. 51"],
            "point_geojson_files": ["51_njiju_SJ.geojson"],
            "area_geojson_files": [],
        }
        stats["missing_maps_geometry"].append(
            {
                "map_id": 51,
                "missing_point_or_link_rows": 0,
                "missing_area_geometry_rows": 5,
                "location_ids": ["001"],
                "area_ids": ["51_6"],
                "source_sheets": ["Karta št. 51"],
            }
        )

        with tempfile.TemporaryDirectory() as tmpdir:
            output_path = Path(tmpdir) / "stats_report.xlsx"
            export_stats_report(stats, output_path)
            workbook = openpyxl.load_workbook(output_path, data_only=True)
            sheet = workbook["Missing map files"]
            rows = list(sheet.iter_rows(values_only=True))

        self.assertEqual(
            rows[0],
            ("map_id", "source_sheets", "point_geojson_file", "area_geojson_file"),
        )
        self.assertEqual(rows[1][0], 51)
        self.assertEqual(rows[1][1], '["Karta št. 51"]')
        self.assertEqual(rows[1][2], "51_njiju_SJ.geojson")
        self.assertEqual(rows[1][3], "MISSING")
        self.assertTrue(sheet["D2"].font.bold)
        self.assertEqual(sheet["D2"].value, "MISSING")

    def test_export_stats_report_includes_missing_maps_geometry_sheet(self) -> None:
        stats = new_stats()
        stats["missing_maps_geometry"].append(
            {
                "map_id": 51,
                "missing_point_or_link_rows": 2,
                "missing_area_geometry_rows": 1,
                "location_ids": ["001", "002"],
                "area_ids": ["51_6"],
                "source_sheets": ["Karta št. 51"],
            }
        )

        with tempfile.TemporaryDirectory() as tmpdir:
            output_path = Path(tmpdir) / "stats_report.xlsx"
            export_stats_report(stats, output_path)
            workbook = openpyxl.load_workbook(output_path, data_only=True)
            sheet = workbook["Missing maps geometry"]
            rows = list(sheet.iter_rows(values_only=True))

        self.assertEqual(
            rows[0],
            (
                "map_id",
                "missing_point_or_link_rows",
                "missing_area_geometry_rows",
                "location_ids",
                "area_ids",
                "source_sheets",
            ),
        )
        self.assertEqual(rows[1][0], 51)
        self.assertEqual(rows[1][1], 2)
        self.assertEqual(rows[1][2], 1)
        self.assertEqual(rows[1][3], '["001", "002"]')
        self.assertEqual(rows[1][4], '["51_6"]')
        self.assertEqual(rows[1][5], '["Karta št. 51"]')

    def test_export_stats_report_includes_missing_area_source_files(self) -> None:
        stats = new_stats()
        stats["missing_area_geometry"].append(
            {
                "area_id": "12_3",
                "locations": ["001", "002"],
                "source_files": ["points_a.geojson", "points_b.geojson"],
            }
        )

        with tempfile.TemporaryDirectory() as tmpdir:
            output_path = Path(tmpdir) / "stats_report.xlsx"
            export_stats_report(stats, output_path)
            workbook = openpyxl.load_workbook(output_path, data_only=True)
            sheet = workbook["Missing area details"]
            rows = list(sheet.iter_rows(values_only=True))

        self.assertEqual(rows[0], ("area_id", "map_id", "locations", "source_files"))
        self.assertEqual(rows[1][3], '["points_a.geojson", "points_b.geojson"]')

    def test_export_stats_report_includes_missing_area_files_sheet(self) -> None:
        stats = new_stats()
        stats["missing_area_geometry"].append(
            {
                "area_id": "51_6",
                "locations": ["001"],
                "source_files": ["51_njiju_SJ.geojson"],
            }
        )

        with tempfile.TemporaryDirectory() as tmpdir:
            output_path = Path(tmpdir) / "stats_report.xlsx"
            export_stats_report(stats, output_path)
            workbook = openpyxl.load_workbook(output_path, data_only=True)
            sheet = workbook["Missing area files"]
            rows = list(sheet.iter_rows(values_only=True))

        self.assertEqual(rows[0], ("map_id", "area_id", "reason"))
        self.assertEqual(rows[1][0], 51)
        self.assertEqual(rows[1][1], "51_6")
        self.assertEqual(
            rows[1][2], "No matching area geometry found in area GeoJSON files"
        )


if __name__ == "__main__":
    unittest.main()
