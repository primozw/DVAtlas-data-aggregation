import unittest

from main import finalize_stats, new_stats


class FinalizeStatsTest(unittest.TestCase):
    def test_summary_maps_count_matches_exported_maps(self) -> None:
        stats = new_stats()
        places = {"1": {"id": "1", "point_geometry": None}}
        maps = [
            {"id": 1, "title": "Map 1", "text": "Text 1"},
            {"id": 2, "title": "Map 2", "text": "Text 2"},
            {"id": 3, "title": "Map 3", "text": "Text 3"},
        ]

        stats["maps"]["1"] = {
            "points": 1,
            "areas": 0,
            "reflections": 0,
            "non_empty_reflections": 0,
            "points_by_area": {},
            "places_per_area": {},
        }
        stats["maps"]["3"] = {
            "points": 1,
            "areas": 0,
            "reflections": 0,
            "non_empty_reflections": 0,
            "points_by_area": {},
            "places_per_area": {},
        }

        finalize_stats(places, maps, {}, [], stats)

        self.assertEqual(stats["summary"]["maps"], 2)


if __name__ == "__main__":
    unittest.main()
