import argparse
import json
import math
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

from pua_converter import encode_pua

# Skripta pripravi 4 glavne izvoze:
# - locations.json
# - maps.json
# - areas.json
# - reflexes.json
#
# Dodatno pripravi še stats.json za preverjanje kakovosti agregacije.
#
# Pomembno: headerji v Excelu niso nujno v prvi vrstici.
# Zato jih skripta poišče sama glede na imena stolpcev.


LOCATION_SHEET = "Baza_Karta-mesto"
MAP_SHEET = "Baza_Karta-vprašanje"
CARD_SHEET_PREFIX = "Karta št."


REQUIRED_LOCATION_HEADERS = {
    "id": ["št.", "št", "ZŠ točke (točka id)", "točka id"],
    "old_name": ["Staro ime"],
    "new_name": ["Novo ime"],
    "grid_location": ["Mreža"],
}

REQUIRED_MAP_HEADERS = {
    "id": ["Št. karte (karta_id)", "karta_id"],
    "title": ["karta_naslov"],
    "text": ["Slovensko besedilo* (besedilo_tekst)", "besedilo_tekst"],
}

REQUIRED_REFLEX_HEADERS = {
    "location_id": ["ZŠ točke (točka id)", "točka id"],
    "map_id": ["Št. karte (karta_id)", "karta_id"],
    "reflex_text": ["Refleks"],
}


# -----------------------------------------------------------------------------
# Splošni helperji
# -----------------------------------------------------------------------------


def clean_value(value: Any) -> Any:
    """Vrne očiščeno vrednost ali None, če je prazna."""
    if value is None:
        return None

    if isinstance(value, float) and math.isnan(value):
        return None

    if isinstance(value, str):
        value = value.strip()
        return value if value else None

    return value


def normalize_location_id(value: Any) -> str | None:
    """
    Normalizira ID točke.

    Primeri:
    - 8 -> "008"
    - "8" -> "008"
    - "009" -> "009"
    - "9a" -> "009a"
    - "009a" -> "009a"
    """
    value = clean_value(value)

    if value is None:
        return None

    value = str(value).strip()

    if value.endswith(".0"):
        value = value[:-2]

    digits = ""
    suffix = ""

    for char in value:
        if char.isdigit() and suffix == "":
            digits += char
        else:
            suffix += char

    if digits:
        return f"{digits.zfill(3)}{suffix}"

    return value


def normalize_int(value: Any) -> int | None:
    value = clean_value(value)

    if value is None:
        return None

    try:
        return int(float(value))
    except (TypeError, ValueError):
        return None


def normalize_header(value: Any) -> str | None:
    value = clean_value(value)

    if value is None:
        return None

    return str(value).strip()


def load_geojson(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8") as file:
        return json.load(file)


def write_json(path: Path, data: Any) -> None:
    with path.open("w", encoding="utf-8") as file:
        json.dump(data, file, ensure_ascii=False, indent=2)
        file.write("\n")


def autosize_columns(worksheet: openpyxl.worksheet.worksheet.Worksheet) -> None:
    """Približno prilagodi širine stolpcev vsebini."""
    for column_cells in worksheet.columns:
        column_letter = column_cells[0].column_letter
        max_length = 0

        for cell in column_cells:
            if cell.value is not None:
                max_length = max(max_length, len(str(cell.value)))

        worksheet.column_dimensions[column_letter].width = min(
            max(max_length + 2, 10), 60
        )


def style_header_row(
    worksheet: openpyxl.worksheet.worksheet.Worksheet,
    row: int = 1,
) -> None:
    """Oblikuje glavo preglednice."""
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)

    for cell in worksheet[row]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True,
        )

    worksheet.freeze_panes = f"A{row + 1}"
    worksheet.auto_filter.ref = worksheet.dimensions


def write_table(
    worksheet: openpyxl.worksheet.worksheet.Worksheet,
    headers: list[str],
    rows: list[list[Any]],
) -> None:
    """Zapiše tabelo z glavo in osnovnim oblikovanjem."""
    worksheet.append(headers)

    for row in rows:
        worksheet.append(row)

    style_header_row(worksheet)
    autosize_columns(worksheet)

    for worksheet_row in worksheet.iter_rows():
        for cell in worksheet_row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)


def format_geometry_type(geometry: Any) -> str:
    if isinstance(geometry, dict):
        return str(geometry.get("type", ""))
    return ""


def format_geometry_coordinates(geometry: Any) -> str:
    if geometry is None:
        return ""

    if isinstance(geometry, dict):
        coordinates = geometry.get("coordinates")
        if coordinates is None:
            return json.dumps(geometry, ensure_ascii=False)
        return json.dumps(coordinates, ensure_ascii=False)

    return str(geometry)


def format_file_names(file_names: set[str]) -> str:
    if not file_names:
        return ""

    return "\n".join(sorted(file_names))


def mark_missing_file_cell(cell: openpyxl.cell.cell.Cell) -> None:
    cell.value = "MISSING"
    cell.font = Font(color="9C0006", bold=True)
    cell.fill = PatternFill("solid", fgColor="FFC7CE")


def export_stats_report(stats: dict[str, Any], output_path: Path) -> None:
    """Ustvari Excel poročilo stats_report.xlsx iz stats slovarja."""
    workbook = openpyxl.Workbook()

    summary_sheet = workbook.active
    summary_sheet.title = "Summary"
    summary_rows = [[key, value] for key, value in stats.get("summary", {}).items()]
    write_table(summary_sheet, ["metric", "value"], summary_rows)
    summary_sheet["A1"].fill = PatternFill("solid", fgColor="70AD47")
    summary_sheet["B1"].fill = PatternFill("solid", fgColor="70AD47")

    maps_sheet = workbook.create_sheet("Maps")
    map_rows: list[list[Any]] = []
    for map_id, map_stats in sorted(
        stats.get("maps", {}).items(), key=lambda item: int(item[0])
    ):
        reflexes = map_stats.get("reflexes", 0)
        non_empty_reflexes = map_stats.get("non_empty_reflexes", 0)
        map_rows.append(
            [
                int(map_id),
                map_stats.get("points", 0),
                map_stats.get("areas", 0),
                reflexes,
                non_empty_reflexes,
                reflexes - non_empty_reflexes,
                len(map_stats.get("locations_per_area", {})),
            ]
        )
    write_table(
        maps_sheet,
        [
            "map_id",
            "points_in_geojson",
            "areas_in_geojson",
            "reflexes_in_excel",
            "non_empty_reflexes",
            "empty_reflexes",
            "areas_with_locations",
        ],
        map_rows,
    )

    missing_maps_geometry_sheet = workbook.create_sheet("Missing maps geometry")
    missing_maps_geometry_rows: list[list[Any]] = []
    for item in sorted(
        stats.get("missing_maps_geometry", []), key=lambda row: int(row["map_id"])
    ):
        missing_maps_geometry_rows.append(
            [
                int(item.get("map_id")),
                item.get("missing_point_or_link_rows", 0),
                item.get("missing_area_geometry_rows", 0),
                json.dumps(item.get("location_ids", []), ensure_ascii=False),
                json.dumps(item.get("area_ids", []), ensure_ascii=False),
                json.dumps(item.get("source_sheets", []), ensure_ascii=False),
            ]
        )
    write_table(
        missing_maps_geometry_sheet,
        [
            "map_id",
            "missing_point_or_link_rows",
            "missing_area_geometry_rows",
            "location_ids",
            "area_ids",
            "source_sheets",
        ],
        missing_maps_geometry_rows,
    )

    missing_map_files_sheet = workbook.create_sheet("Missing map files")
    missing_map_files_rows: list[list[Any]] = []
    for item in sorted(
        stats.get("missing_maps_geometry", []), key=lambda row: int(row["map_id"])
    ):
        map_id = str(item.get("map_id"))
        map_stats = stats.get("maps", {}).get(map_id, {})
        missing_map_files_rows.append(
            [
                int(map_id),
                json.dumps(item.get("source_sheets", []), ensure_ascii=False),
                format_file_names(set(map_stats.get("point_geojson_files", []))),
                format_file_names(set(map_stats.get("area_geojson_files", []))),
            ]
        )
    write_table(
        missing_map_files_sheet,
        ["map_id", "source_sheets", "point_geojson_file", "area_geojson_file"],
        missing_map_files_rows,
    )

    for row_index, item in enumerate(stats.get("missing_maps_geometry", []), start=2):
        map_id = str(item.get("map_id"))
        map_stats = stats.get("maps", {}).get(map_id, {})

        if not map_stats.get("point_geojson_files"):
            mark_missing_file_cell(missing_map_files_sheet[f"C{row_index}"])

        if not map_stats.get("area_geojson_files"):
            mark_missing_file_cell(missing_map_files_sheet[f"D{row_index}"])

    areas_sheet = workbook.create_sheet("Areas")
    area_rows: list[list[Any]] = []
    for map_id, map_stats in sorted(
        stats.get("maps", {}).items(), key=lambda item: int(item[0])
    ):
        for area_id, location_count in sorted(
            map_stats.get("locations_per_area", {}).items()
        ):
            area_rows.append([int(map_id), area_id, location_count])
    write_table(areas_sheet, ["map_id", "area_id", "locations_count"], area_rows)

    missing_area_sheet = workbook.create_sheet("Missing area for reflex")
    missing_area_rows = [
        [
            item.get("sheet"),
            item.get("row"),
            item.get("map_id"),
            item.get("location_id"),
        ]
        for item in stats.get("missing_area_for_reflex", [])
    ]
    write_table(
        missing_area_sheet,
        ["sheet", "row", "map_id", "location_id"],
        missing_area_rows,
    )

    invalid_rows_sheet = workbook.create_sheet("Invalid rows")
    invalid_rows = [
        [
            item.get("sheet"),
            item.get("row"),
            item.get("location_id"),
            item.get("map_id"),
            item.get("reflex_text"),
        ]
        for item in stats.get("invalid_reflex_rows", [])
    ]
    write_table(
        invalid_rows_sheet,
        ["sheet", "row", "location_id", "map_id", "reflex_text"],
        invalid_rows,
    )

    geometry_conflicts_sheet = workbook.create_sheet("Geometry conflicts")
    geometry_conflict_rows: list[list[Any]] = []
    for item in stats.get("geometry_conflicts", []):
        geometry_conflict_rows.append(
            [
                item.get("location_id"),
                item.get("location_name"),
                item.get("map_id"),
                item.get("file"),
                format_geometry_type(item.get("existing_geometry")),
                format_geometry_type(item.get("new_geometry")),
                format_geometry_coordinates(item.get("existing_geometry")),
                format_geometry_coordinates(item.get("new_geometry")),
            ]
        )
    write_table(
        geometry_conflicts_sheet,
        [
            "location_id",
            "location_name",
            "map_id",
            "source_file",
            "existing_geometry_type",
            "new_geometry_type",
            "existing_coordinates",
            "new_coordinates",
        ],
        geometry_conflict_rows,
    )

    missing_area_details_sheet = workbook.create_sheet("Missing area details")
    missing_area_detail_rows: list[list[Any]] = []
    for item in stats.get("missing_area_geometry", []):
        area_id = item.get("area_id")
        map_id = None
        if area_id is not None:
            map_id = str(area_id).split("_", 1)[0]
        missing_area_detail_rows.append(
            [
                item.get("area_id"),
                map_id,
                json.dumps(item.get("locations", []), ensure_ascii=False),
                json.dumps(item.get("source_files", []), ensure_ascii=False),
            ]
        )
    write_table(
        missing_area_details_sheet,
        ["area_id", "map_id", "locations", "source_files"],
        missing_area_detail_rows,
    )

    missing_area_files_sheet = workbook.create_sheet("Missing area files")
    missing_area_files_rows: list[list[Any]] = []
    for item in stats.get("missing_area_geometry", []):
        area_id = item.get("area_id")
        if area_id is None:
            continue
        map_id = str(area_id).split("_", 1)[0]
        missing_area_files_rows.append(
            [
                int(map_id) if str(map_id).isdigit() else map_id,
                area_id,
                "No matching area geometry found in area GeoJSON files",
            ]
        )
    write_table(
        missing_area_files_sheet,
        ["map_id", "area_id", "reason"],
        missing_area_files_rows,
    )

    geojson_sheet = workbook.create_sheet("GeoJSON files")
    geojson_rows: list[list[Any]] = []
    for filename, file_stats in sorted(stats.get("geojson_point_files", {}).items()):
        geojson_rows.append(
            [
                filename,
                "points",
                file_stats.get("features"),
                file_stats.get("valid_points"),
            ]
        )
    for filename, file_stats in sorted(stats.get("geojson_area_files", {}).items()):
        geojson_rows.append(
            [
                filename,
                "areas",
                file_stats.get("features"),
                file_stats.get("valid_areas"),
            ]
        )
    write_table(
        geojson_sheet,
        ["file", "type", "features", "valid_features"],
        geojson_rows,
    )

    headers_sheet = workbook.create_sheet("Excel headers")
    header_rows = [
        [
            sheet_name,
            sheet_stats.get("header_row"),
            json.dumps(sheet_stats.get("columns", {}), ensure_ascii=False),
        ]
        for sheet_name, sheet_stats in sorted(stats.get("excel_headers", {}).items())
    ]
    write_table(headers_sheet, ["sheet", "header_row", "columns"], header_rows)

    workbook.save(output_path)


# -----------------------------------------------------------------------------
# Excel helperji
# -----------------------------------------------------------------------------


def find_header_row(
    worksheet: openpyxl.worksheet.worksheet.Worksheet,
    required_headers: dict[str, list[str]],
    max_scan_rows: int = 20,
) -> tuple[int, dict[str, int]]:
    """
    Poišče header vrstico in vrne:
    - številko vrstice headerja
    - mapiranje logičnih imen stolpcev v Excel stolpce

    Headerji v tej datoteki niso vedno v prvi vrstici:
    - Baza_Karta-mesto: header je v 1. vrstici
    - Baza_Karta-vprašanje: header je v 2. vrstici
    - Karta št. # zavihki: header je običajno v 5. vrstici
    """
    max_row = min(worksheet.max_row, max_scan_rows)

    for row_index in range(1, max_row + 1):
        row_values = list(
            worksheet.iter_rows(
                min_row=row_index,
                max_row=row_index,
                values_only=True,
            )
        )[0]

        header_to_column = {
            normalize_header(value): column_index
            for column_index, value in enumerate(row_values, start=1)
            if normalize_header(value) is not None
        }

        resolved_columns: dict[str, int] = {}

        for logical_name, possible_headers in required_headers.items():
            for possible_header in possible_headers:
                if possible_header in header_to_column:
                    resolved_columns[logical_name] = header_to_column[possible_header]
                    break

        if len(resolved_columns) == len(required_headers):
            return row_index, resolved_columns

    raise ValueError(
        f"Header row not found in sheet '{worksheet.title}'. "
        f"Expected headers: {required_headers}"
    )


def read_cell(row: tuple[Any, ...], column_index: int) -> Any:
    zero_based_index = column_index - 1

    if zero_based_index >= len(row):
        return None

    return row[zero_based_index]


# -----------------------------------------------------------------------------
# Branje osnovnih entitet iz Excela
# -----------------------------------------------------------------------------


def read_locations_from_excel(
    workbook: openpyxl.Workbook, stats: dict[str, Any]
) -> dict[str, dict[str, Any]]:
    worksheet = workbook[LOCATION_SHEET]
    header_row, columns = find_header_row(worksheet, REQUIRED_LOCATION_HEADERS)

    stats["excel_headers"][LOCATION_SHEET] = {
        "header_row": header_row,
        "columns": columns,
    }

    locations: dict[str, dict[str, Any]] = {}

    for row in worksheet.iter_rows(min_row=header_row + 1, values_only=True):
        location_id = normalize_location_id(read_cell(row, columns["id"]))

        if not location_id:
            continue

        old_name = clean_value(read_cell(row, columns["old_name"]))
        new_name = clean_value(read_cell(row, columns["new_name"]))
        grid_location = clean_value(read_cell(row, columns["grid_location"]))

        # Preskoči morebitne prazne ali pomožne vrstice.
        if not old_name and not new_name:
            continue

        locations[location_id] = {
            "id": location_id,
            "old_name": old_name,
            "new_name": new_name,
            "point_geometry": None,
            "grid_location": grid_location,
        }

    return locations


def read_maps_from_excel(
    workbook: openpyxl.Workbook, stats: dict[str, Any]
) -> list[dict[str, Any]]:
    worksheet = workbook[MAP_SHEET]
    header_row, columns = find_header_row(worksheet, REQUIRED_MAP_HEADERS)

    stats["excel_headers"][MAP_SHEET] = {
        "header_row": header_row,
        "columns": columns,
    }

    maps: list[dict[str, Any]] = []
    seen_map_ids: set[int] = set()

    for row in worksheet.iter_rows(min_row=header_row + 1, values_only=True):
        map_id = normalize_int(read_cell(row, columns["id"]))

        if map_id is None or map_id in seen_map_ids:
            continue

        title = clean_value(read_cell(row, columns["title"]))
        text = clean_value(read_cell(row, columns["text"]))

        if not title and not text:
            continue

        maps.append(
            {
                "id": map_id,
                "title": title,
                "text": text,
            }
        )

        seen_map_ids.add(map_id)

    return maps


# -----------------------------------------------------------------------------
# Branje in agregacija GeoJSON datotek
# -----------------------------------------------------------------------------


def collect_point_data(
    geojson_dir: Path,
    locations: dict[str, dict[str, Any]],
    stats: dict[str, Any],
) -> tuple[dict[tuple[int, str], str], dict[str, set[str]]]:
    """
    Prebere vse *_SJ.json in *_SJ.geojson datoteke.

    Vrne lookup:
    (map_id, location_id) -> composed_area_id, npr. (4, "008") -> "4_3"
    """
    point_area_lookup: dict[tuple[int, str], str] = {}
    source_files_by_area: dict[str, set[str]] = defaultdict(set)

    point_paths = sorted(geojson_dir.glob("*_SJ.json")) + sorted(
        geojson_dir.glob("*_SJ.geojson")
    )

    for path in point_paths:
        data = load_geojson(path)
        features = data.get("features", [])
        file_point_count = 0

        for feature in features:
            properties = feature.get("properties", {})
            geometry = feature.get("geometry")

            location_id = normalize_location_id(properties.get("ID"))
            map_id = normalize_int(properties.get("karta_ID"))
            original_area_id = normalize_int(properties.get("obm_ID"))

            if not location_id:
                continue

            file_point_count += 1

            if location_id not in locations:
                locations[location_id] = {
                    "id": location_id,
                    "old_name": clean_value(properties.get("Ime_kraja")),
                    "new_name": None,
                    "point_geometry": geometry,
                    "grid_location": None,
                }
                stats["locations_created_from_geojson"].append(location_id)
            else:
                existing_geometry = locations[location_id].get("point_geometry")

                if existing_geometry is None:
                    locations[location_id]["point_geometry"] = geometry
                elif geometry is not None and existing_geometry != geometry:
                    stats["geometry_conflicts"].append(
                        {
                            "location_id": location_id,
                            "location_name": clean_value(properties.get("Ime_kraja")),
                            "map_id": map_id,
                            "file": path.name,
                            "existing_geometry": existing_geometry,
                            "new_geometry": geometry,
                        }
                    )

            # karta_ID = 0 ali obm_ID = 0 pomeni, da točka za to karto nima področja.
            if (
                map_id is None
                or original_area_id is None
                or map_id == 0
                or original_area_id == 0
            ):
                continue

            composed_area_id = f"{map_id}_{original_area_id}"
            point_area_lookup[(map_id, location_id)] = composed_area_id
            source_files_by_area[composed_area_id].add(path.name)

            map_stats = stats["maps"].setdefault(str(map_id), new_map_stats())
            map_stats["points"] += 1
            map_stats["points_by_area"][composed_area_id] += 1
            map_stats["point_geojson_files"].add(path.name)
            map_stats["point_geojson_files"].add(path.name)

        stats["geojson_point_files"][path.name] = {
            "features": len(features),
            "valid_points": file_point_count,
        }

    return point_area_lookup, source_files_by_area


def collect_area_data(
    geojson_dir: Path,
    point_area_lookup: dict[tuple[int, str], str],
    source_files_by_area: dict[str, set[str]],
    stats: dict[str, Any],
) -> dict[str, dict[str, Any]]:
    """Prebere vse področne *.json in *.geojson datoteke ter jih poveže s točkami."""
    areas: dict[str, dict[str, Any]] = {}

    locations_by_area: dict[str, list[str]] = defaultdict(list)

    for (_map_id, location_id), composed_area_id in point_area_lookup.items():
        locations_by_area[composed_area_id].append(location_id)

    area_paths = sorted(geojson_dir.glob("*.json")) + sorted(
        geojson_dir.glob("*.geojson")
    )

    for path in area_paths:
        if path.name.endswith("_SJ.json") or path.name.endswith("_SJ.geojson"):
            continue

        data = load_geojson(path)
        features = data.get("features", [])
        file_area_count = 0

        for feature in features:
            properties = feature.get("properties", {})

            map_id = normalize_int(properties.get("karta_ID"))
            original_area_id = normalize_int(properties.get("obm_ID"))

            if (
                map_id is None
                or original_area_id is None
                or map_id == 0
                or original_area_id == 0
            ):
                continue

            composed_area_id = f"{map_id}_{original_area_id}"
            location_ids = sorted(set(locations_by_area.get(composed_area_id, [])))

            if composed_area_id in areas:
                stats["duplicate_areas"].append(
                    {
                        "area_id": composed_area_id,
                        "file": path.name,
                    }
                )

            areas[composed_area_id] = {
                "id": composed_area_id,
                "map_id": map_id,
                # area_id ohrani originalni obm_ID iz GeoJSON.
                # Sestavljeni ključ za povezovanje je v polju id.
                "geometry": feature.get("geometry"),
                "locations": location_ids,
            }

            file_area_count += 1

            map_stats = stats["maps"].setdefault(str(map_id), new_map_stats())
            map_stats["areas"] += 1
            map_stats["locations_per_area"][composed_area_id] = len(location_ids)
            map_stats["area_geojson_files"].add(path.name)

        stats["geojson_area_files"][path.name] = {
            "features": len(features),
            "valid_areas": file_area_count,
        }

    # Preveri, ali obstajajo povezave točka -> področje brez ustreznega poligona.
    for composed_area_id, location_ids in locations_by_area.items():
        if composed_area_id not in areas:
            stats["missing_area_geometry"].append(
                {
                    "area_id": composed_area_id,
                    "locations": sorted(set(location_ids)),
                    "source_files": sorted(
                        source_files_by_area.get(composed_area_id, set())
                    ),
                }
            )

    return areas


# -----------------------------------------------------------------------------
# Refleksi iz zavihkov Karta št. #
# -----------------------------------------------------------------------------


def read_reflexes_from_excel(
    workbook: openpyxl.Workbook,
    point_area_lookup: dict[tuple[int, str], str],
    areas: dict[str, dict[str, Any]],
    stats: dict[str, Any],
) -> list[dict[str, Any]]:
    reflexes: list[dict[str, Any]] = []
    reflex_counter: Counter[str] = Counter()

    for sheet_name in workbook.sheetnames:
        if not sheet_name.startswith(CARD_SHEET_PREFIX):
            continue

        worksheet = workbook[sheet_name]
        header_row, columns = find_header_row(worksheet, REQUIRED_REFLEX_HEADERS)

        stats["excel_headers"][sheet_name] = {
            "header_row": header_row,
            "columns": columns,
        }

        rows_read = 0
        rows_exported = 0

        for row_index, row in enumerate(
            worksheet.iter_rows(min_row=header_row + 1, values_only=True),
            start=header_row + 1,
        ):
            location_id = normalize_location_id(read_cell(row, columns["location_id"]))
            map_id = normalize_int(read_cell(row, columns["map_id"]))
            reflex_text = clean_value(read_cell(row, columns["reflex_text"]))

            if location_id is None and map_id is None and reflex_text is None:
                continue

            rows_read += 1
            map_stats = None
            if map_id is not None:
                map_stats = stats["maps"].setdefault(str(map_id), new_map_stats())
                map_stats["source_sheets"].add(sheet_name)

            if location_id is None or map_id is None:
                stats["invalid_reflex_rows"].append(
                    {
                        "sheet": sheet_name,
                        "row": row_index,
                        "location_id": location_id,
                        "map_id": map_id,
                        "reflex_text": reflex_text,
                    }
                )
                continue

            composed_area_id = point_area_lookup.get((map_id, location_id))
            map_stats = stats["maps"].setdefault(str(map_id), new_map_stats())
            map_stats["source_sheets"].add(sheet_name)

            if composed_area_id is None:
                stats["missing_area_for_reflex"].append(
                    {
                        "sheet": sheet_name,
                        "row": row_index,
                        "map_id": map_id,
                        "location_id": location_id,
                    }
                )
            elif composed_area_id not in areas:
                stats["missing_area_geometry_for_reflex"].append(
                    {
                        "sheet": sheet_name,
                        "row": row_index,
                        "map_id": map_id,
                        "location_id": location_id,
                        "area_id": composed_area_id,
                    }
                )

            # Na isti karti je lahko več refleksov za isto točko.
            # Zato ID ne sme biti samo "map_location".
            base_id = f"{map_id}_{ location_id}"
            reflex_counter[base_id] += 1
            reflex_id = f"{base_id}_{reflex_counter[base_id]:03d}"

            reflexes.append(
                {
                    "id": reflex_id,
                    "map_id": map_id,
                    "location_id": location_id,
                    # To je referenca na Areas.id, npr. "4_3".
                    # Originalni obm_ID ostane shranjen v Areas.area_id.
                    "area_id": composed_area_id,
                    "reflex_text": reflex_text,
                    "reflex_encoded": (
                        encode_pua(reflex_text)
                        if reflex_text is not None
                        else None
                    ),
                }
            )

            rows_exported += 1

            assert map_stats is not None
            map_stats["reflexes"] += 1
            if reflex_text:
                map_stats["non_empty_reflexes"] += 1

        stats["reflex_sheets"][sheet_name] = {
            "rows_read": rows_read,
            "rows_exported": rows_exported,
        }

    return reflexes


# -----------------------------------------------------------------------------
# Statistika in validacija
# -----------------------------------------------------------------------------


def new_map_stats() -> dict[str, Any]:
    return {
        "points": 0,
        "areas": 0,
        "reflexes": 0,
        "non_empty_reflexes": 0,
        "points_by_area": defaultdict(int),
        "locations_per_area": {},
        "source_sheets": set(),
        "point_geojson_files": set(),
        "area_geojson_files": set(),
    }


def new_stats() -> dict[str, Any]:
    return {
        "excel_headers": {},
        "maps": {},
        "geojson_point_files": {},
        "geojson_area_files": {},
        "reflex_sheets": {},
        "locations_created_from_geojson": [],
        "geometry_conflicts": [],
        "duplicate_areas": [],
        "missing_point_geometry": [],
        "missing_area_geometry": [],
        "missing_area_for_reflex": [],
        "missing_area_geometry_for_reflex": [],
        "missing_maps_geometry": [],
        "invalid_reflex_rows": [],
        "summary": {},
    }


def finalize_stats(
    locations: dict[str, dict[str, Any]],
    maps: list[dict[str, Any]],
    areas: dict[str, dict[str, Any]],
    reflexes: list[dict[str, Any]],
    stats: dict[str, Any],
) -> None:
    for location_id, location in locations.items():
        if location.get("point_geometry") is None:
            stats["missing_point_geometry"].append(location_id)

    for map_id, map_stats in stats["maps"].items():
        map_stats["points_by_area"] = dict(map_stats["points_by_area"])
        map_stats["source_sheets"] = sorted(map_stats.get("source_sheets", set()))
        map_stats["point_geojson_files"] = sorted(
            map_stats.get("point_geojson_files", set())
        )
        map_stats["area_geojson_files"] = sorted(
            map_stats.get("area_geojson_files", set())
        )

    missing_maps_geometry: dict[str, dict[str, Any]] = {}

    def ensure_missing_map_entry(map_id: int | None) -> dict[str, Any] | None:
        if map_id is None:
            return None

        map_key = str(map_id)
        entry = missing_maps_geometry.setdefault(
            map_key,
            {
                "map_id": map_id,
                "missing_point_or_link_rows": 0,
                "missing_area_geometry_rows": 0,
                "location_ids": set(),
                "area_ids": set(),
                "source_sheets": set(),
            },
        )
        return entry

    for item in stats["missing_area_for_reflex"]:
        entry = ensure_missing_map_entry(item.get("map_id"))
        if entry is None:
            continue
        entry["missing_point_or_link_rows"] += 1
        location_id = item.get("location_id")
        if location_id is not None:
            entry["location_ids"].add(location_id)
        sheet_name = item.get("sheet")
        if sheet_name is not None:
            entry["source_sheets"].add(sheet_name)

    for item in stats["missing_area_geometry_for_reflex"]:
        entry = ensure_missing_map_entry(item.get("map_id"))
        if entry is None:
            continue
        entry["missing_area_geometry_rows"] += 1
        location_id = item.get("location_id")
        if location_id is not None:
            entry["location_ids"].add(location_id)
        area_id = item.get("area_id")
        if area_id is not None:
            entry["area_ids"].add(area_id)
        sheet_name = item.get("sheet")
        if sheet_name is not None:
            entry["source_sheets"].add(sheet_name)

    stats["missing_maps_geometry"] = [
        {
            "map_id": entry["map_id"],
            "missing_point_or_link_rows": entry["missing_point_or_link_rows"],
            "missing_area_geometry_rows": entry["missing_area_geometry_rows"],
            "location_ids": sorted(entry["location_ids"]),
            "area_ids": sorted(entry["area_ids"]),
            "source_sheets": sorted(entry["source_sheets"]),
        }
        for entry in sorted(
            missing_maps_geometry.values(), key=lambda item: item["map_id"]
        )
    ]

    stats["summary"] = {
        "locations": len(locations),
        "maps": len(stats["maps"]),
        "areas": len(areas),
        "reflexes": len(reflexes),
        "locations_without_point_geometry": len(stats["missing_point_geometry"]),
        "geometry_conflicts": len(stats["geometry_conflicts"]),
        "missing_area_geometry": len(stats["missing_area_geometry"]),
        "missing_maps_geometry": len(stats["missing_maps_geometry"]),
        "missing_area_for_reflex": len(stats["missing_area_for_reflex"]),
        "invalid_reflex_rows": len(stats["invalid_reflex_rows"]),
    }


# -----------------------------------------------------------------------------
# Glavna funkcija
# -----------------------------------------------------------------------------


def export_atlas_data(
    excel_path: Path, geojson_dir: Path, output_dir: Path
) -> dict[str, Any]:
    excel_path = Path(excel_path)
    geojson_dir = Path(geojson_dir)
    output_dir = Path(output_dir)

    if not excel_path.exists():
        raise FileNotFoundError(f"Excel file not found: {excel_path}")

    if not geojson_dir.exists():
        raise FileNotFoundError(f"GeoJSON directory not found: {geojson_dir}")

    output_dir.mkdir(parents=True, exist_ok=True)

    stats = new_stats()

    workbook = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)

    locations = read_locations_from_excel(workbook, stats)
    maps = read_maps_from_excel(workbook, stats)

    point_area_lookup, source_files_by_area = collect_point_data(
        geojson_dir, locations, stats
    )
    areas = collect_area_data(
        geojson_dir, point_area_lookup, source_files_by_area, stats
    )
    reflexes = read_reflexes_from_excel(workbook, point_area_lookup, areas, stats)

    finalize_stats(locations, maps, areas, reflexes, stats)

    output_data = {
        "locations.json": sorted(locations.values(), key=lambda item: item["id"]),
        "maps.json": sorted(maps, key=lambda item: item["id"]),
        "areas.json": sorted(areas.values(), key=lambda item: item["id"]),
        "reflexes.json": reflexes,
        "stats.json": stats,
    }

    for filename, data in output_data.items():
        write_json(output_dir / filename, data)

    export_stats_report(stats, output_dir / "stats_report.xlsx")

    return output_data


def run(
    excel_path: Path = Path("Refleksi po krajih_tabela.xlsx"),
    geojson_dir: Path = Path("geojson"),
    output_dir: Path = Path("export"),
) -> dict[str, Any]:
    """
    Priročna funkcija za uporabo v VS Code Interactive Window / Jupyterju.

    Primer:
        from main import run
        output = run()
    """
    return export_atlas_data(
        excel_path=excel_path,
        geojson_dir=geojson_dir,
        output_dir=output_dir,
    )


def parse_args(args: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Agregacija podatkov za digitalni Atlas dvojine."
    )

    parser.add_argument(
        "--excel",
        type=Path,
        default=Path("Refleksi po krajih_tabela.xlsx"),
        help="Pot do Excel datoteke.",
    )
    parser.add_argument(
        "--geojson-dir",
        type=Path,
        default=Path("geojson"),
        help="Mapa z GeoJSON datotekami. Vsebuje *.json, *.geojson, *_SJ.json in *_SJ.geojson.",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("export"),
        help="Mapa za izvoz JSON datotek.",
    )

    return parser.parse_args(args)


def main(args: list[str] | None = None) -> None:
    parsed_args = parse_args(args)
    output_data = export_atlas_data(
        parsed_args.excel,
        parsed_args.geojson_dir,
        parsed_args.output_dir,
    )

    stats = output_data["stats.json"]
    summary = stats["summary"]

    print("Izvoz končan.")
    print(f"Locations: {summary['locations']}")
    print(f"Maps: {summary['maps']}")
    print(f"Areas: {summary['areas']}")
    print(f"Reflexes: {summary['reflexes']}")
    print(f"Stats: {parsed_args.output_dir / 'stats.json'}")
    print(f"Stats report: {parsed_args.output_dir / 'stats_report.xlsx'}")


if __name__ == "__main__":
    main()
