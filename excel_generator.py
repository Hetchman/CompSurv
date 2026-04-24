"""
Excel Template Generator for CompSurv
Populates Kenyan survey compilation Excel templates with computed data.
"""

from __future__ import annotations

import copy
import math
import re
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import openpyxl

from compsurvey_calculations import Point, TraverseSegment, RayTraceResults, SurveyCalculator, PlacingPoint


class ExcelGenerator:
    """Populate Excel survey compilation templates."""

    def __init__(self) -> None:
        self.workbook: Optional[openpyxl.Workbook] = None

    def create_workbook(
        self,
        project_details: Dict,
        calculator: SurveyCalculator,
        results: RayTraceResults,
        boundary_points: List[str],
        template_path: Optional[str] = None,
        placing_pairs: Optional[List[Dict[str, str]]] = None,
    ) -> openpyxl.Workbook:
        """Load the template workbook and populate it with computed survey data."""
        template_path = template_path or self._default_template_path()
        if not template_path:
            raise FileNotFoundError("No template Excel file found in the workspace.")

        template_file = Path(template_path)
        if not template_file.exists():
            raise FileNotFoundError(f"Template Excel not found: {template_path}")

        self.workbook = openpyxl.load_workbook(template_file)

        # Populate sheets
        self._populate_index_sheet(project_details)
        self._populate_surveyors_report(project_details)
        self._populate_final_coordinates(results, calculator)
        self._populate_ray_trace_computation(calculator)
        self._populate_bearing_sheet(calculator)
        self._populate_theoretical_computations(calculator)
        self._populate_placing_data(results, calculator, placing_pairs)
        self._populate_areas_sheet(results, boundary_points, calculator, project_details)

        return self.workbook

    def save_workbook(self, filename: str) -> None:
        """Save the workbook to file."""
        if not self.workbook:
            raise ValueError("No workbook created. Call create_workbook() first.")
        self.workbook.save(filename)

    def _default_template_path(self) -> Optional[str]:
        candidates = [
            "Lease Renewal _ 209_1865.xlsx",
            "Nairobi Block 41_67 Revised.xlsx",
        ]
        for name in candidates:
            if Path(name).exists():
                return name
        return None

    @staticmethod
    def _normalize_sheet_name(name: str) -> str:
        return "".join(name.strip().lower().split())

    def _get_sheet(self, name: str) -> Optional[openpyxl.worksheet.worksheet.Worksheet]:
        if not self.workbook:
            return None
        normalized = self._normalize_sheet_name(name)
        for sheet_name in self.workbook.sheetnames:
            if self._normalize_sheet_name(sheet_name) == normalized:
                return self.workbook[sheet_name]
        return None

    @staticmethod
    def _find_row_with_value(sheet, text: str) -> Optional[int]:
        if not sheet:
            return None
        target = text.strip().lower()
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.strip().lower() == target:
                    return cell.row
        return None

    @staticmethod
    def _find_header_row(sheet, headers: List[str]) -> Optional[int]:
        if not sheet:
            return None
        normalized_headers = [h.strip().lower() for h in headers]
        for row in sheet.iter_rows():
            row_values = [str(cell.value).strip().lower() if cell.value is not None else "" for cell in row]
            if all(any(h == v for v in row_values) for h in normalized_headers):
                return row[0].row
        return None

    @staticmethod
    def _header_map(sheet, header_row: int) -> Dict[str, int]:
        header_map: Dict[str, int] = {}
        if not sheet or not header_row:
            return header_map
        for cell in sheet[header_row]:
            if isinstance(cell.value, str):
                header_map[cell.value.strip().lower()] = cell.column
        return header_map

    @staticmethod
    def _copy_row_style(sheet, source_row: int, target_row: int) -> None:
        sheet.row_dimensions[target_row].height = sheet.row_dimensions[source_row].height
        for col in range(1, sheet.max_column + 1):
            source = sheet.cell(row=source_row, column=col)
            target = sheet.cell(row=target_row, column=col)
            if source.has_style:
                target._style = copy.copy(source._style)
            target.number_format = source.number_format
            target.font = copy.copy(source.font)
            target.border = copy.copy(source.border)
            target.fill = copy.copy(source.fill)
            target.alignment = copy.copy(source.alignment)

    @staticmethod
    def _format_bearing_text(deg: int, minutes: int, seconds: float) -> str:
        return f"{int(deg)}° {int(minutes):02d}' {seconds:05.2f}''"

    @staticmethod
    def _find_first_data_row(sheet, col_index: int = 2) -> Optional[int]:
        if not sheet:
            return None
        for row in sheet.iter_rows():
            cell = row[col_index - 1]
            if isinstance(cell.value, str) and cell.value.strip():
                return cell.row
        return None

    def _populate_index_sheet(self, project_details: Dict) -> None:
        sheet = self._get_sheet("Index to Computation")
        if not sheet:
            return

        # Update project info if placeholders exist
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and "project" in cell.value.lower():
                    cell.value = f"Project: {project_details.get('project_name', '')}"
                if isinstance(cell.value, str) and "l.r." in cell.value.lower():
                    lr_number = project_details.get("lr_number", "")
                    cell.value = f"L.R. Number: {lr_number}"

    def _populate_surveyors_report(self, project_details: Dict) -> None:
        sheet = self._get_sheet("Surveyor's Report")
        if not sheet:
            return

        lr_number = project_details.get("lr_number", "")
        surveyor_name = project_details.get("surveyor_name", "")
        date_str = project_details.get("date", "")

        for row in sheet.iter_rows():
            for cell in row:
                if not isinstance(cell.value, str):
                    continue
                value = cell.value
                if "l.r." in value.lower():
                    cell.value = re.sub(r"L\.R\.?\s*No\.?\s*[^\s,;]+", f"L.R. No. {lr_number}", value)
                if "surveyor" in value.lower() and surveyor_name:
                    if "licensed" not in value.lower():
                        cell.value = f"Surveyor: {surveyor_name}"
                if "date" in value.lower() and date_str:
                    cell.value = f"Date: {date_str}"

    def _populate_final_coordinates(self, results: RayTraceResults, calculator: SurveyCalculator) -> None:
        sheet = self._get_sheet("Final coordinates list")
        if not sheet:
            return

        header_row = self._find_header_row(
            sheet,
            ["station", "y(northings)", "x(eastings)", "class of beacon", "description"],
        )
        if not header_row:
            return

        header_map = self._header_map(sheet, header_row)
        start_row = header_row + 1

        ordered_names: List[str] = []
        if calculator.traverse_segments:
            ordered_names.append(calculator.traverse_segments[0].from_point)
            ordered_names.extend(seg.to_point for seg in calculator.traverse_segments)
        else:
            ordered_names.extend(calculator.known_points.keys())

        # Preserve unique order
        seen = set()
        ordered_unique = [n for n in ordered_names if not (n in seen or seen.add(n))]

        # Add remaining points
        for name in results.final_coordinates.keys():
            if name not in ordered_unique:
                ordered_unique.append(name)
        for name in calculator.known_points.keys():
            if name not in ordered_unique:
                ordered_unique.append(name)
        for name in results.placing_points.keys():
            if name not in ordered_unique:
                ordered_unique.append(name)

        rows = []
        for name in ordered_unique:
            if name in results.final_coordinates:
                point = results.final_coordinates[name]
                rows.append(
                    {
                        "station": point.name,
                        "y(northings)": round(point.northing, 3),
                        "x(eastings)": round(point.easting, 3),
                        "class of beacon": point.point_type,
                        "description": point.description,
                    }
                )
            elif name in results.placing_points:
                placing = results.placing_points[name]
                rows.append(
                    {
                        "station": placing.name,
                        "y(northings)": round(placing.northing, 3),
                        "x(eastings)": round(placing.easting, 3),
                        "class of beacon": placing.point_type,
                        "description": placing.description,
                    }
                )

        required_rows = start_row + len(rows) - 1
        if required_rows > sheet.max_row:
            extra = required_rows - sheet.max_row
            sheet.insert_rows(sheet.max_row + 1, extra)
            for i in range(extra):
                self._copy_row_style(sheet, sheet.max_row - extra, sheet.max_row - extra + 1 + i)

        for i, row_data in enumerate(rows):
            row_idx = start_row + i
            sheet.cell(row=row_idx, column=header_map.get("station", 1)).value = row_data.get("station")
            sheet.cell(row=row_idx, column=header_map.get("y(northings)", 2)).value = row_data.get("y(northings)")
            sheet.cell(row=row_idx, column=header_map.get("x(eastings)", 3)).value = row_data.get("x(eastings)")
            sheet.cell(row=row_idx, column=header_map.get("class of beacon", 4)).value = row_data.get("class of beacon")
            sheet.cell(row=row_idx, column=header_map.get("description", 5)).value = row_data.get("description")

    def _populate_ray_trace_computation(self, calculator: SurveyCalculator) -> None:
        sheet = self._get_sheet("Ray-Trace Computation")
        if not sheet:
            return

        # Find the first bearing row by locating the degree symbol in column B
        start_station_row = None
        for row in sheet.iter_rows():
            cell = row[1]  # column B
            if isinstance(cell.value, str) and "°" in cell.value:
                start_station_row = cell.row - 1
                break

        if start_station_row is None:
            return

        for i, segment in enumerate(calculator.traverse_segments):
            station_row = start_station_row + i * 4
            bearing_row = station_row + 1
            distance_row = station_row + 2

            sheet.cell(row=station_row, column=2).value = segment.from_point
            sheet.cell(row=station_row, column=5).value = segment.to_point

            sheet.cell(row=bearing_row, column=1).value = segment.bearing_deg
            sheet.cell(row=bearing_row, column=3).value = segment.bearing_min
            sheet.cell(row=bearing_row, column=5).value = segment.bearing_sec

            sheet.cell(row=distance_row, column=1).value = segment.distance

        # Update known control points in the "By Datum" section
        by_datum_row = self._find_row_with_value(sheet, "By Datum")
        if by_datum_row:
            known_points = list(calculator.known_points.values())
            if len(known_points) >= 1:
                start_point = known_points[0]
                sheet.cell(row=by_datum_row, column=6).value = start_point.name
                sheet.cell(row=by_datum_row, column=7).value = start_point.northing
                sheet.cell(row=by_datum_row, column=8).value = start_point.easting
            if len(known_points) >= 2:
                end_point = known_points[1]
                sheet.cell(row=by_datum_row + 1, column=6).value = end_point.name
                sheet.cell(row=by_datum_row + 1, column=7).value = end_point.northing
                sheet.cell(row=by_datum_row + 1, column=8).value = end_point.easting

    def _populate_bearing_sheet(self, calculator: SurveyCalculator) -> None:
        sheet = self._get_sheet("Bearing Sheet")
        if not sheet:
            return

        header_row = self._find_header_row(sheet, ["station", "observed"])
        if not header_row:
            return

        station_cols = []
        observed_col = None
        for cell in sheet[header_row]:
            if isinstance(cell.value, str) and cell.value.strip().lower() == "station":
                station_cols.append(cell.column)
            if isinstance(cell.value, str) and cell.value.strip().lower() == "observed" and observed_col is None:
                observed_col = cell.column

        if not station_cols or observed_col is None:
            return

        start_row = None
        for row_idx in range(header_row + 1, sheet.max_row + 1):
            cell_value = sheet.cell(row=row_idx, column=station_cols[0]).value
            if isinstance(cell_value, str) and cell_value.strip():
                start_row = row_idx
                break
        if start_row is None:
            start_row = header_row + 1
        for i, segment in enumerate(calculator.traverse_segments):
            row_idx = start_row + i
            sheet.cell(row=row_idx, column=station_cols[0]).value = segment.from_point
            if len(station_cols) > 1:
                sheet.cell(row=row_idx, column=station_cols[1]).value = segment.to_point

            bearing_text = self._format_bearing_text(
                segment.bearing_deg,
                segment.bearing_min,
                segment.bearing_sec,
            )
            sheet.cell(row=row_idx, column=observed_col).value = bearing_text

    def _populate_theoretical_computations(self, calculator: SurveyCalculator) -> None:
        sheet = self._get_sheet("Theoretical computations")
        if not sheet:
            return

        header_row = self._find_header_row(sheet, ["from", "to", "bearing", "distance"])
        if not header_row:
            return

        header_map = self._header_map(sheet, header_row)
        start_row = header_row + 1

        if not calculator.known_points:
            return

        start_point = list(calculator.known_points.values())[0]
        current_n = start_point.northing
        current_e = start_point.easting

        for i, segment in enumerate(calculator.traverse_segments):
            row_idx = start_row + i
            bearing_decimal = calculator.dms_to_decimal(
                segment.bearing_deg, segment.bearing_min, segment.bearing_sec
            )
            bearing_rad = math.radians(bearing_decimal)
            delta_n = segment.distance * math.cos(bearing_rad)
            delta_e = segment.distance * math.sin(bearing_rad)
            current_n += delta_n
            current_e += delta_e

            sheet.cell(row=row_idx, column=header_map.get("from", 1)).value = segment.from_point
            sheet.cell(row=row_idx, column=header_map.get("to", 2)).value = segment.to_point
            sheet.cell(row=row_idx, column=header_map.get("bearing", 3)).value = self._format_bearing_text(
                segment.bearing_deg, segment.bearing_min, segment.bearing_sec
            )
            sheet.cell(row=row_idx, column=header_map.get("distance", 4)).value = segment.distance
            sheet.cell(row=row_idx, column=header_map.get("∆n", 5)).value = round(delta_n, 3)
            sheet.cell(row=row_idx, column=header_map.get("∆e", 6)).value = round(delta_e, 3)
            sheet.cell(row=row_idx, column=header_map.get("northing", 7)).value = round(current_n, 3)
            sheet.cell(row=row_idx, column=header_map.get("easting", 8)).value = round(current_e, 3)

    def _populate_placing_data(
        self,
        results: RayTraceResults,
        calculator: SurveyCalculator,
        placing_pairs: Optional[List[Dict[str, str]]] = None,
    ) -> None:
        sheet = self._get_sheet("Placing Data")
        if not sheet:
            return

        point_rows: List[int] = []
        for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row):
            cell = row[1]  # column B
            if isinstance(cell.value, str) and cell.value.strip():
                if cell.row >= 3 and "field" not in cell.value.lower():
                    point_rows.append(cell.row)

        if not point_rows:
            return

        # Clear existing point cells to avoid leaving template sample values
        for row_idx in point_rows:
            sheet.cell(row=row_idx, column=2).value = None
            sheet.cell(row=row_idx, column=3).value = None
            sheet.cell(row=row_idx, column=4).value = None

        point_lookup: Dict[str, Tuple[float, float]] = {}
        for name, point in results.final_coordinates.items():
            point_lookup[name] = (point.northing, point.easting)
        for name, placing in results.placing_points.items():
            point_lookup[name] = (placing.northing, placing.easting)
        for name, point in calculator.known_points.items():
            point_lookup.setdefault(name, (point.northing, point.easting))

        # If user provided placing pairs, fill by pair order
        if placing_pairs:
            pair_rows = []
            for i in range(0, len(point_rows) - 1, 2):
                pair_rows.append((point_rows[i], point_rows[i + 1]))

            for i, pair in enumerate(placing_pairs):
                if i >= len(pair_rows):
                    break
                from_row, to_row = pair_rows[i]
                from_name = pair.get("from_point", "")
                to_name = pair.get("to_point", "")

                if from_name:
                    sheet.cell(row=from_row, column=2).value = from_name
                    if from_name in point_lookup:
                        northing, easting = point_lookup[from_name]
                        sheet.cell(row=from_row, column=3).value = round(northing, 3)
                        sheet.cell(row=from_row, column=4).value = round(easting, 3)

                if to_name:
                    sheet.cell(row=to_row, column=2).value = to_name
                    if to_name in point_lookup:
                        northing, easting = point_lookup[to_name]
                        sheet.cell(row=to_row, column=3).value = round(northing, 3)
                        sheet.cell(row=to_row, column=4).value = round(easting, 3)
            return

        # Fallback: fill sequentially if no pairs provided
        ordered_points: List[Tuple[str, float, float]] = []
        for name, point in results.final_coordinates.items():
            ordered_points.append((name, point.northing, point.easting))
        for name, placing in results.placing_points.items():
            ordered_points.append((name, placing.northing, placing.easting))

        for i, (name, northing, easting) in enumerate(ordered_points):
            if i >= len(point_rows):
                break
            row_idx = point_rows[i]
            sheet.cell(row=row_idx, column=2).value = name
            sheet.cell(row=row_idx, column=3).value = round(northing, 3)
            sheet.cell(row=row_idx, column=4).value = round(easting, 3)

    def _populate_areas_sheet(
        self,
        results: RayTraceResults,
        boundary_points: List[str],
        calculator: SurveyCalculator,
        project_details: Dict,
    ) -> None:
        sheet = self._get_sheet("Areas")
        if not sheet:
            return

        # Update LR number line if present
        lr_number = project_details.get("lr_number", "")
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and "Area of L.R." in cell.value:
                    cell.value = f"Area of L.R. No. {lr_number}"

        if not boundary_points:
            return

        all_coords: Dict[str, Point] = results.final_coordinates.copy()
        for name, placing in results.placing_points.items():
            all_coords[name] = Point(
                name=placing.name,
                northing=placing.northing,
                easting=placing.easting,
                point_type=placing.point_type,
                description=placing.description,
            )

        start_row = 4
        for i, point_name in enumerate(boundary_points):
            if point_name not in all_coords:
                continue
            point = all_coords[point_name]
            row_idx = start_row + i
            sheet.cell(row=row_idx, column=1).value = point.name
            sheet.cell(row=row_idx, column=2).value = point.northing
            sheet.cell(row=row_idx, column=3).value = point.easting

        try:
            area_m2 = calculator.calculate_area(all_coords, boundary_points)
            area_ha = area_m2 / 10000
        except Exception:
            return

        # Update 2A, A, and Ha values if labels exist
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value == "2A =":
                    sheet.cell(row=cell.row, column=cell.column + 1).value = round(area_m2 * 2, 4)
                if cell.value == "A =":
                    sheet.cell(row=cell.row, column=cell.column + 1).value = round(area_m2, 4)
                if isinstance(cell.value, str) and "Ha" in cell.value:
                    sheet.cell(row=cell.row, column=cell.column - 1).value = round(area_ha, 4)


if __name__ == "__main__":
    from compsurvey_calculations import SurveyCalculator, Point, TraverseSegment, PlacingPoint

    calc = SurveyCalculator()
    calc.add_known_point(Point("1865S", -139886.140, -21829.672, "I.P.C Old", "F/R No. 172/127"))
    calc.add_known_point(Point("E7", -139805.13, -21799.36, "I.P. Old", "F/R No. 172/127"))

    segments = [
        TraverseSegment("1865S", "Bn1", 284, 54, 57, 19.088),
        TraverseSegment("Bn1", "Bn2", 28, 16, 43, 31.350),
        TraverseSegment("Bn2", "Bn3", 77, 33, 45, 48.749),
        TraverseSegment("Bn3", "Bn4", 323, 14, 36, 40.374),
        TraverseSegment("Bn4", "E7", 62, 13, 38, 11.960),
    ]
    for segment in segments:
        calc.add_traverse_segment(segment)

    placing_points = [
        PlacingPoint("Tr1", -139861.158, -21851.569, "Boundary", "From F/R plan"),
        PlacingPoint("Tr2", -139856.845, -21851.305, "Boundary", "From F/R plan"),
        PlacingPoint("K2a", -139813.369, -21802.170, "Boundary", "From F/R plan"),
        PlacingPoint("K2b", -139813.638, -21797.949, "Boundary", "From F/R plan"),
        PlacingPoint("K1", -139838.671, -21776.031, "Boundary", "From F/R plan"),
    ]
    for placing_point in placing_points:
        calc.add_placing_point(placing_point)

    results = calc.calculate_ray_trace_adjustment()

    project_details = {
        "project_name": "Lease Renewal Survey",
        "lr_number": "209/1865",
        "surveyor_name": "Test Surveyor",
        "date": "2026-04-08",
        "location": "Nairobi",
    }

    boundary_points = ["1865S", "Tr1", "Tr2", "K2a", "K2b", "K1"]

    generator = ExcelGenerator()
    workbook = generator.create_workbook(project_details, calc, results, boundary_points)
    generator.save_workbook("test_survey_compilation.xlsx")

    print("Excel file generated successfully!")
