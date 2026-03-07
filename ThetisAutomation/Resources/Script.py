# -*- coding: utf-8 -*-
"""
Generate THETIS XML directly from Sheet1 raw log using command-line inputs
and also create Sheet3 for reference.
"""

from __future__ import annotations

import argparse
import json
import math
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
import xml.etree.ElementTree as ET

from openpyxl import load_workbook


MAX_VOYAGES_PER_FILE = 40


@dataclass
class FuelSpec:
    name: str
    rob_col: int
    bunker_col: int
    thetis_code: str


@dataclass
class Config:
    input_excel: str
    sheet_name: str
    output_folder: str
    output_base_name: str
    ship_imo: str
    ship_type: str

    cargo_field_code: str = ""
    passenger_cargo_field_code: str = ""
    cargo_mass_field_code: str = ""

    col_date: int = 2
    col_time: int = 3
    col_voyage_id: int = 4
    col_status: int = 7
    col_departure_port: int = 8
    col_arrival_port: int = 9
    col_voyage_type: int = 10
    col_cargo_carried: int = 12
    col_passengers: Optional[int] = None
    col_distance: int = 29

    fuels: Tuple[FuelSpec, ...] = ()


def normalize_voyage_type(value: Any) -> str:
    if value is None:
        return ""
    s = str(value).strip().upper()
    s = s.replace("_", " ")
    while "  " in s:
        s = s.replace("  ", " ")
    return s


def normalize_status(value: Any) -> str:
    if value is None:
        return ""
    s = str(value).replace("\xa0", " ").strip().lower()
    while "  " in s:
        s = s.replace("  ", " ")
    return s


def cell_to_str(value: Any) -> str:
    return "" if value is None else str(value).strip()


def to_float(value: Any) -> Optional[float]:
    if value is None:
        return None
    s = str(value).strip()
    if s == "":
        return None
    s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def normalize_numeric(value: Any) -> float:
    result = to_float(value)
    return 0.0 if result is None else result


def excel_date_time_to_python(date_val: Any, time_val: Any):
    import datetime as dt

    if date_val is None or str(date_val).strip() == "":
        return None

    if isinstance(date_val, dt.datetime):
        d = date_val.date()
    elif isinstance(date_val, dt.date):
        d = date_val
    else:
        raw = str(date_val).strip().replace(".", "/").replace("-", "/")
        d = None
        for fmt in ("%d/%m/%Y", "%d/%m/%y", "%Y/%m/%d"):
            try:
                d = dt.datetime.strptime(raw, fmt).date()
                break
            except ValueError:
                pass
        if d is None:
            return None

    if time_val is None or str(time_val).strip() == "":
        t = dt.time(0, 0, 0)
    elif isinstance(time_val, dt.datetime):
        t = time_val.time().replace(microsecond=0)
    elif isinstance(time_val, dt.time):
        t = time_val.replace(microsecond=0)
    else:
        raw = str(time_val).strip().replace(".", ":")
        t = None
        for fmt in ("%H:%M:%S", "%H:%M"):
            try:
                t = dt.datetime.strptime(raw, fmt).time()
                break
            except ValueError:
                pass
        if t is None:
            return None

    return dt.datetime.combine(d, t)


def format_thetis_datetime(date_val: Any, time_val: Any) -> str:
    dt_val = excel_date_time_to_python(date_val, time_val)
    if dt_val is None:
        return ""
    return dt_val.strftime("%d-%m-%Y %H:%M:%S")


def format_decimal(value: Any) -> str:
    return f"{normalize_numeric(value):.2f}"


def get_country_code_from_port(port_code: str) -> str:
    port_code = port_code.strip()
    return port_code[:2].upper() if len(port_code) >= 2 else ""


def is_ro_pax(ship_type: str) -> bool:
    s = ship_type.strip().upper().replace(" ", "").replace("-", "")
    return s == "ROPAX"


def build_vba_style_xml(root: ET.Element) -> str:
    lines = ['<?xml version="1.0" encoding="utf-8"?>']
    ship_imo = root.attrib.get("shipImoNumber", "")
    lines.append(f'<voyageEmissions shipImoNumber="{ship_imo}">')
    lines.append("")

    for voyage in root.findall("voyageEmission"):
        lines.append("    <voyageEmission>")

        for tag in [
            "departurePortName",
            "arrivalPortName",
            "atd",
            "ata",
            "timeAtSeaNavigation",
            "timeAtSeaAnchorage",
            "distanceTravelNavigation",
        ]:
            child = voyage.find(tag)
            if child is not None and child.text is not None:
                lines.append(f"        <{tag}>{child.text}</{tag}>")

        lines.append("")

        for tag in [
            "departureCountryCode",
            "departurePortCode",
            "arrivalCountryCode",
            "arrivalPortCode",
        ]:
            child = voyage.find(tag)
            if child is not None and child.text is not None:
                lines.append(f"        <{tag}>{child.text}</{tag}>")

        lines.append("")

        emissions_list = voyage.findall("emissions")
        for emissions in emissions_list:
            lines.append("        <emissions>")
            for tag in [
                "amount",
                "measuringUnitCode",
                "fuelTypeCode",
                "reportTypeConsumption",
                "diffCriterionCode",
            ]:
                child = emissions.find(tag)
                if child is not None and child.text is not None:
                    lines.append(f"            <{tag}>{child.text}</{tag}>")
            lines.append("        </emissions>")
            lines.append("")

        cargo_blocks = voyage.findall("voyageCargoAndTransportWork")
        for cargo in cargo_blocks:
            lines.append("        <voyageCargoAndTransportWork>")
            for tag in ["cargoValue", "cargoFieldCode", "ballast"]:
                child = cargo.find(tag)
                if child is not None and child.text is not None:
                    lines.append(f"            <{tag}>{child.text}</{tag}>")
            lines.append("        </voyageCargoAndTransportWork>")
            lines.append("")

        lines.append("    </voyageEmission>")
        lines.append("")

    lines.append("</voyageEmissions>")
    return "\n".join(lines)


def read_sheet_rows(config: Config) -> List[Dict[str, Any]]:
    wb = load_workbook(config.input_excel, data_only=True)
    if config.sheet_name not in wb.sheetnames:
        raise ValueError(f"Sheet '{config.sheet_name}' not found in workbook.")

    ws = wb[config.sheet_name]
    rows: List[Dict[str, Any]] = []

    for r in range(2, ws.max_row + 1):
        rows.append({
            "excel_row": r,
            "date": ws.cell(r, config.col_date).value,
            "time": ws.cell(r, config.col_time).value,
            "voyage_id": ws.cell(r, config.col_voyage_id).value,
            "status": ws.cell(r, config.col_status).value,
            "departure_port": ws.cell(r, config.col_departure_port).value,
            "arrival_port": ws.cell(r, config.col_arrival_port).value,
            "voyage_type": ws.cell(r, config.col_voyage_type).value,
            "cargo_carried": ws.cell(r, config.col_cargo_carried).value,
            "passengers": ws.cell(r, config.col_passengers).value if config.col_passengers else None,
            "distance": ws.cell(r, config.col_distance).value,
            "fuel_data": {
                fuel.name: {
                    "rob": ws.cell(r, fuel.rob_col).value,
                    "bunker": ws.cell(r, fuel.bunker_col).value,
                    "thetis_code": fuel.thetis_code,
                }
                for fuel in config.fuels
            }
        })

    return rows


def detect_voyages(rows: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    voyages: List[Dict[str, Any]] = []
    i = 0
    n = len(rows)

    while i < n:
        status = normalize_status(rows[i]["status"])
        if status == "departure":
            dep_idx = i
            arr_idx = None

            for j in range(i + 1, n):
                if normalize_status(rows[j]["status"]) == "arrival":
                    arr_idx = j
                    break

            if arr_idx is not None:
                voyages.append({
                    "dep_idx": dep_idx,
                    "arr_idx": arr_idx,
                    "rows": rows[dep_idx:arr_idx + 1],
                })
                i = arr_idx + 1
                continue
        i += 1

    return voyages


def calculate_anchorage_hours(voyage_rows: List[Dict[str, Any]]) -> float:
    total_hours = 0.0
    anch_start = None

    for row in voyage_rows:
        s = normalize_status(row["status"])

        if s == "anchorage start":
            anch_start = excel_date_time_to_python(row["date"], row["time"])

        elif s == "anchorage end" and anch_start is not None:
            anch_end = excel_date_time_to_python(row["date"], row["time"])
            if anch_end is not None and anch_end >= anch_start:
                total_hours += (anch_end - anch_start).total_seconds() / 3600.0
            anch_start = None

    return total_hours


def calculate_distance(voyage_rows: List[Dict[str, Any]]) -> float:
    return round(sum(normalize_numeric(row["distance"]) for row in voyage_rows), 6)


def calculate_fuel_consumption(voyage_rows: List[Dict[str, Any]], config: Config) -> Dict[str, float]:
    dep_row = voyage_rows[0]
    arr_row = voyage_rows[-1]
    output: Dict[str, float] = {}

    for fuel in config.fuels:
        dep_rob = normalize_numeric(dep_row["fuel_data"][fuel.name]["rob"])
        arr_rob = normalize_numeric(arr_row["fuel_data"][fuel.name]["rob"])
        bunker_sum = sum(normalize_numeric(row["fuel_data"][fuel.name]["bunker"]) for row in voyage_rows[1:])
        consumption = (dep_rob - arr_rob) + bunker_sum
        output[fuel.name] = round(consumption, 6)

    return output


def build_internal_voyage_summary(voyages: List[Dict[str, Any]], config: Config) -> List[Dict[str, Any]]:
    summaries: List[Dict[str, Any]] = []
    voyage_no = 1

    for voyage in voyages:
        dep_row = voyage["rows"][0]
        arr_row = voyage["rows"][-1]

        dep_dt = excel_date_time_to_python(dep_row["date"], dep_row["time"])
        arr_dt = excel_date_time_to_python(arr_row["date"], arr_row["time"])

        if dep_dt is None or arr_dt is None:
            continue

        anch_hours = calculate_anchorage_hours(voyage["rows"])
        total_hours = (arr_dt - dep_dt).total_seconds() / 3600.0
        voyage_hours = total_hours - anch_hours

        departure = cell_to_str(dep_row["departure_port"])
        arrival = cell_to_str(arr_row["arrival_port"]) or cell_to_str(dep_row["arrival_port"])

        if not departure or not arrival:
            continue

        voyage_type = normalize_voyage_type(dep_row["voyage_type"])     

        summary = {
            "voyage_no": voyage_no,
            "departure": departure,
            "arrival": arrival,
            "voyage_type": voyage_type,
            "departure_date": dep_row["date"],
            "departure_time": dep_row["time"],
            "arrival_date": arr_row["date"],
            "arrival_time": arr_row["time"],
            "time_at_anchorage": round(anch_hours, 6),
            "time_at_voyage": round(voyage_hours, 6),
            "distance": calculate_distance(voyage["rows"]),
            "cargo_carried": normalize_numeric(dep_row["cargo_carried"]),
            "passengers": normalize_numeric(dep_row["passengers"]) if config.col_passengers else None,
            "fuel_consumption": calculate_fuel_consumption(voyage["rows"], config),
        }
        summaries.append(summary)
        voyage_no += 1

    return summaries


def add_text(parent: ET.Element, tag: str, text: Optional[str]) -> Optional[ET.Element]:
    if text is None or str(text).strip() == "":
        return None
    elem = ET.SubElement(parent, tag)
    elem.text = str(text)
    return elem


def build_voyage_emission_xml(summary: Dict[str, Any], config: Config) -> ET.Element:
    dep_port = summary["departure"]
    arr_port = summary["arrival"]
    dep_country = get_country_code_from_port(dep_port)
    arr_country = get_country_code_from_port(arr_port)
    atd = format_thetis_datetime(summary["departure_date"], summary["departure_time"])
    ata = format_thetis_datetime(summary["arrival_date"], summary["arrival_time"])

    cargo_num = normalize_numeric(summary["cargo_carried"])
    diff_criterion = "FREIGHT_TRANSPORT" if cargo_num > 0 else "ON_BALLAST"

    voyage_emission = ET.Element("voyageEmission")

    add_text(voyage_emission, "departurePortName", dep_port)
    add_text(voyage_emission, "arrivalPortName", arr_port)
    add_text(voyage_emission, "atd", atd)
    add_text(voyage_emission, "ata", ata)

    if not math.isclose(summary["time_at_voyage"], 0.0, abs_tol=1e-9):
        add_text(voyage_emission, "timeAtSeaNavigation", format_decimal(summary["time_at_voyage"]))

    add_text(voyage_emission, "timeAtSeaAnchorage", format_decimal(summary["time_at_anchorage"]))

    if not math.isclose(summary["distance"], 0.0, abs_tol=1e-9):
        add_text(voyage_emission, "distanceTravelNavigation", format_decimal(summary["distance"]))

    add_text(voyage_emission, "departureCountryCode", dep_country)
    add_text(voyage_emission, "departurePortCode", dep_port)
    add_text(voyage_emission, "arrivalCountryCode", arr_country)
    add_text(voyage_emission, "arrivalPortCode", arr_port)

    for fuel in config.fuels:
        value = summary["fuel_consumption"].get(fuel.name, 0.0)
        if math.isclose(value, 0.0, abs_tol=1e-9):
            continue

        emissions = ET.SubElement(voyage_emission, "emissions")
        add_text(emissions, "amount", format_decimal(value))
        add_text(emissions, "measuringUnitCode", "M_TONNES")
        add_text(emissions, "fuelTypeCode", fuel.thetis_code)
        add_text(emissions, "reportTypeConsumption", "true")

        if is_ro_pax(config.ship_type):
            add_text(emissions, "diffCriterionCode", diff_criterion)

    if is_ro_pax(config.ship_type):
        passengers = summary["passengers"] if summary["passengers"] is not None else 0.0

        vc1 = ET.SubElement(voyage_emission, "voyageCargoAndTransportWork")
        add_text(vc1, "cargoValue", format_decimal(passengers))
        add_text(vc1, "cargoFieldCode", config.passenger_cargo_field_code)
        add_text(vc1, "ballast", "false")

        vc2 = ET.SubElement(voyage_emission, "voyageCargoAndTransportWork")
        add_text(vc2, "cargoValue", format_decimal(cargo_num))
        add_text(vc2, "cargoFieldCode", config.cargo_mass_field_code)
        add_text(vc2, "ballast", "false")
    else:
        vc = ET.SubElement(voyage_emission, "voyageCargoAndTransportWork")
        add_text(vc, "cargoValue", format_decimal(cargo_num))
        add_text(vc, "cargoFieldCode", config.cargo_field_code)
        add_text(vc, "ballast", "false")

    return voyage_emission


def write_sheet3(config: Config, summaries: List[Dict[str, Any]]) -> str:
    output_dir = Path(config.output_folder)
    output_dir.mkdir(parents=True, exist_ok=True)

    wb = load_workbook(config.input_excel)

    if "Sheet3" in wb.sheetnames:
        ws = wb["Sheet3"]
        wb.remove(ws)

    ws3 = wb.create_sheet("Sheet3")

    headers = [
        "Voyage No",
        "Departure",
        "Arrival",
        "Voyage Type",
        "Departure Date",
        "Departure Time",
        "Arrival Date",
        "Arrival Time",
        "Time at Anchorage (hrs)",
        "Time at Voyage (hrs)",
        "Distance",
    ]

    for fuel in config.fuels:
        headers.append(f"{fuel.name} Consumption")

    headers.append("Cargo Carried")

    if is_ro_pax(config.ship_type):
        headers.append("No. of Passengers")

    for c, header in enumerate(headers, start=1):
        ws3.cell(1, c).value = header

    row_no = 2
    for summary in summaries:
        col = 1
        ws3.cell(row_no, col).value = summary["voyage_no"]; col += 1
        ws3.cell(row_no, col).value = summary["departure"]; col += 1
        ws3.cell(row_no, col).value = summary["arrival"]; col += 1
        ws3.cell(row_no, col).value = summary["voyage_type"]; col += 1
        ws3.cell(row_no, col).value = summary["departure_date"]; col += 1
        ws3.cell(row_no, col).value = summary["departure_time"]; col += 1
        ws3.cell(row_no, col).value = summary["arrival_date"]; col += 1
        ws3.cell(row_no, col).value = summary["arrival_time"]; col += 1
        ws3.cell(row_no, col).value = summary["time_at_anchorage"]; col += 1
        ws3.cell(row_no, col).value = summary["time_at_voyage"]; col += 1
        ws3.cell(row_no, col).value = summary["distance"]; col += 1

        for fuel in config.fuels:
            ws3.cell(row_no, col).value = summary["fuel_consumption"].get(fuel.name, 0.0)
            col += 1

        ws3.cell(row_no, col).value = summary["cargo_carried"]; col += 1

        if is_ro_pax(config.ship_type):
            ws3.cell(row_no, col).value = summary["passengers"]

        row_no += 1

    processed_excel_path = output_dir / f"{Path(config.input_excel).stem}_with_sheet3.xlsx"
    wb.save(processed_excel_path)
    return str(processed_excel_path)


def write_xml_files(summaries: List[Dict[str, Any]], config: Config) -> List[str]:
    output_dir = Path(config.output_folder)
    output_dir.mkdir(parents=True, exist_ok=True)

    generated_files: List[str] = []

    xml_summaries = [
        s for s in summaries
        if s["voyage_type"].replace(" ", "") != "NONEU-NONEU"
    ]

    if not xml_summaries:
        return generated_files

    file_index = 1
    for start in range(0, len(xml_summaries), MAX_VOYAGES_PER_FILE):
        chunk = xml_summaries[start:start + MAX_VOYAGES_PER_FILE]

        root = ET.Element("voyageEmissions")
        root.set("shipImoNumber", config.ship_imo)

        for summary in chunk:
            root.append(build_voyage_emission_xml(summary, config))

        xml_text = build_vba_style_xml(root)
        file_path = output_dir / f"{config.output_base_name}_{file_index}.xml"
        file_path.write_text(xml_text, encoding="utf-8")
        generated_files.append(str(file_path))
        file_index += 1

    return generated_files


def parse_fuel_arg(fuel_arg: str) -> FuelSpec:
    parts = [p.strip() for p in fuel_arg.split(":")]
    if len(parts) != 4:
        raise ValueError(
            f"Invalid --fuel format: '{fuel_arg}'. Expected NAME:ROB_COL:BUNKER_COL:THETIS_CODE"
        )

    name, rob_col, bunker_col, thetis_code = parts
    return FuelSpec(
        name=name,
        rob_col=int(rob_col),
        bunker_col=int(bunker_col),
        thetis_code=thetis_code.upper(),
    )


def parse_args() -> Config:
    parser = argparse.ArgumentParser(description="Generate THETIS XML from Sheet1 raw voyage log.")

    parser.add_argument("--input", required=True, help="Input Excel file path")
    parser.add_argument("--sheet", required=True, help="Excel sheet name")
    parser.add_argument("--output-folder", required=True, help="Output folder path")
    parser.add_argument("--output-base", default="Voyage_Emissions", help="Output XML base file name")

    parser.add_argument("--ship-imo", required=True, help="Ship IMO number")
    parser.add_argument("--ship-type", required=True, help="Ship type, e.g. BULK CARRIER or RO-PAX")

    parser.add_argument("--cargo-field-code", default="", help="For non-RoPax")
    parser.add_argument("--passenger-cargo-field-code", default="", help="For RoPax")
    parser.add_argument("--cargo-mass-field-code", default="", help="For RoPax")

    parser.add_argument(
        "--fuel",
        action="append",
        required=True,
        help="Fuel mapping in format NAME:ROB_COL:BUNKER_COL:THETIS_CODE. Can be repeated."
    )

    args = parser.parse_args()
    fuels = tuple(parse_fuel_arg(f) for f in args.fuel)

    config = Config(
        input_excel=args.input,
        sheet_name=args.sheet,
        output_folder=args.output_folder,
        output_base_name=args.output_base,
        ship_imo=args.ship_imo,
        ship_type=args.ship_type,
        cargo_field_code=args.cargo_field_code,
        passenger_cargo_field_code=args.passenger_cargo_field_code,
        cargo_mass_field_code=args.cargo_mass_field_code,
        fuels=fuels,
    )

    if is_ro_pax(config.ship_type):
        if not config.passenger_cargo_field_code:
            raise ValueError("For RO-PAX, --passenger-cargo-field-code is required.")
        if not config.cargo_mass_field_code:
            raise ValueError("For RO-PAX, --cargo-mass-field-code is required.")
        if not config.col_passengers:
            raise ValueError("For RO-PAX, --col-passengers is required.")
    else:
        if not config.cargo_field_code:
            raise ValueError("For non-RO-PAX, --cargo-field-code is required.")

    return config


def main():
    try:
        config = parse_args()
        rows = read_sheet_rows(config)
        voyages = detect_voyages(rows)
        summaries = build_internal_voyage_summary(voyages, config)

        processed_excel = write_sheet3(config, summaries)
        xml_files = write_xml_files(summaries, config)

        print(json.dumps({
            "success": True,
            "message": f"{len(summaries)} voyage(s) exported into {len(xml_files)} file(s).",
            "processed_excel": processed_excel,
            "files": xml_files
        }, ensure_ascii=False))

    except Exception as ex:
        import traceback

        print(json.dumps({
            "success": False,
            "message": str(ex),
            "traceback": traceback.format_exc(),
            "processed_excel": "",
            "files": []
        }, ensure_ascii=False))
        return


if __name__ == "__main__":
    main()