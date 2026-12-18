"""Forecast monthly fulfilled sales from the retail analytics workbook."""

from __future__ import annotations

import argparse
import csv
import math
import posixpath
import re
import sys
import warnings
import xml.etree.ElementTree as ET
import zipfile
from datetime import date, datetime, timedelta
from pathlib import Path

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
EXCLUDED_STATUSES = {"cancelled", "canceled", "returned"}
MIN_HISTORY_MONTHS = 6
RIDGE_ALPHA = 0.5


def _column_index(reference: str) -> int:
    letters = re.match(r"[A-Z]+", reference)
    if letters is None:
        raise ValueError(f"Invalid Excel cell reference: {reference}")
    index = 0
    for character in letters.group():
        index = index * 26 + ord(character) - ord("A") + 1
    return index - 1


def _read_cell(cell: ET.Element, shared_strings: list[str]) -> str:
    cell_type = cell.get("t")
    if cell_type == "inlineStr":
        return "".join(node.text or "" for node in cell.findall(f".//{{{MAIN_NS}}}t"))

    value = cell.find(f"{{{MAIN_NS}}}v")
    if value is None or value.text is None:
        return ""
    if cell_type == "s":
        try:
            return shared_strings[int(value.text)]
        except (ValueError, IndexError) as exc:
            raise ValueError("Workbook contains an invalid shared string reference") from exc
    return value.text


def _read_workbook_tables(path: Path) -> dict[str, list[dict[str, str]]]:
    try:
        workbook = zipfile.ZipFile(path)
    except (OSError, zipfile.BadZipFile) as exc:
        raise ValueError(f"Cannot open Excel workbook: {path}") from exc

    with workbook:
        namespaced_workbook = ET.fromstring(workbook.read("xl/workbook.xml"))
        relationships = ET.fromstring(workbook.read("xl/_rels/workbook.xml.rels"))
        relationship_targets = {
            relationship.get("Id"): relationship.get("Target")
            for relationship in relationships.findall(f"{{{PACKAGE_REL_NS}}}Relationship")
        }

        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in workbook.namelist():
            strings_root = ET.fromstring(workbook.read("xl/sharedStrings.xml"))
            shared_strings = [
                "".join(node.text or "" for node in item.findall(f".//{{{MAIN_NS}}}t"))
                for item in strings_root.findall(f"{{{MAIN_NS}}}si")
            ]

        tables: dict[str, list[dict[str, str]]] = {}
        sheets = namespaced_workbook.findall(f".//{{{MAIN_NS}}}sheet")
        for sheet in sheets:
            sheet_name = sheet.get("name")
            relationship_id = sheet.get(f"{{{REL_NS}}}id")
            target = relationship_targets.get(relationship_id)
            if not sheet_name or not target:
                raise ValueError("Workbook contains an invalid worksheet reference")
            worksheet_path = posixpath.normpath(
                target.lstrip("/")
                if target.startswith("/") or target.startswith("xl/")
                else posixpath.join("xl", target)
            )
            root = ET.fromstring(workbook.read(worksheet_path))
            rows = root.findall(f".//{{{MAIN_NS}}}sheetData/{{{MAIN_NS}}}row")
            if not rows:
                tables[sheet_name] = []
                continue

            header_cells = {
                _column_index(cell.get("r", "")): _read_cell(cell, shared_strings)
                for cell in rows[0].findall(f"{{{MAIN_NS}}}c")
            }
            headers = {
                column: value
                for column, value in header_cells.items()
                if value
            }
            records = []
            for row in rows[1:]:
                values = {
                    _column_index(cell.get("r", "")): _read_cell(cell, shared_strings)
                    for cell in row.findall(f"{{{MAIN_NS}}}c")
                }
                record = {
                    header: values.get(column, "")
                    for column, header in headers.items()
                }
                if any(record.values()):
                    records.append(record)
            tables[sheet_name] = records
        return tables


def _required_value(record: dict[str, str], field: str, table: str) -> str:
    value = record.get(field, "").strip()
    if not value:
        raise ValueError(f"{table} contains a row with an empty {field}")
    return value


def _excel_date(value: str) -> date:
    try:
        return (datetime(1899, 12, 30) + timedelta(days=float(value))).date()
    except (OverflowError, ValueError) as exc:
        raise ValueError(f"Invalid Excel order date: {value!r}") from exc


def aggregate_monthly_sales(
    orders: list[dict[str, str]], items: list[dict[str, str]]
) -> list[tuple[date, float]]:
    order_details = {}
    for order in orders:
        order_id = _required_value(order, "OrderID", "Orders_Raw")
        if order_id in order_details:
            raise ValueError(f"Orders_Raw contains duplicate OrderID {order_id}")
        order_details[order_id] = (
            _excel_date(_required_value(order, "OrderDate", "Orders_Raw")),
            _required_value(order, "OrderStatus", "Orders_Raw").casefold(),
        )

    monthly_totals: dict[date, float] = {}
    missing_amount_order_items = []
    for item in items:
        order_id = _required_value(item, "OrderID", "OrderItems_Raw")
        if order_id not in order_details:
            raise ValueError(f"OrderItems_Raw references unknown OrderID {order_id}")
        order_date, status = order_details[order_id]
        if status in EXCLUDED_STATUSES:
            continue
        if not item.get("LineAmount", "").strip():
            missing_amount_order_items.append(item.get("OrderItemID", order_id))
            continue
        try:
            amount = float(_required_value(item, "LineAmount", "OrderItems_Raw"))
        except ValueError as exc:
            raise ValueError(f"Invalid LineAmount for order {order_id}") from exc
        if not math.isfinite(amount):
            raise ValueError(f"Invalid LineAmount for order {order_id}")

        month = date(order_date.year, order_date.month, 1)
        monthly_totals[month] = monthly_totals.get(month, 0.0) + amount

    if missing_amount_order_items:
        warnings.warn(
            f"Skipped {len(missing_amount_order_items)} fulfilled order item(s) "
            "with missing LineAmount: "
            + ", ".join(missing_amount_order_items),
            stacklevel=2,
        )
    if not monthly_totals:
        raise ValueError("No fulfilled sales were found in the workbook")

    first_month = min(monthly_totals)
    last_month = max(monthly_totals)
    history = []
    current = first_month
    while current <= last_month:
        history.append((current, monthly_totals.get(current, 0.0)))
        next_month = current.month % 12 + 1
        next_year = current.year + (current.month == 12)
        current = date(next_year, next_month, 1)
    return history


def _features(month_index: int, first_month_number: int = 1) -> list[float]:
    angle = 2 * math.pi * (first_month_number - 1 + month_index) / 12
    return [
        1.0,
        month_index / 12,
        math.sin(angle),
        math.cos(angle),
    ]


def _solve_linear_system(matrix: list[list[float]], vector: list[float]) -> list[float]:
    size = len(vector)
    augmented = [row[:] + [vector[index]] for index, row in enumerate(matrix)]
    for column in range(size):
        pivot = max(range(column, size), key=lambda row: abs(augmented[row][column]))
        if abs(augmented[pivot][column]) < 1e-12:
            raise ValueError("Unable to fit the sales model to the available history")
        augmented[column], augmented[pivot] = augmented[pivot], augmented[column]

        divisor = augmented[column][column]
        augmented[column] = [value / divisor for value in augmented[column]]
        for row in range(size):
            if row == column:
                continue
            factor = augmented[row][column]
            augmented[row] = [
                value - factor * pivot_value
                for value, pivot_value in zip(augmented[row], augmented[column])
            ]
    return [augmented[row][-1] for row in range(size)]


def _fit_ridge(history: list[tuple[date, float]]) -> tuple[list[float], float]:
    if len(history) < MIN_HISTORY_MONTHS:
        raise ValueError(
            f"At least {MIN_HISTORY_MONTHS} months of sales history are required; "
            f"found {len(history)}"
        )
    scale = sum(value for _, value in history) / len(history)
    if scale <= 0 or not math.isfinite(scale):
        raise ValueError("Sales history must have a positive, finite average")

    feature_rows = [
        _features(index, history[0][0].month) for index in range(len(history))
    ]
    normalized_sales = [value / scale for _, value in history]
    feature_count = len(feature_rows[0])
    matrix = [[0.0] * feature_count for _ in range(feature_count)]
    vector = [0.0] * feature_count
    for features, sales in zip(feature_rows, normalized_sales):
        for row in range(feature_count):
            vector[row] += features[row] * sales
            for column in range(feature_count):
                matrix[row][column] += features[row] * features[column]
    for index in range(1, feature_count):
        matrix[index][index] += RIDGE_ALPHA

    coefficients = _solve_linear_system(matrix, vector)
    return coefficients, scale


def _predict(
    coefficients: list[float],
    scale: float,
    month_index: int,
    first_month_number: int = 1,
) -> float:
    estimate = sum(
        coefficient * feature
        for coefficient, feature in zip(
            coefficients, _features(month_index, first_month_number)
        )
    )
    return max(0.0, estimate * scale)


def validate_forecast(history: list[tuple[date, float]]) -> tuple[float, float | None]:
    if len(history) <= MIN_HISTORY_MONTHS:
        raise ValueError(
            "At least 7 months of history are required for walk-forward validation"
        )
    first_validation_index = max(MIN_HISTORY_MONTHS, len(history) - 3)
    errors = []
    percentage_errors = []
    for index in range(first_validation_index, len(history)):
        coefficients, scale = _fit_ridge(history[:index])
        predicted = _predict(coefficients, scale, index, history[0][0].month)
        actual = history[index][1]
        errors.append(abs(actual - predicted))
        if actual > 0:
            percentage_errors.append(abs(actual - predicted) / actual * 100)

    if not errors:
        raise ValueError("Not enough monthly history to calculate validation metrics")
    mae = sum(errors) / len(errors)
    mape = (
        sum(percentage_errors) / len(percentage_errors)
        if percentage_errors
        else None
    )
    return mae, mape


def forecast_months(
    history: list[tuple[date, float]], horizon: int
) -> list[tuple[date, float]]:
    if horizon < 1:
        raise ValueError("Forecast horizon must be at least one month")
    coefficients, scale = _fit_ridge(history)
    start = history[0][0]
    forecasts = []
    for index in range(len(history), len(history) + horizon):
        month_number = (start.month - 1 + index) % 12 + 1
        year = start.year + (start.month - 1 + index) // 12
        forecasts.append(
            (
                date(year, month_number, 1),
                _predict(coefficients, scale, index, start.month),
            )
        )
    return forecasts


def main(argv: list[str] | None = None) -> int:
    base_dir = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(
        description="Forecast monthly fulfilled sales with ridge regression."
    )
    parser.add_argument(
        "--input",
        type=Path,
        default=base_dir / "retail_analytics_sample_data.xlsx",
        help="Path to the retail analytics Excel workbook",
    )
    parser.add_argument(
        "--horizon",
        type=int,
        default=3,
        help="Number of future months to forecast (default: 3)",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=base_dir / "sales_forecast.csv",
        help="Path for the forecast CSV",
    )
    args = parser.parse_args(argv)
    if args.horizon < 1:
        parser.error("--horizon must be at least one month")

    try:
        tables = _read_workbook_tables(args.input)
        for name in ("Orders_Raw", "OrderItems_Raw"):
            if name not in tables:
                raise ValueError(f"Workbook is missing the {name} worksheet")
        history = aggregate_monthly_sales(
            tables["Orders_Raw"], tables["OrderItems_Raw"]
        )
        forecasts = forecast_months(history, args.horizon)
        mae, mape = validate_forecast(history)

        args.output.parent.mkdir(parents=True, exist_ok=True)
        with args.output.open("w", newline="", encoding="utf-8") as output_file:
            writer = csv.writer(output_file, lineterminator="\n")
            writer.writerow(
                [
                    "month",
                    "predicted_sales",
                    "validation_mae",
                    "validation_mape_percent",
                ]
            )
            for month, value in forecasts:
                writer.writerow(
                    [
                        month.isoformat(),
                        f"{value:.2f}",
                        f"{mae:.2f}",
                        "" if mape is None else f"{mape:.2f}",
                    ]
                )
    except (OSError, KeyError, ValueError, zipfile.BadZipFile, ET.ParseError) as exc:
        parser.error(str(exc))

    print(
        f"Monthly history: {history[0][0]} to {history[-1][0]} "
        f"({len(history)} months)"
    )
    print(f"Walk-forward validation MAE: {mae:,.2f}")
    if mape is not None:
        print(f"Walk-forward validation MAPE: {mape:.2f}%")
    print(f"Forecast CSV: {args.output}")
    if len(history) < 24:
        print(
            "Warning: fewer than 24 months of history; annual seasonality and "
            "future estimates are indicative only.",
            file=sys.stderr,
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
