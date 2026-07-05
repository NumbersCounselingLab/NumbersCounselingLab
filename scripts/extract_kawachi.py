from __future__ import annotations

import datetime as dt
import json
import shutil
from pathlib import Path

import openpyxl


ROOT = Path(__file__).resolve().parents[1]
SOURCE = Path(r"C:\Users\kiyos\OneDrive\ドキュメント\デスクトップ\カワチ薬局\カワチ薬品_202607.xlsx")
ASSETS = ROOT / "assets"


def format_cell(value):
    if value is None:
        return ""
    if isinstance(value, dt.datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, dt.time):
        return value.strftime("%H:%M")
    return str(value).strip()


def format_date(value):
    if isinstance(value, dt.datetime):
        return value.strftime("%Y-%m-%d")
    text = format_cell(value)
    return text[:10] if len(text) >= 10 else text


def format_time(value):
    if isinstance(value, dt.datetime):
        return value.strftime("%H:%M")
    if isinstance(value, dt.time):
        return value.strftime("%H:%M")
    text = format_cell(value)
    return text[:5] if len(text) >= 5 else text


def main() -> None:
    ASSETS.mkdir(exist_ok=True)
    shutil.copy2(SOURCE, ASSETS / "kawachi_202607.xlsx")

    workbook = openpyxl.load_workbook(SOURCE, data_only=True, read_only=True)
    sheet = workbook["Sheet1"]
    headers = [sheet.cell(3, col).value for col in range(1, sheet.max_column + 1)]

    columns = {
        "薬局名": 2,
        "カワチ様店舗番号": 3,
        "薬局住所": 6,
        "TEL": 7,
        "設置予定日": 9,
        "閉店時間": 10,
        "店舗構成": 11,
        "現在PC台数": 12,
        "現在Actianver": 13,
        "入替後PC台数": 14,
        "人員1": 16,
        "人員2": 17,
        "人員3": 18,
        "Actian入替必要有無": 19,
        "店舗IP第１～第３": 20,
        "DB場所（SV/WG親機)": 21,
        "DB場所のIP（SV/WG親機)": 22,
        "自動BKPC名": 24,
        "PCIP1": 36,
        "PCIP2": 37,
        "PCIP3": 38,
        "PCIP4": 39,
        "PCIP5": 40,
        "PCIP6": 41,
        "PCIP7": 42,
    }

    rows = []
    raw_rows = []
    for row_number in range(4, sheet.max_row + 1):
        cell_values = [
            format_cell(sheet.cell(row_number, col).value)
            for col in range(1, sheet.max_column + 1)
        ]
        if not any(cell_values):
            continue

        record = {"excelRow": row_number}
        for key, col in columns.items():
            value = sheet.cell(row_number, col).value
            if key == "設置予定日":
                record[key] = format_date(value)
            elif key == "閉店時間":
                record[key] = format_time(value)
            else:
                record[key] = format_cell(value)

        members = [record["人員1"], record["人員2"], record["人員3"]]
        record["人員"] = " / ".join(member for member in members if member)
        rows.append(record)
        raw_rows.append({"excelRow": row_number, "cells": cell_values})

    clean_headers = [
        str(header).replace("\n", "").strip() if header is not None else ""
        for header in headers
    ]
    data = {
        "sourceFile": "カワチ薬品_202607.xlsx",
        "sheet": "Sheet1",
        "headerRow": 3,
        "generatedAt": dt.datetime.now().isoformat(timespec="seconds"),
        "headers": clean_headers,
        "rows": rows,
        "rawRows": raw_rows,
    }

    output = "window.KAWACHI_DATA = " + json.dumps(data, ensure_ascii=False, indent=2) + ";\n"
    (ASSETS / "kawachi-data.js").write_text(output, encoding="utf-8")


if __name__ == "__main__":
    main()
