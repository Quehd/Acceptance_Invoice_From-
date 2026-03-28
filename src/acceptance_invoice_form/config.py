from __future__ import annotations

import json
from pathlib import Path
from typing import Any

DEFAULT_TOTAL_TEXT = "\u5408    \u8ba1"
ORGANIZATION_PREFIX = "\u5355\u4f4d\u540d\u79f0\uff1a"
PROJECT_LABEL = "\u9879\u76ee\u4ee3\u7801\uff1a"
MONTH_SUFFIX_TEMPLATE = "\u5e74 {month}\u6708"
DAY_SUFFIX_TEMPLATE = "{day}\u65e5"


def load_json(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8") as handle:
        return json.load(handle)


def dump_json(path: Path, payload: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="\n") as handle:
        json.dump(payload, handle, ensure_ascii=False, indent=2)
        handle.write("\n")


def build_default_config(sheet_name: str, total_text: str = DEFAULT_TOTAL_TEXT) -> dict[str, Any]:
    return {
        "sheet_name": sheet_name,
        "fields": [
            {"cell": "A1", "payload_key": "title"},
            {"cell": "C2", "payload_key": "year"},
            {"cell": "D2", "payload_key": "month_text"},
            {"cell": "E2", "payload_key": "day_text"},
            {"cell": "A3", "payload_key": "organization", "prefix": ORGANIZATION_PREFIX},
            {"cell": "E3", "value": PROJECT_LABEL},
            {"cell": "F3", "payload_key": "project_code"},
        ],
        "detail_table": {
            "start_row": 5,
            "columns": {
                "name": "A",
                "unit": "B",
                "quantity": "C",
                "unit_price": "D",
                "amount": "E",
                "supplier": "F",
            },
            "number_formats": {
                "quantity": "0.###",
                "unit_price": "0.###",
                "amount": "0.00",
            },
            "shrink_to_fit": True,
            "clear_existing_rows": True,
        },
        "total": {
            "locate": {
                "column": "A",
                "text": total_text,
                "start_row": 15,
                "end_row": 80,
            },
            "label_column": "A",
            "amount_column": "E",
            "label_text": total_text,
        },
    }


def normalize_payload(payload: dict[str, Any]) -> dict[str, Any]:
    normalized = dict(payload)
    month = normalized.get("month")
    day = normalized.get("day")
    if "month_text" not in normalized:
        normalized["month_text"] = MONTH_SUFFIX_TEMPLATE.format(month=month) if month is not None else ""
    if "day_text" not in normalized:
        normalized["day_text"] = DAY_SUFFIX_TEMPLATE.format(day=day) if day is not None else ""
    if "items" not in normalized or not isinstance(normalized["items"], list) or not normalized["items"]:
        raise ValueError("Input data must contain a non-empty 'items' list.")
    return normalized
