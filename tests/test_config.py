from pathlib import Path

from acceptance_invoice_form.config import build_default_config, dump_json, load_json, normalize_payload
from acceptance_invoice_form.excel import column_to_index


def test_build_default_config_contains_expected_keys():
    config = build_default_config("Sheet1")
    assert config["sheet_name"] == "Sheet1"
    assert config["detail_table"]["columns"]["supplier"] == "F"
    assert config["total"]["locate"]["text"] == "\u5408    \u8ba1"


def test_normalize_payload_derives_display_text():
    payload = normalize_payload(
        {
            "title": "Demo",
            "year": 2026,
            "month": 3,
            "day": 27,
            "items": [{"name": "A", "unit": "个", "quantity": 1, "unit_price": 1, "amount": 1, "supplier": "S"}],
        }
    )
    assert payload["month_text"] == "\u5e74 3\u6708"
    assert payload["day_text"] == "27\u65e5"


def test_json_round_trip(tmp_path: Path):
    path = tmp_path / "config.json"
    payload = build_default_config("SheetX")
    dump_json(path, payload)
    loaded = load_json(path)
    assert loaded["sheet_name"] == "SheetX"


def test_column_to_index():
    assert column_to_index("A") == 1
    assert column_to_index("F") == 6
    assert column_to_index("AA") == 27
