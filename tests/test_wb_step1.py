from __future__ import annotations

import json
import sqlite3
from pathlib import Path

import openpyxl

from app.db import init_db
from app.wb_parser import parse_wb_report


def create_synthetic_wb_report(xlsx_path: Path) -> None:
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Детализация"

    headers = [
        "Дата начала периода",
        "Артикул поставщика",
        "Код номенклатуры",
        "Обоснование для оплаты",
        "Кол-во",
        "К перечислению продавцу за реализованный товар",
        "Услуги по доставке товара покупателю",
        "Хранение",
        "Общая сумма штрафов",
        "Прочие удержания",
    ]
    ws.append(headers)  # Row 1

    rows = [
        # Row 2: SKU-001 profitable sale
        ("2026-12-01", "SKU-001", "100101", "Продажа", 2, 1200.00, 120.00, 15.00, 0.0, 0.0),
        # Row 3: SKU-001 large penalty
        ("2026-12-02", "SKU-001", "100101", "Штраф за неверные габариты", 0, 0.0, 0.0, 0.0, 450.00, 0.0),
        # Row 4: SKU-002 return + logistics
        ("2026-12-03", "SKU-002", "100102", "Возврат", 1, -500.00, 90.00, 10.00, 0.0, 0.0),
        # Row 5: SKU-002 large deduction
        ("2026-12-04", "SKU-002", "100102", "Прочие удержания — реклама/продвижение", 0, 0.0, 0.0, 0.0, 0.0, 680.00),
        # Row 6: SKU-003 sale with high COGS causing net loss
        ("2026-12-05", "SKU-003", "100103", "Продажа", 3, 900.00, 60.00, 20.00, 0.0, 0.0),
    ]
    for r in rows:
        ws.append(list(r))

    wb.save(str(xlsx_path))


def main() -> None:
    test_db = Path("data/test_step1_wb.db")
    if test_db.exists():
        test_db.unlink()

    conn = init_db(test_db)

    # Verify WAL mode and tables
    wal_mode = conn.execute("PRAGMA journal_mode;").fetchone()[0]
    tables = [
        r[0]
        for r in conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' ORDER BY name;"
        ).fetchall()
    ]
    assert wal_mode.lower() == "wal", f"Expected WAL, got {wal_mode}"
    for expected_tbl in ("wb_reports", "sku_costs", "wb_report_rows", "wb_sku_summaries"):
        assert expected_tbl in tables, f"Missing table {expected_tbl}"

    # Seed SKU costs
    conn.executemany(
        "INSERT INTO sku_costs(sku, cost_price, packaging_cost, extra_unit_cost) VALUES (?, ?, ?, ?)",
        [
            ("SKU-001", 300.0, 20.0, 10.0),  # unit cost = 330 -> 2 sold = 660
            ("SKU-002", 250.0, 15.0, 5.0),   # unit cost = 270 -> 1 returned = -270
            ("SKU-003", 320.0, 15.0, 5.0),   # unit cost = 340 -> 3 sold = 1020 -> loss vs 900 payout
        ],
    )
    conn.commit()

    synth_file = Path("seed_data/wb_synthetic_report.xlsx")
    create_synthetic_wb_report(synth_file)

    summary = parse_wb_report(conn, synth_file)

    # Assertions
    assert summary["rows_total"] == 5, f"Expected 5 rows, got {summary['rows_total']}"
    row_records = [
        dict(r)
        for r in conn.execute(
            "SELECT source_row, sku, op_category, est_net_profit FROM wb_report_rows WHERE report_id = ? ORDER BY source_row",
            (summary["report_id"],),
        ).fetchall()
    ]
    assert [x["source_row"] for x in row_records] == [2, 3, 4, 5, 6]

    # SKU-001: payout 1200, log 120, stor 15, pen 450, cogs 660 -> net = 1200 - 120 - 15 - 450 - 660 = -45.0
    # Top issue row for SKU-001 must be row 3 (penalty 450)
    sku1_sum = dict(
        conn.execute(
            "SELECT * FROM wb_sku_summaries WHERE report_id = ? AND sku = 'SKU-001'",
            (summary["report_id"],),
        ).fetchone()
    )
    assert sku1_sum["top_issue_row"] == 3, f"Expected top_issue_row=3 for SKU-001, got {sku1_sum['top_issue_row']}"
    assert sku1_sum["net_profit_total"] == -45.0, f"Expected -45.0 for SKU-001, got {sku1_sum['net_profit_total']}"

    # SKU-002: payout -500, log 90, stor 10, ded 680, cogs -270 -> net = -500 - 90 - 10 - 680 - (-270) = -1010.0
    # Top issue row for SKU-002 must be row 5 (deduction 680)
    sku2_sum = dict(
        conn.execute(
            "SELECT * FROM wb_sku_summaries WHERE report_id = ? AND sku = 'SKU-002'",
            (summary["report_id"],),
        ).fetchone()
    )
    assert sku2_sum["top_issue_row"] == 5, f"Expected top_issue_row=5 for SKU-002, got {sku2_sum['top_issue_row']}"
    assert sku2_sum["net_profit_total"] == -1010.0, f"Expected -1010.0 for SKU-002, got {sku2_sum['net_profit_total']}"

    # Also check if any real WB xlsx exists in seed_data (other than synthetic)
    real_files = [
        p for p in Path("seed_data").glob("*.xlsx")
        if p.name != "wb_synthetic_report.xlsx" and "прайс" not in p.name.lower()
    ]
    real_summary = None
    if real_files:
        real_summary = parse_wb_report(conn, real_files[0])

    conn.close()
    test_db.unlink(missing_ok=True)
    synth_file.unlink(missing_ok=True)

    print("=== STEP 1 TEST OUTPUT ===")
    print(f"SQLite journal_mode: {wal_mode}")
    print(f"Tables: {tables}")
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    if real_summary:
        print("\n=== REAL WB FILE SUMMARY ===")
        print(json.dumps(real_summary["totals"], ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
