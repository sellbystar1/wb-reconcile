from __future__ import annotations

import io
import json
from pathlib import Path

import openpyxl
from jinja2 import Environment, FileSystemLoader

from app.analytics import build_core_audit_modules
from app.db import init_db
from app.promo_simulator import export_promo_decision_xlsx, run_promo_simulation
from app.wb_parser import build_reconciliation_summary, parse_wb_report


def create_wb_weekly_report(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append([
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
    ])
    # SKU-PROFIT: 4 обычные продажи (логистика 60/шт) + 1 аномальный скачок логистики (240/шт) + штраф за габариты
    ws.append(["2026-12-01", "SKU-PROFIT", "1001", "Продажа", 1, 1500.0, 60.0, 10.0, 0.0, 0.0])  # Row 2
    ws.append(["2026-12-02", "SKU-PROFIT", "1001", "Продажа", 1, 1500.0, 60.0, 10.0, 0.0, 0.0])  # Row 3
    ws.append(["2026-12-03", "SKU-PROFIT", "1001", "Продажа", 1, 1500.0, 60.0, 10.0, 0.0, 0.0])  # Row 4
    ws.append(["2026-12-04", "SKU-PROFIT", "1001", "Продажа", 1, 1500.0, 240.0, 10.0, 0.0, 0.0]) # Row 5 -> spike!
    ws.append(["2026-12-05", "SKU-PROFIT", "1001", "Штраф за занижение габаритов короба", 0, 0.0, 0.0, 0.0, 1200.0, 0.0])  # Row 6

    # SKU-RETURNS: 2 продажи и 2 возврата (50% возвратов + логистика возвратов)
    ws.append(["2026-12-02", "SKU-RETURNS", "1002", "Продажа", 2, 1600.0, 160.0, 20.0, 0.0, 0.0])  # Row 7
    ws.append(["2026-12-04", "SKU-RETURNS", "1002", "Возврат", 2, -1600.0, 220.0, 0.0, 0.0, 0.0]) # Row 8

    # SKU-DEADSTOCK: 0 продаж, но платное хранение 480 руб
    ws.append(["2026-12-06", "SKU-DEADSTOCK", "1003", "Хранение", 0, 0.0, 0.0, 480.0, 0.0, 0.0])   # Row 9

    wb.save(str(path))


def create_wb_promo_file(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append([
        "Артикул продавца",
        "Артикул WB",
        "Текущая цена со скидкой",
        "Плановая цена для акции",
    ])
    # SKU-PROFIT: себестоимость 450, логистика из отчёта 105 (420/4), цена акции 1200 -> чистая прибыль > 20% -> ЗАХОДИТЬ
    ws.append(["SKU-PROFIT", "1001", 1500.0, 1200.0])
    # SKU-RETURNS: себестоимость 600, логистика из отчёта 190 (380/2), цена акции 950 -> прибыль < 0 -> ПРОПУСТИТЬ
    ws.append(["SKU-RETURNS", "1002", 1200.0, 950.0])
    # SKU-DEADSTOCK: себестоимость 350, логистика по умолч. 85, цена акции 650 -> маржа ~5% (<10%) -> НА ГРАНИ
    ws.append(["SKU-DEADSTOCK", "1003", 850.0, 650.0])
    wb.save(str(path))


def main() -> None:
    db_path = Path("data/test_mvp_full.db")
    rep_path = Path("data/test_wb_weekly_mvp.xlsx")
    promo_path = Path("data/test_wb_promo_mvp.xlsx")
    for p in [db_path, rep_path, promo_path, Path(str(db_path) + "-wal"), Path(str(db_path) + "-shm")]:
        p.unlink(missing_ok=True)

    conn = init_db(db_path)
    conn.executemany(
        "INSERT INTO sku_costs(sku, cost_price, packaging_cost, extra_unit_cost) VALUES (?, ?, ?, ?)",
        [
            ("SKU-PROFIT", 420.0, 30.0, 0.0),    # 450
            ("SKU-RETURNS", 570.0, 30.0, 0.0),   # 600
            ("SKU-DEADSTOCK", 320.0, 30.0, 0.0), # 350
        ],
    )
    conn.commit()

    create_wb_weekly_report(rep_path)
    create_wb_promo_file(promo_path)

    # 1. Core MVP v1: parse report (#1) + audit modules (#2, #8, #5)
    summary = parse_wb_report(conn, rep_path, period_label="2026-12-01..2026-12-06")
    rep_id = summary["report_id"]
    core_audit = build_core_audit_modules(conn, rep_id)

    ap = core_audit["anti_penalty"]
    rd = core_audit["returns_detector"]
    sa = core_audit["storage_auditor"]

    assert ap["penalty_count"] == 1, f"Expected 1 penalty row, got {ap['penalty_count']}"
    assert ap["penalty_rows"][0]["source_row"] == 6
    assert ap["logistics_spike_count"] == 1, f"Expected 1 logistics spike, got {ap['logistics_spike_count']}"
    assert ap["logistics_spike_rows"][0]["source_row"] == 5
    assert ap["total_claimable"] == 1380.0, f"Expected 1200 + (240-60) = 1380, got {ap['total_claimable']}"
    assert "Строка 6" in ap["claim_draft"] and "Строка 5" in ap["claim_draft"]

    assert len(rd["alerts"]) == 1 and rd["alerts"][0]["sku"] == "SKU-RETURNS"
    assert rd["alerts"][0]["return_rate_pct"] == 50.0

    assert sa["deadstock_count"] == 1
    assert any(a["sku"] == "SKU-DEADSTOCK" and "НЕЛИКВИД" in a["status_label"] for a in sa["alerts"])

    # 2. Module 2 (#4): Promo Simulator WB
    sim = run_promo_simulation(
        conn,
        promo_path,
        default_commission_pct=22.0,
        tax_pct=6.0,
        min_margin_pct=10.0,
        default_logistics_rub=85.0,
    )
    assert sim["total_skus"] == 3
    assert sim["enter_count"] == 1
    assert sim["caution_count"] == 1
    assert sim["skip_count"] == 1

    by_sku = {x["sku"]: x for x in sim["items"]}
    assert by_sku["SKU-PROFIT"]["verdict_code"] == "enter"
    assert by_sku["SKU-PROFIT"]["logistics_source"] == "последний отчёт WB"
    assert by_sku["SKU-RETURNS"]["verdict_code"] == "skip"
    assert by_sku["SKU-DEADSTOCK"]["verdict_code"] == "caution"

    # Export filtered XLSX (only ЗАХОДИТЬ)
    xlsx_bytes = export_promo_decision_xlsx(conn, sim["simulation_id"], only_enter=True)
    wb_out = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
    ws_out = wb_out.active
    assert ws_out.max_row == 2  # header + 1 SKU (SKU-PROFIT)
    assert ws_out.cell(2, 2).value == "SKU-PROFIT"

    # 3. Verify Jinja2 dashboard template renders cleanly with all 5 blocks
    env = Environment(loader=FileSystemLoader("app/templates"), autoescape=True)
    tpl = env.get_template("dashboard.html")
    sku_table = [dict(r) for r in conn.execute("SELECT * FROM wb_sku_summaries WHERE report_id = ?", (rep_id,)).fetchall()]
    sku_costs = [
        dict(r)
        for r in conn.execute(
            "SELECT sku, cost_price, packaging_cost, extra_unit_cost, (cost_price+packaging_cost+extra_unit_cost) AS total_unit_cost FROM sku_costs"
        ).fetchall()
    ]
    sim_row = dict(conn.execute("SELECT * FROM promo_simulations WHERE id = ?", (sim["simulation_id"],)).fetchone())
    sim_row["items"] = sim["items"]

    html = tpl.render(
        reports=[{"id": rep_id, "filename": rep_path.name, "period_label": "2026-12-01..2026-12-06", "rows_total": 8}],
        selected_report_id=rep_id,
        summary=summary,
        core_audit=core_audit,
        comparison=None,
        tg_digest="Test digest",
        sku_table=sku_table,
        sku_costs=sku_costs,
        promo_sim=sim_row,
        message="Все модули проверены",
    )
    assert "Анти-штраф по габаритам" in html
    assert "Симулятор акций WB" in html
    assert "SKU-DEADSTOCK" in html

    conn.close()
    for p in [db_path, rep_path, promo_path, Path(str(db_path) + "-wal"), Path(str(db_path) + "-shm")]:
        p.unlink(missing_ok=True)

    print("=== FULL MVP v1 (4-in-1) + MODULE 2 (PROMO SIMULATOR) TEST PASSED ===")
    print(f"Module #1 Payout: {summary['totals']['payout_sum']} | Net Profit: {summary['totals']['est_net_profit_sum']}")
    print(f"Module #2 Anti-Penalty: penalties={ap['penalty_count']}, spikes={ap['logistics_spike_count']}, claimable={ap['total_claimable']} RUB")
    print(f"Module #8 Returns: overall={rd['overall_return_rate_pct']}%, alerts={len(rd['alerts'])}, est_loss={rd['total_return_logistics_loss']} RUB")
    print(f"Module #5 Storage: total={sa['total_storage']} RUB, deadstock_skus={sa['deadstock_count']}")
    print(f"Module #4 Promo Sim: enter={sim['enter_count']}, caution={sim['caution_count']}, skip={sim['skip_count']} | Filtered XLSX rows={ws_out.max_row - 1}")
    print("\n--- WB Claim Draft Preview ---")
    print(ap["claim_draft"])


if __name__ == "__main__":
    main()
