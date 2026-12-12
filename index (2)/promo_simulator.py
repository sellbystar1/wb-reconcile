from __future__ import annotations

import io
import json
import sqlite3
from pathlib import Path
from typing import Any

import openpyxl

from app.wb_parser import normalize_header, normalize_sku, to_float

PROMO_ALIASES: dict[str, list[str]] = {
    "sku": [
        "артикул поставщика",
        "артикул продавца",
        "артикул",
        "vendor_code",
        "sa_name",
        "sku",
    ],
    "nm_id": [
        "артикул wb",
        "код номенклатуры",
        "номенклатура",
        "nm_id",
        "nmid",
    ],
    "current_price": [
        "текущая розничная цена",
        "текущая цена со скидкой",
        "текущая цена",
        "цена со скидкой",
        "цена до акции",
        "розничная цена",
        "current_price",
    ],
    "promo_price": [
        "плановая цена для акции",
        "цена для участия в акции",
        "цена по акции",
        "акционная цена",
        "цена в акции",
        "promo_price",
    ],
    "commission_pct": [
        "комиссия wb",
        "комиссия %",
        "комиссия",
        "commission_pct",
    ],
    "logistics_unit": [
        "логистика",
        "стоимость логистики",
        "логистика на ед",
        "logistics_unit",
    ],
}


def _detect_promo_columns(headers: list[str]) -> dict[str, int]:
    norm_to_idx: dict[str, int] = {}
    for idx, h in enumerate(headers):
        nh = normalize_header(h)
        if nh and nh not in norm_to_idx:
            norm_to_idx[nh] = idx

    detected: dict[str, int] = {}
    for field, aliases in PROMO_ALIASES.items():
        matched_idx: int | None = None
        for alias in aliases:
            na = normalize_header(alias)
            if na in norm_to_idx:
                matched_idx = norm_to_idx[na]
                break
        if matched_idx is None:
            for alias in aliases:
                na = normalize_header(alias)
                if not na:
                    continue
                for nh, idx in norm_to_idx.items():
                    if na in nh:
                        matched_idx = idx
                        break
                if matched_idx is not None:
                    break
        if matched_idx is not None:
            detected[field] = matched_idx
    return detected


def _get_latest_sku_logistics_map(conn: sqlite3.Connection) -> dict[str, float]:
    """Подтягивает фактическую среднюю логистику на 1 шт из последнего разобранного отчёта WB."""
    last_rep = conn.execute(
        "SELECT id FROM wb_reports WHERE status = 'parsed' ORDER BY id DESC LIMIT 1"
    ).fetchone()
    if not last_rep:
        return {}

    log_map: dict[str, float] = {}
    for r in conn.execute(
        """
        SELECT sku, units_sold, units_returned, logistics_total
        FROM wb_sku_summaries
        WHERE report_id = ?
        """,
        (int(last_rep["id"]),),
    ).fetchall():
        sold = int(r["units_sold"] or 0)
        ret = int(r["units_returned"] or 0)
        denom = max(1, sold if sold > 0 else ret)
        avg_log = round(float(r["logistics_total"] or 0.0) / denom, 2)
        if avg_log > 0:
            log_map[normalize_sku(r["sku"]).lower()] = avg_log
    return log_map


def _get_sku_costs_total_map(conn: sqlite3.Connection) -> dict[str, float]:
    cost_map: dict[str, float] = {}
    for r in conn.execute(
        "SELECT sku, (cost_price + packaging_cost + extra_unit_cost) AS ucost FROM sku_costs"
    ).fetchall():
        cost_map[normalize_sku(r["sku"]).lower()] = round(float(r["ucost"] or 0.0), 2)
    return cost_map


def run_promo_simulation(
    conn: sqlite3.Connection,
    xlsx_path: Path | str,
    default_commission_pct: float = 22.0,
    tax_pct: float = 6.0,
    min_margin_pct: float = 10.0,
    default_logistics_rub: float = 85.0,
) -> dict[str, Any]:
    """
    Модуль № 4: Симулятор акций WB («Заходить или нет?»).
    Переиспользует sku_costs и фактическую логистику из последнего отчёта WB.
    """
    path_obj = Path(xlsx_path)
    wb = openpyxl.load_workbook(str(path_obj), read_only=False, data_only=True)
    ws = wb.active
    try:
        if ws.max_row < 2:
            raise ValueError(f"Файл акции {path_obj.name} не содержит строк данных.")
        headers = [
            str(ws.cell(1, c).value).strip() if ws.cell(1, c).value is not None else f"col_{c}"
            for c in range(1, ws.max_column + 1)
        ]
        col_idx = _detect_promo_columns(headers)
        missing = [f for f in ("sku", "promo_price") if f not in col_idx]
        if missing:
            raise ValueError(
                f"Не найдены обязательные колонки акции: {missing}. Обнаруженные заголовки: {headers}"
            )

        cost_map = _get_sku_costs_total_map(conn)
        hist_log_map = _get_latest_sku_logistics_map(conn)

        items: list[dict[str, Any]] = []
        enter_cnt = 0
        caution_cnt = 0
        skip_cnt = 0

        for r_idx in range(2, ws.max_row + 1):
            row_vals = [ws.cell(r_idx, c).value for c in range(1, ws.max_column + 1)]
            if all(v is None or str(v).strip() == "" for v in row_vals):
                continue

            sku = normalize_sku(row_vals[col_idx["sku"]])
            if not sku:
                continue

            nm_id = (
                str(row_vals[col_idx["nm_id"]]).strip()
                if "nm_id" in col_idx and row_vals[col_idx["nm_id"]] is not None
                else ""
            )
            promo_price = round(to_float(row_vals[col_idx["promo_price"]]), 2)
            if promo_price <= 0:
                continue

            cur_price = (
                round(to_float(row_vals[col_idx["current_price"]]), 2)
                if "current_price" in col_idx
                else promo_price
            )
            if cur_price <= 0:
                cur_price = promo_price

            comm_pct = default_commission_pct
            if "commission_pct" in col_idx and row_vals[col_idx["commission_pct"]] is not None:
                parsed_c = to_float(row_vals[col_idx["commission_pct"]])
                if 0 < parsed_c <= 80:
                    comm_pct = parsed_c

            unit_cost = cost_map.get(sku.lower(), 0.0)
            has_cost = sku.lower() in cost_map and unit_cost > 0

            if "logistics_unit" in col_idx and row_vals[col_idx["logistics_unit"]] is not None:
                log_unit = to_float(row_vals[col_idx["logistics_unit"]])
                log_source = "файл акции"
            elif sku.lower() in hist_log_map:
                log_unit = hist_log_map[sku.lower()]
                log_source = "последний отчёт WB"
            else:
                log_unit = default_logistics_rub
                log_source = "по умолчанию"

            # Расчёт текущей и акционной маржи
            cur_wb_fee = round(cur_price * (comm_pct / 100.0), 2)
            cur_tax = round(cur_price * (tax_pct / 100.0), 2)
            cur_profit = round(cur_price - cur_wb_fee - cur_tax - log_unit - unit_cost, 2)
            cur_margin_pct = round((cur_profit / cur_price) * 100.0, 1) if cur_price > 0 else 0.0

            promo_wb_fee = round(promo_price * (comm_pct / 100.0), 2)
            promo_tax = round(promo_price * (tax_pct / 100.0), 2)
            promo_profit = round(promo_price - promo_wb_fee - promo_tax - log_unit - unit_cost, 2)
            promo_margin_pct = round((promo_profit / promo_price) * 100.0, 1) if promo_price > 0 else 0.0

            # Безубыточная минимальная цена (для целевой маржи 0% и min_margin_pct)
            net_rate_zero = 1.0 - (comm_pct + tax_pct) / 100.0
            breakeven_price = round((unit_cost + log_unit) / net_rate_zero, 2) if net_rate_zero > 0 else 0.0
            net_rate_target = 1.0 - (comm_pct + tax_pct + min_margin_pct) / 100.0
            recommended_min_price = (
                round((unit_cost + log_unit) / net_rate_target, 2) if net_rate_target > 0 else breakeven_price
            )

            if not has_cost:
                verdict = "НЕТ СЕБЕСТОИМОСТИ"
                verdict_code = "caution"
                caution_cnt += 1
            elif promo_profit <= 0:
                verdict = "ПРОПУСТИТЬ (МИНУС)"
                verdict_code = "skip"
                skip_cnt += 1
            elif promo_margin_pct < min_margin_pct:
                verdict = "НА ГРАНИ / ПОДНЯТЬ БАЗУ"
                verdict_code = "caution"
                caution_cnt += 1
            else:
                verdict = "ЗАХОДИТЬ"
                verdict_code = "enter"
                enter_cnt += 1

            items.append(
                {
                    "source_row": r_idx,
                    "sku": sku,
                    "nm_id": nm_id,
                    "current_price": cur_price,
                    "promo_price": promo_price,
                    "discount_pct": round(((cur_price - promo_price) / cur_price) * 100.0, 1)
                    if cur_price > 0
                    else 0.0,
                    "unit_cost": unit_cost,
                    "logistics_unit": round(log_unit, 2),
                    "logistics_source": log_source,
                    "commission_pct": comm_pct,
                    "tax_pct": tax_pct,
                    "cur_profit": cur_profit,
                    "cur_margin_pct": cur_margin_pct,
                    "promo_profit": promo_profit,
                    "promo_margin_pct": promo_margin_pct,
                    "breakeven_price": breakeven_price,
                    "recommended_min_price": recommended_min_price,
                    "verdict": verdict,
                    "verdict_code": verdict_code,
                }
            )
    finally:
        wb.close()

    # Сортируем: сначала самые убыточные, чтобы сразу видеть риск
    items.sort(key=lambda x: x["promo_profit"])

    payload = {
        "filename": path_obj.name,
        "default_commission_pct": default_commission_pct,
        "tax_pct": tax_pct,
        "min_margin_pct": min_margin_pct,
        "total_skus": len(items),
        "enter_count": enter_cnt,
        "caution_count": caution_cnt,
        "skip_count": skip_cnt,
        "items": items,
    }

    cur = conn.execute(
        """
        INSERT INTO promo_simulations(
            filename, default_commission_pct, tax_pct, min_margin_pct,
            total_skus, enter_count, caution_count, skip_count, results_json
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            path_obj.name,
            default_commission_pct,
            tax_pct,
            min_margin_pct,
            len(items),
            enter_cnt,
            caution_cnt,
            skip_cnt,
            json.dumps(items, ensure_ascii=False),
        ),
    )
    conn.commit()
    payload["simulation_id"] = int(cur.lastrowid)
    return payload


def export_promo_decision_xlsx(conn: sqlite3.Connection, simulation_id: int, only_enter: bool = False) -> bytes:
    """Генерирует готовый .xlsx файл: либо все SKU с вердиктами, либо очищенный список только для участия (ЗАХОДИТЬ)."""
    row = conn.execute("SELECT * FROM promo_simulations WHERE id = ?", (simulation_id,)).fetchone()
    if not row:
        raise ValueError(f"Симуляция акции id={simulation_id} не найдена.")

    items = json.loads(row["results_json"] or "[]")
    if only_enter:
        items = [x for x in items if x.get("verdict_code") == "enter"]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Акция WB — вердикт"

    ws.append([
        "Строка исходного файла",
        "Артикул продавца (SKU)",
        "Артикул WB (nm_id)",
        "Текущая цена",
        "Цена по акции WB",
        "Скидка %",
        "Себестоимость + упак.",
        "Логистика на шт",
        "Прибыль сейчас",
        "Прибыль в акции",
        "Маржа в акции %",
        "Безубыточная цена",
        "Мин. цена под целевую маржу",
        "Вердикт",
    ])
    for x in items:
        ws.append([
            x["source_row"],
            x["sku"],
            x["nm_id"],
            x["current_price"],
            x["promo_price"],
            x["discount_pct"],
            x["unit_cost"],
            x["logistics_unit"],
            x["cur_profit"],
            x["promo_profit"],
            x["promo_margin_pct"],
            x["breakeven_price"],
            x["recommended_min_price"],
            x["verdict"],
        ])

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
