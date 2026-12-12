from __future__ import annotations

import json
import re
import sqlite3
from pathlib import Path
from typing import Any

import openpyxl

FIELD_ALIASES: dict[str, list[str]] = {
    "sku": [
        "артикул поставщика",
        "артикул продавца",
        "артикул",
        "sa_name",
        "vendor_code",
        "vendorcode",
        "sku",
    ],
    "nm_id": [
        "код номенклатуры",
        "номенклатура",
        "nm_id",
        "nmid",
        "nm id",
        "артикул wb",
    ],
    "op_type": [
        "обоснование для оплаты",
        "тип операции",
        "виды логистики, штрафов и доплат",
        "вид документа",
        "обоснование",
        "операция",
    ],
    "qty": [
        "кол-во",
        "количество",
        "qty",
        "quantity",
    ],
    "payout": [
        "к перечислению продавцу за реализованный товар",
        "к перечислению продавцу",
        "к перечислению",
        "сумма к перечислению",
        "выплата",
        "payout",
    ],
    "logistics": [
        "услуги по доставке товара покупателю",
        "стоимость логистики",
        "логистика",
        "доставка",
        "logistics",
    ],
    "storage": [
        "хранение",
        "стоимость хранения",
        "storage",
    ],
    "penalty": [
        "общая сумма штрафов",
        "штрафы",
        "штраф",
        "penalties",
        "penalty",
    ],
    "deduction": [
        "прочие удержания",
        "удержания",
        "удержание",
        "deductions",
        "deduction",
    ],
    "period": [
        "дата начала периода",
        "дата заказа покупателем",
        "дата операции",
        "дата продажи",
        "период",
        "дата",
    ],
}

REQUIRED_FIELDS = ("sku", "op_type", "payout")


def normalize_header(val: Any) -> str:
    if val is None:
        return ""
    s = str(val).replace("\n", " ").replace("\r", " ").strip().lower()
    s = re.sub(r"[^\w\s\-]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def normalize_sku(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        val = int(val)
    s = str(val).strip()
    return re.sub(r"\s+", " ", s)


def to_float(val: Any) -> float:
    if val is None or isinstance(val, bool):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace("\xa0", "").replace(" ", "").replace(",", ".")
    s = re.sub(r"[^\d.\-]", "", s)
    if not s or s in ("-", ".", "-."):
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def to_int(val: Any) -> int:
    if val is None or isinstance(val, bool):
        return 0
    if isinstance(val, (int, float)):
        return int(round(float(val)))
    s = str(val).strip().replace("\xa0", "").replace(" ", "").replace(",", ".")
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if not m:
        return 0
    return int(round(float(m.group(0))))


def detect_columns(headers: list[str]) -> dict[str, str]:
    norm_to_raw: dict[str, str] = {}
    for h in headers:
        nh = normalize_header(h)
        if nh and nh not in norm_to_raw:
            norm_to_raw[nh] = h

    detected: dict[str, str] = {}
    for field, aliases in FIELD_ALIASES.items():
        # 1. Exact match
        matched_raw: str | None = None
        for alias in aliases:
            na = normalize_header(alias)
            if na in norm_to_raw:
                matched_raw = norm_to_raw[na]
                break
        # 2. Substring match fallback
        if not matched_raw:
            for alias in aliases:
                na = normalize_header(alias)
                if not na:
                    continue
                for nh, raw_h in norm_to_raw.items():
                    if na in nh:
                        matched_raw = raw_h
                        break
                if matched_raw:
                    break
        if matched_raw:
            detected[field] = matched_raw

    return detected


def classify_operation(op_raw: str, payout: float, logistics: float, storage: float, penalty: float, deduction: float) -> str:
    low = (op_raw or "").strip().lower()
    if any(k in low for k in ("возврат", "return", "сторно продаж")):
        return "return"
    if any(k in low for k in ("продаж", "sale", "реализац")):
        return "sale"
    if any(k in low for k in ("логист", "доставк", "logistics")):
        return "logistics"
    if any(k in low for k in ("хранен", "storage")):
        return "storage"
    if any(k in low for k in ("штраф", "penalty")):
        return "penalty"
    if any(k in low for k in ("удержан", "deduction")):
        return "deduction"

    # Fallback by non-zero financial fields
    if abs(penalty) > 0:
        return "penalty"
    if abs(deduction) > 0:
        return "deduction"
    if abs(logistics) > 0 and abs(payout) == 0:
        return "logistics"
    if abs(storage) > 0 and abs(payout) == 0:
        return "storage"
    if payout < 0:
        return "return"
    if payout > 0:
        return "sale"
    return "other"


def _load_sheet_rows_with_indices(xlsx_path: Path) -> list[tuple[int, list[Any]]]:
    """Читает строки листа с реальным 1-based номером строки в Excel, с фолбэком в обычный режим."""
    rows_out: list[tuple[int, list[Any]]] = []
    wb = openpyxl.load_workbook(str(xlsx_path), read_only=True, data_only=True)
    ws = wb.active
    try:
        expected_row = 1
        weird_coords = False
        for row_vals in ws.iter_rows(values_only=True):
            row_list = list(row_vals)
            # In read_only mode, openpyxl doesn't expose cell.row directly; track sequential index
            # and verify sheet max_row consistency.
            rows_out.append((expected_row, row_list))
            expected_row += 1
        if ws.max_row and expected_row - 1 > ws.max_row + 5:
            weird_coords = True
    finally:
        wb.close()

    if weird_coords or not rows_out:
        wb2 = openpyxl.load_workbook(str(xlsx_path), read_only=False, data_only=True)
        ws2 = wb2.active
        try:
            rows_out = []
            for r_idx in range(1, ws2.max_row + 1):
                vals = [ws2.cell(r_idx, c_idx).value for c_idx in range(1, ws2.max_column + 1)]
                rows_out.append((r_idx, vals))
        finally:
            wb2.close()

    return rows_out


def _get_sku_costs_map(conn: sqlite3.Connection) -> dict[str, tuple[float, float, float]]:
    cost_map: dict[str, tuple[float, float, float]] = {}
    for r in conn.execute("SELECT sku, cost_price, packaging_cost, extra_unit_cost FROM sku_costs").fetchall():
        cost_map[normalize_sku(r["sku"]).lower()] = (
            float(r["cost_price"] or 0.0),
            float(r["packaging_cost"] or 0.0),
            float(r["extra_unit_cost"] or 0.0),
        )
    return cost_map


def parse_wb_report(
    conn: sqlite3.Connection,
    xlsx_path: Path | str,
    column_map: dict[str, str] | None = None,
    period_label: str | None = None,
) -> dict[str, Any]:
    path_obj = Path(xlsx_path)
    raw_rows = _load_sheet_rows_with_indices(path_obj)
    if not raw_rows:
        raise ValueError(f"Файл {path_obj.name} пуст или не содержит строк.")

    header_row_num, header_vals = raw_rows[0]
    headers = [str(v).strip() if v is not None else f"col_{idx+1}" for idx, v in enumerate(header_vals)]
    header_to_idx = {h: idx for idx, h in enumerate(headers)}

    auto_map = detect_columns(headers)
    effective_map = dict(auto_map)
    if column_map:
        for k, v in column_map.items():
            if v:
                effective_map[k] = v

    missing_required = [f for f in REQUIRED_FIELDS if f not in effective_map or effective_map[f] not in header_to_idx]

    # Detect period label if not passed explicitly
    detected_period = period_label
    if not detected_period and "period" in effective_map and effective_map["period"] in header_to_idx:
        p_idx = header_to_idx[effective_map["period"]]
        periods_found: list[str] = []
        for _, r_vals in raw_rows[1:]:
            if p_idx < len(r_vals) and r_vals[p_idx] is not None:
                val_str = str(r_vals[p_idx]).strip()[:10]
                if val_str:
                    periods_found.append(val_str)
        if periods_found:
            detected_period = f"{min(periods_found)}..{max(periods_found)}"

    status = "needs_mapping" if missing_required else "parsed"
    cur = conn.execute(
        """
        INSERT INTO wb_reports(filename, period_label, column_map_json, status, rows_total)
        VALUES (?, ?, ?, ?, 0)
        """,
        (path_obj.name, detected_period, json.dumps(effective_map, ensure_ascii=False), status),
    )
    report_id = int(cur.lastrowid)

    if missing_required:
        conn.commit()
        return {
            "report_id": report_id,
            "status": "needs_mapping",
            "missing_fields": missing_required,
            "detected_headers": headers,
            "column_map": effective_map,
        }

    sku_costs_map = _get_sku_costs_map(conn)

    def idx_for(field: str) -> int | None:
        h_name = effective_map.get(field)
        return header_to_idx.get(h_name) if h_name else None

    i_sku = idx_for("sku")
    i_nm = idx_for("nm_id")
    i_op = idx_for("op_type")
    i_qty = idx_for("qty")
    i_payout = idx_for("payout")
    i_log = idx_for("logistics")
    i_stor = idx_for("storage")
    i_pen = idx_for("penalty")
    i_ded = idx_for("deduction")

    parsed_count = 0
    sku_agg: dict[str, dict[str, Any]] = {}

    for source_row, r_vals in raw_rows[1:]:
        if source_row <= header_row_num:
            continue
        if all(v is None or str(v).strip() == "" for v in r_vals):
            continue

        def cell(col_idx: int | None) -> Any:
            if col_idx is None or col_idx >= len(r_vals):
                return None
            return r_vals[col_idx]

        sku = normalize_sku(cell(i_sku))
        if not sku:
            sku = f"ROW_{source_row}"
        nm_id_raw = cell(i_nm)
        nm_id = str(nm_id_raw).strip() if nm_id_raw is not None and str(nm_id_raw).strip() else None

        op_raw_val = cell(i_op)
        op_raw_type = str(op_raw_val).strip() if op_raw_val is not None else ""

        qty = to_int(cell(i_qty))
        payout = round(to_float(cell(i_payout)), 2)
        logistics = round(to_float(cell(i_log)), 2)
        storage = round(to_float(cell(i_stor)), 2)
        penalty = round(to_float(cell(i_pen)), 2)
        deduction = round(to_float(cell(i_ded)), 2)

        op_category = classify_operation(op_raw_type, payout, logistics, storage, penalty, deduction)

        c_buy, c_pack, c_extra = sku_costs_map.get(sku.lower(), (0.0, 0.0, 0.0))
        unit_cost = round(c_buy + c_pack + c_extra, 2)

        # Signed quantity impact for COGS
        signed_qty = 0
        if op_category == "sale":
            signed_qty = abs(qty) if qty != 0 else 1
        elif op_category == "return":
            signed_qty = -abs(qty) if qty != 0 else -1

        cogs_row = round(signed_qty * unit_cost, 2)
        # Note: in WB reports, logistics/storage/penalties/deductions may appear either in dedicated columns
        # or already deducted in payout; we subtract dedicated cost columns if present and non-zero.
        row_outflow = abs(logistics) + abs(storage) + abs(penalty) + abs(deduction)
        est_net_profit = round(payout - row_outflow - cogs_row, 2)

        conn.execute(
            """
            INSERT INTO wb_report_rows(
                report_id, source_row, sku, nm_id, op_category, op_raw_type, qty,
                payout_amount, logistics_amount, storage_amount, penalty_amount,
                deduction_amount, unit_cost_used, est_net_profit
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                report_id, source_row, sku, nm_id, op_category, op_raw_type, qty,
                payout, logistics, storage, penalty, deduction, unit_cost, est_net_profit,
            ),
        )
        parsed_count += 1

        agg = sku_agg.setdefault(
            sku,
            {
                "units_sold": 0,
                "units_returned": 0,
                "payout_total": 0.0,
                "logistics_total": 0.0,
                "storage_total": 0.0,
                "penalties_total": 0.0,
                "deductions_total": 0.0,
                "cogs_total": 0.0,
                "net_profit_total": 0.0,
                "worst_score": 0.0,
                "top_issue_row": None,
                "top_issue_note": None,
            },
        )

        if op_category == "sale":
            agg["units_sold"] += abs(qty) if qty != 0 else 1
        elif op_category == "return":
            agg["units_returned"] += abs(qty) if qty != 0 else 1

        agg["payout_total"] = round(agg["payout_total"] + payout, 2)
        agg["logistics_total"] = round(agg["logistics_total"] + abs(logistics), 2)
        agg["storage_total"] = round(agg["storage_total"] + abs(storage), 2)
        agg["penalties_total"] = round(agg["penalties_total"] + abs(penalty), 2)
        agg["deductions_total"] = round(agg["deductions_total"] + abs(deduction), 2)
        agg["cogs_total"] = round(agg["cogs_total"] + cogs_row, 2)
        agg["net_profit_total"] = round(agg["net_profit_total"] + est_net_profit, 2)

        # Track worst single row for this SKU (largest deduction/penalty/loss)
        issue_magnitude = max(
            abs(penalty),
            abs(deduction),
            abs(logistics),
            abs(storage),
            abs(est_net_profit) if est_net_profit < 0 else 0.0,
        )
        if issue_magnitude > agg["worst_score"] and issue_magnitude > 0:
            agg["worst_score"] = issue_magnitude
            agg["top_issue_row"] = source_row
            reasons = []
            if abs(penalty) > 0:
                reasons.append(f"штраф {abs(penalty):.2f}")
            if abs(deduction) > 0:
                reasons.append(f"удержание {abs(deduction):.2f}")
            if abs(logistics) > 0:
                reasons.append(f"логистика {abs(logistics):.2f}")
            if abs(storage) > 0:
                reasons.append(f"хранение {abs(storage):.2f}")
            if est_net_profit < 0:
                reasons.append(f"убыток по строке {est_net_profit:.2f}")
            label_op = op_raw_type or op_category
            agg["top_issue_note"] = f"Строка {source_row} ({label_op}): " + ", ".join(reasons)

    for sku, agg in sku_agg.items():
        conn.execute(
            """
            INSERT INTO wb_sku_summaries(
                report_id, sku, units_sold, units_returned, payout_total,
                logistics_total, storage_total, penalties_total, deductions_total,
                cogs_total, net_profit_total, top_issue_row, top_issue_note
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                report_id, sku, agg["units_sold"], agg["units_returned"],
                agg["payout_total"], agg["logistics_total"], agg["storage_total"],
                agg["penalties_total"], agg["deductions_total"], agg["cogs_total"],
                agg["net_profit_total"], agg["top_issue_row"], agg["top_issue_note"],
            ),
        )

    conn.execute("UPDATE wb_reports SET rows_total = ? WHERE id = ?", (parsed_count, report_id))
    conn.commit()
    return build_reconciliation_summary(conn, report_id)


def build_reconciliation_summary(conn: sqlite3.Connection, report_id: int) -> dict[str, Any]:
    rep = conn.execute("SELECT * FROM wb_reports WHERE id = ?", (report_id,)).fetchone()
    if not rep:
        raise ValueError(f"Отчёт с id={report_id} не найден.")

    totals_row = conn.execute(
        """
        SELECT
            COUNT(*) AS total_rows,
            COALESCE(SUM(payout_amount), 0.0) AS payout_sum,
            COALESCE(SUM(ABS(logistics_amount)), 0.0) AS logistics_sum,
            COALESCE(SUM(ABS(storage_amount)), 0.0) AS storage_sum,
            COALESCE(SUM(ABS(penalty_amount)), 0.0) AS penalty_sum,
            COALESCE(SUM(ABS(deduction_amount)), 0.0) AS deduction_sum,
            COALESCE(SUM(est_net_profit), 0.0) AS est_net_profit_sum
        FROM wb_report_rows
        WHERE report_id = ?
        """,
        (report_id,),
    ).fetchone()

    cogs_row = conn.execute(
        "SELECT COALESCE(SUM(cogs_total), 0.0) AS cogs_sum FROM wb_sku_summaries WHERE report_id = ?",
        (report_id,),
    ).fetchone()

    loss_skus = [
        dict(r)
        for r in conn.execute(
            """
            SELECT sku, units_sold, units_returned, payout_total, logistics_total,
                   storage_total, penalties_total, deductions_total, cogs_total,
                   net_profit_total, top_issue_row, top_issue_note
            FROM wb_sku_summaries
            WHERE report_id = ?
            ORDER BY net_profit_total ASC
            LIMIT 10
            """,
            (report_id,),
        ).fetchall()
    ]

    # Top individual deductions / penalties / negative rows with exact source_row
    large_deductions = [
        dict(r)
        for r in conn.execute(
            """
            SELECT id, source_row, sku, nm_id, op_category, op_raw_type, qty,
                   payout_amount, logistics_amount, storage_amount, penalty_amount,
                   deduction_amount, est_net_profit,
                   (ABS(penalty_amount) + ABS(deduction_amount) + ABS(logistics_amount) + ABS(storage_amount)) AS impact_score
            FROM wb_report_rows
            WHERE report_id = ?
              AND (ABS(penalty_amount) > 0 OR ABS(deduction_amount) > 0 OR est_net_profit < 0)
            ORDER BY impact_score DESC, ABS(est_net_profit) DESC
            LIMIT 15
            """,
            (report_id,),
        ).fetchall()
    ]

    total_deductions_all = round(
        float(totals_row["logistics_sum"])
        + float(totals_row["storage_sum"])
        + float(totals_row["penalty_sum"])
        + float(totals_row["deduction_sum"]),
        2,
    )

    return {
        "report_id": report_id,
        "filename": rep["filename"],
        "period_label": rep["period_label"],
        "status": rep["status"],
        "rows_total": int(totals_row["total_rows"]),
        "totals": {
            "payout_sum": round(float(totals_row["payout_sum"]), 2),
            "logistics_sum": round(float(totals_row["logistics_sum"]), 2),
            "storage_sum": round(float(totals_row["storage_sum"]), 2),
            "penalty_sum": round(float(totals_row["penalty_sum"]), 2),
            "deduction_sum": round(float(totals_row["deduction_sum"]), 2),
            "total_deductions_and_fees": total_deductions_all,
            "cogs_sum": round(float(cogs_row["cogs_sum"]), 2),
            "est_net_profit_sum": round(float(totals_row["est_net_profit_sum"]), 2),
        },
        "top_loss_skus": loss_skus,
        "top_large_deductions": large_deductions,
    }
