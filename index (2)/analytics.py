from __future__ import annotations

import sqlite3
from statistics import median
from typing import Any


DIMENSION_KEYWORDS = (
    "габарит",
    "обмер",
    "короб",
    "размер",
    "киз",
    "маркиров",
    "штраф",
    "занижен",
    "пересорт",
)


def build_core_audit_modules(conn: sqlite3.Connection, report_id: int) -> dict[str, Any]:
    """
    Ядро MVP v1 (4-в-1) поверх одного еженедельного отчёта WB:
    - Модуль № 2: Анти-штраф по габаритам и скачкам логистики + шаблон претензии в WB
    - Модуль № 8: Детектор возвратов и «покатушек»
    - Модуль № 5: Аудитор платного хранения (Анти-неликвид)
    """
    rep = conn.execute("SELECT * FROM wb_reports WHERE id = ?", (report_id,)).fetchone()
    if not rep:
        raise ValueError(f"Отчёт id={report_id} не найден.")

    rows = [
        dict(r)
        for r in conn.execute(
            """
            SELECT id, source_row, sku, nm_id, op_category, op_raw_type, qty,
                   payout_amount, logistics_amount, storage_amount, penalty_amount,
                   deduction_amount, est_net_profit
            FROM wb_report_rows
            WHERE report_id = ?
            ORDER BY source_row ASC
            """,
            (report_id,),
        ).fetchall()
    ]

    summaries = [
        dict(r)
        for r in conn.execute(
            """
            SELECT sku, units_sold, units_returned, payout_total, logistics_total,
                   storage_total, penalties_total, deductions_total, cogs_total,
                   net_profit_total, top_issue_row, top_issue_note
            FROM wb_sku_summaries
            WHERE report_id = ?
            ORDER BY net_profit_total ASC
            """,
            (report_id,),
        ).fetchall()
    ]

    # --- МОДУЛЬ № 2: Анти-штраф по габаритам и скачкам логистики ---
    # 1) Считаем медианную логистику на 1 операцию/шт по каждому SKU для выявления скачков
    sku_log_samples: dict[str, list[float]] = {}
    for r in rows:
        log_abs = abs(float(r["logistics_amount"] or 0.0))
        if log_abs > 0:
            q = max(1, abs(int(r["qty"] or 0)))
            sku_log_samples.setdefault(r["sku"], []).append(log_abs / q)

    sku_log_median: dict[str, float] = {
        sku: round(median(vals), 2) for sku, vals in sku_log_samples.items() if vals
    }
    global_log_vals = [v for vals in sku_log_samples.values() for v in vals]
    global_log_median = round(median(global_log_vals), 2) if global_log_vals else 0.0

    penalty_rows: list[dict[str, Any]] = []
    logistics_spike_rows: list[dict[str, Any]] = []
    total_claimable = 0.0

    for r in rows:
        pen = abs(float(r["penalty_amount"] or 0.0))
        log_abs = abs(float(r["logistics_amount"] or 0.0))
        raw_low = (r["op_raw_type"] or "").lower()
        q = max(1, abs(int(r["qty"] or 0)))
        log_per_unit = round(log_abs / q, 2) if log_abs > 0 else 0.0

        # Штрафы (габариты, маркировка, прочие)
        if pen > 0 or any(k in raw_low for k in ("габарит", "обмер", "короб")):
            is_dim = any(k in raw_low for k in DIMENSION_KEYWORDS)
            amount = pen if pen > 0 else abs(float(r["deduction_amount"] or 0.0))
            if amount > 0:
                total_claimable = round(total_claimable + amount, 2)
                penalty_rows.append(
                    {
                        "source_row": r["source_row"],
                        "sku": r["sku"],
                        "nm_id": r["nm_id"],
                        "op_raw_type": r["op_raw_type"] or r["op_category"],
                        "amount": round(amount, 2),
                        "is_dimension_related": is_dim,
                        "action": "Зафиксировать фото замеров короба и подать обращение на пересчёт"
                        if is_dim
                        else "Проверить основание штрафа в строке отчёта",
                    }
                )

        # Скачки логистики: если > 1.6x от медианы SKU (или глобальной медианы) и переплата >= 50 руб
        base_log = sku_log_median.get(r["sku"], global_log_median)
        if log_abs > 0 and base_log > 0 and log_per_unit >= max(base_log * 1.6, base_log + 50.0):
            overpay = round((log_per_unit - base_log) * q, 2)
            total_claimable = round(total_claimable + overpay, 2)
            logistics_spike_rows.append(
                {
                    "source_row": r["source_row"],
                    "sku": r["sku"],
                    "op_raw_type": r["op_raw_type"] or r["op_category"],
                    "logistics_amount": round(log_abs, 2),
                    "log_per_unit": log_per_unit,
                    "baseline_per_unit": base_log,
                    "estimated_overpay": overpay,
                }
            )

    penalty_rows.sort(key=lambda x: x["amount"], reverse=True)
    logistics_spike_rows.sort(key=lambda x: x["estimated_overpay"], reverse=True)

    claim_text = _build_wb_claim_draft(
        filename=rep["filename"],
        period_label=rep["period_label"] or rep["filename"],
        penalty_rows=penalty_rows,
        logistics_spike_rows=logistics_spike_rows,
        total_claimable=total_claimable,
    )

    # --- МОДУЛЬ № 8: Детектор возвратов и «покатушек» ---
    returns_alerts: list[dict[str, Any]] = []
    total_units_sold = 0
    total_units_returned = 0
    total_return_logistics_loss = 0.0

    for s in summaries:
        sold = int(s["units_sold"] or 0)
        ret = int(s["units_returned"] or 0)
        payout = float(s["payout_total"] or 0.0)
        logistics = float(s["logistics_total"] or 0.0)
        total_units_sold += sold
        total_units_returned += ret

        total_flow = sold + ret
        return_rate_pct = round((ret / total_flow) * 100.0, 1) if total_flow > 0 else 0.0
        log_share_pct = round((logistics / payout) * 100.0, 1) if payout > 0 else (100.0 if logistics > 0 else 0.0)

        # Оценка прямых потерь на логистике возвратов (пропорция или фактическая логистика строк возвратов)
        ret_rows_log = sum(
            abs(float(r["logistics_amount"] or 0.0))
            for r in rows
            if r["sku"] == s["sku"] and r["op_category"] == "return"
        )
        # Если в отчёте обратная логистика отдельно не выделена, оцениваем через долю возвратов
        est_return_log_loss = round(
            ret_rows_log if ret_rows_log > 0 else (logistics * (ret / total_flow) if total_flow > 0 else 0.0),
            2,
        )
        total_return_logistics_loss = round(total_return_logistics_loss + est_return_log_loss, 2)

        if ret > 0 and (return_rate_pct >= 10.0 or log_share_pct >= 20.0):
            severity = "critical" if return_rate_pct >= 20.0 or s["net_profit_total"] < 0 else "warning"
            returns_alerts.append(
                {
                    "sku": s["sku"],
                    "units_sold": sold,
                    "units_returned": ret,
                    "return_rate_pct": return_rate_pct,
                    "logistics_total": round(logistics, 2),
                    "log_share_pct": log_share_pct,
                    "est_return_log_loss": est_return_log_loss,
                    "severity": severity,
                    "recommendation": "Уточнить размерную сетку/совместимость в карточке и проверить упаковку на брак",
                }
            )

    returns_alerts.sort(key=lambda x: (x["est_return_log_loss"], x["return_rate_pct"]), reverse=True)
    overall_return_rate_pct = (
        round((total_units_returned / (total_units_sold + total_units_returned)) * 100.0, 1)
        if (total_units_sold + total_units_returned) > 0
        else 0.0
    )

    # --- МОДУЛЬ № 5: Аудитор платного хранения (Анти-неликвид) ---
    storage_alerts: list[dict[str, Any]] = []
    total_storage = 0.0

    for s in summaries:
        stor = float(s["storage_total"] or 0.0)
        payout = float(s["payout_total"] or 0.0)
        net_p = float(s["net_profit_total"] or 0.0)
        sold = int(s["units_sold"] or 0)
        total_storage = round(total_storage + stor, 2)

        if stor <= 0:
            continue

        stor_share_pct = round((stor / payout) * 100.0, 1) if payout > 0 else 100.0
        is_deadstock = sold == 0 and stor > 0
        is_heavy = stor_share_pct >= 10.0 or (net_p < 0 and stor >= 50.0)

        if is_deadstock or is_heavy:
            status_label = "НЕЛИКВИД (0 продаж)" if is_deadstock else "ВЫСОКОЕ ХРАНЕНИЕ"
            rec = (
                "Срочно запустить распродажу остатка или оформить вывоз со склада WB"
                if is_deadstock
                else "Проверить оборачиваемость и не подсортировывать до снижения остатка"
            )
            storage_alerts.append(
                {
                    "sku": s["sku"],
                    "units_sold": sold,
                    "storage_total": round(stor, 2),
                    "payout_total": round(payout, 2),
                    "storage_share_pct": stor_share_pct,
                    "net_profit_total": round(net_p, 2),
                    "status_label": status_label,
                    "recommendation": rec,
                }
            )

    storage_alerts.sort(key=lambda x: x["storage_total"], reverse=True)

    return {
        "anti_penalty": {
            "penalty_count": len(penalty_rows),
            "logistics_spike_count": len(logistics_spike_rows),
            "total_claimable": total_claimable,
            "penalty_rows": penalty_rows,
            "logistics_spike_rows": logistics_spike_rows,
            "claim_draft": claim_text,
        },
        "returns_detector": {
            "total_units_sold": total_units_sold,
            "total_units_returned": total_units_returned,
            "overall_return_rate_pct": overall_return_rate_pct,
            "total_return_logistics_loss": total_return_logistics_loss,
            "alerts": returns_alerts,
        },
        "storage_auditor": {
            "total_storage": total_storage,
            "deadstock_count": sum(1 for a in storage_alerts if "НЕЛИКВИД" in a["status_label"]),
            "alerts": storage_alerts,
        },
    }


def _build_wb_claim_draft(
    filename: str,
    period_label: str,
    penalty_rows: list[dict[str, Any]],
    logistics_spike_rows: list[dict[str, Any]],
    total_claimable: float,
) -> str:
    if not penalty_rows and not logistics_spike_rows:
        return "В данном отчёте критичных штрафов и аномальных скачков логистики для оспаривания не выявлено."

    lines = [
        f"Добрый день! Прошу провести проверку и перерасчёт некорректных начислений по еженедельному отчёту детализации ({period_label}, файл {filename}).",
        "",
    ]
    if penalty_rows:
        lines.append("1. Штрафы и спорные удержания:")
        for p in penalty_rows[:15]:
            nm_part = f" (nm_id: {p['nm_id']})" if p.get("nm_id") else ""
            lines.append(
                f"• Строка {p['source_row']} | Артикул {p['sku']}{nm_part} | {p['op_raw_type']} — {p['amount']:.2f} руб."
            )
        lines.append("")

    if logistics_spike_rows:
        lines.append("2. Аномальное завышение стоимости логистики относительно базовых габаритов SKU:")
        for l in logistics_spike_rows[:15]:
            lines.append(
                f"• Строка {l['source_row']} | Артикул {l['sku']} | Начислено {l['logistics_amount']:.2f} руб. "
                f"({l['log_per_unit']:.2f} руб./шт при норме {l['baseline_per_unit']:.2f} руб./шт, переплата ~{l['estimated_overpay']:.2f} руб.)"
            )
        lines.append("")

    lines.extend(
        [
            f"Предварительная сумма к проверке и корректировке: {total_claimable:.2f} руб.",
            "Фотографии фактических замеров упаковки с линейкой и весом товара готовы предоставить по запросу.",
            "Прошу произвести перерасчёт в ближайшем финансовом отчёте.",
        ]
    )
    return "\n".join(lines)
