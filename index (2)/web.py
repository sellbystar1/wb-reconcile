from __future__ import annotations

import csv
import io
import json
import sqlite3
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import HTMLResponse, RedirectResponse, StreamingResponse
from fastapi.templating import Jinja2Templates

from app.analytics import build_core_audit_modules
from app.db import DEFAULT_DB_PATH, init_db
from app.promo_simulator import export_promo_decision_xlsx, run_promo_simulation
from app.wb_parser import build_reconciliation_summary, normalize_sku, parse_wb_report, to_float

UPLOAD_DIR = Path("data/uploads/wb")
UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
PROMO_UPLOAD_DIR = Path("data/uploads/promo")
PROMO_UPLOAD_DIR.mkdir(parents=True, exist_ok=True)

DEFAULT_PLAN_PRICE = 1490.0
DEFAULT_TRIAL_DAYS = 7

app = FastAPI(title="WB Reconcile MVP v1 + Promo Simulator")
templates = Jinja2Templates(directory="app/templates")


def _get_db() -> sqlite3.Connection:
    return init_db(DEFAULT_DB_PATH)


@app.on_event("startup")
def on_startup() -> None:
    conn = _get_db()
    conn.close()


def get_or_create_subscription(conn: sqlite3.Connection, seller_email: str = "demo@seller.local") -> dict[str, Any]:
    clean_email = (seller_email or "demo@seller.local").strip().lower()
    row = conn.execute(
        "SELECT * FROM subscriptions WHERE seller_email = ? ORDER BY id DESC LIMIT 1",
        (clean_email,),
    ).fetchone()
    if row:
        return dict(row)
    now = datetime.utcnow()
    trial_end = (now + timedelta(days=DEFAULT_TRIAL_DAYS)).strftime("%Y-%m-%d %H:%M:%S")
    cur = conn.execute(
        """
        INSERT INTO subscriptions(seller_email, plan_name, price_rub, status, trial_ends_at, active_until)
        VALUES (?, 'weekly_reconcile', ?, 'trial', ?, ?)
        """,
        (clean_email, DEFAULT_PLAN_PRICE, trial_end, trial_end),
    )
    conn.commit()
    created = conn.execute("SELECT * FROM subscriptions WHERE id = ?", (cur.lastrowid,)).fetchone()
    return dict(created)


def evaluate_subscription_access(sub: dict[str, Any], now: datetime | None = None) -> dict[str, Any]:
    ref_now = now or datetime.utcnow()
    status = (sub.get("status") or "trial").lower()
    active_until_str = sub.get("active_until") or sub.get("trial_ends_at")
    active_until_dt: datetime | None = None
    if active_until_str:
        try:
            active_until_dt = datetime.strptime(str(active_until_str)[:19], "%Y-%m-%d %H:%M:%S")
        except ValueError:
            active_until_dt = None

    is_expired = bool(active_until_dt and ref_now > active_until_dt)
    if status == "canceled":
        return {"allowed": False, "reason": "Подписка отменена", "days_left": 0}
    if is_expired:
        return {"allowed": False, "reason": "Срок доступа/триала истёк — требуется оплата подписки", "days_left": 0}

    days_left = max(0, int((active_until_dt - ref_now).total_seconds() // 86400)) if active_until_dt else 0
    return {"allowed": True, "reason": f"Активно ({status})", "days_left": days_left}


def activate_subscription(
    conn: sqlite3.Connection,
    subscription_id: int,
    days: int = 30,
    amount_rub: float = DEFAULT_PLAN_PRICE,
    provider: str = "manual_test",
    external_ref: str | None = None,
) -> dict[str, Any]:
    sub = conn.execute("SELECT * FROM subscriptions WHERE id = ?", (subscription_id,)).fetchone()
    if not sub:
        raise ValueError(f"Подписка id={subscription_id} не найдена.")

    now = datetime.utcnow()
    base_dt = now
    if sub["active_until"]:
        try:
            parsed_until = datetime.strptime(str(sub["active_until"])[:19], "%Y-%m-%d %H:%M:%S")
            if parsed_until > now:
                base_dt = parsed_until
        except ValueError:
            pass

    new_until = (base_dt + timedelta(days=days)).strftime("%Y-%m-%d %H:%M:%S")
    conn.execute(
        "UPDATE subscriptions SET status = 'active', active_until = ? WHERE id = ?",
        (new_until, subscription_id),
    )
    conn.execute(
        """
        INSERT INTO payment_events(subscription_id, provider, amount_rub, status, external_ref)
        VALUES (?, ?, ?, 'paid', ?)
        """,
        (subscription_id, provider, amount_rub, external_ref or f"pay_{subscription_id}_{int(now.timestamp())}"),
    )
    conn.commit()
    updated = conn.execute("SELECT * FROM subscriptions WHERE id = ?", (subscription_id,)).fetchone()
    return dict(updated)


def build_week_comparison(conn: sqlite3.Connection, current_report_id: int) -> dict[str, Any] | None:
    cur_rep = conn.execute("SELECT * FROM wb_reports WHERE id = ?", (current_report_id,)).fetchone()
    if not cur_rep:
        return None
    prev_rep = conn.execute(
        "SELECT * FROM wb_reports WHERE id < ? AND status = 'parsed' ORDER BY id DESC LIMIT 1",
        (current_report_id,),
    ).fetchone()
    if not prev_rep:
        return None

    cur_sum = build_reconciliation_summary(conn, current_report_id)["totals"]
    prev_sum = build_reconciliation_summary(conn, int(prev_rep["id"]))["totals"]

    return {
        "prev_report_id": int(prev_rep["id"]),
        "prev_period": prev_rep["period_label"] or prev_rep["filename"],
        "cur_period": cur_rep["period_label"] or cur_rep["filename"],
        "profit_delta": round(cur_sum["est_net_profit_sum"] - prev_sum["est_net_profit_sum"], 2),
        "deductions_delta": round(cur_sum["total_deductions_and_fees"] - prev_sum["total_deductions_and_fees"], 2),
        "payout_delta": round(cur_sum["payout_sum"] - prev_sum["payout_sum"], 2),
    }


def format_telegram_digest(
    summary: dict[str, Any],
    core_audit: dict[str, Any] | None = None,
    comparison: dict[str, Any] | None = None,
) -> str:
    t = summary["totals"]
    lines = [
        f"📊 Сверка WB #{summary['report_id']} ({summary.get('period_label') or summary['filename']})",
        f"• Выплаты: {t['payout_sum']:.2f}",
        f"• Логистика/хранение/штрафы/удержания: {t['total_deductions_and_fees']:.2f}",
        f"• Себестоимость (COGS): {t['cogs_sum']:.2f}",
        f"• Расчётная чистая прибыль: {t['est_net_profit_sum']:.2f}",
    ]
    if comparison:
        lines.append(
            f"📈 К прошлой неделе ({comparison['prev_period']}): "
            f"прибыль {comparison['profit_delta']:+.2f}, списания {comparison['deductions_delta']:+.2f}"
        )
    if core_audit:
        ap = core_audit["anti_penalty"]
        rd = core_audit["returns_detector"]
        sa = core_audit["storage_auditor"]
        if ap["total_claimable"] > 0:
            lines.append(
                f"🛡️ Анти-штраф: к проверке/оспариванию {ap['total_claimable']:.2f} "
                f"(штрафов: {ap['penalty_count']}, скачков логистики: {ap['logistics_spike_count']})"
            )
        if rd["alerts"]:
            lines.append(
                f"🔄 Возвраты: {rd['overall_return_rate_pct']}% (потери на логистике ~{rd['total_return_logistics_loss']:.2f})"
            )
        if sa["deadstock_count"] > 0:
            lines.append(f"📦 Неликвид на платном хранении: {sa['deadstock_count']} SKU (0 продаж)")
    if summary.get("top_loss_skus"):
        worst = summary["top_loss_skus"][0]
        lines.append(f"⚠️ Худший SKU: {worst['sku']} ({worst['net_profit_total']:.2f}) — {worst.get('top_issue_note') or ''}")
    return "\n".join(lines)


def _fetch_reports(conn: sqlite3.Connection) -> list[dict[str, Any]]:
    rows = conn.execute(
        "SELECT id, filename, period_label, status, rows_total, created_at FROM wb_reports ORDER BY id DESC"
    ).fetchall()
    return [dict(r) for r in rows]


def _fetch_sku_costs(conn: sqlite3.Connection) -> list[dict[str, Any]]:
    rows = conn.execute(
        """
        SELECT sku, cost_price, packaging_cost, extra_unit_cost,
               (cost_price + packaging_cost + extra_unit_cost) AS total_unit_cost,
               updated_at
        FROM sku_costs
        ORDER BY sku ASC
        """
    ).fetchall()
    return [dict(r) for r in rows]


def _fetch_latest_promo_sim(conn: sqlite3.Connection, sim_id: int | None = None) -> dict[str, Any] | None:
    if sim_id is not None:
        row = conn.execute("SELECT * FROM promo_simulations WHERE id = ?", (sim_id,)).fetchone()
    else:
        row = conn.execute("SELECT * FROM promo_simulations ORDER BY id DESC LIMIT 1").fetchone()
    if not row:
        return None
    d = dict(row)
    d["items"] = json.loads(d.get("results_json") or "[]")
    return d


def _recalculate_report_with_costs(conn: sqlite3.Connection, report_id: int) -> None:
    cost_map: dict[str, float] = {}
    for r in conn.execute(
        "SELECT sku, (cost_price + packaging_cost + extra_unit_cost) AS ucost FROM sku_costs"
    ).fetchall():
        cost_map[normalize_sku(r["sku"]).lower()] = round(float(r["ucost"] or 0.0), 2)

    rows = conn.execute(
        """
        SELECT id, source_row, sku, op_category, op_raw_type, qty,
               payout_amount, logistics_amount, storage_amount, penalty_amount, deduction_amount
        FROM wb_report_rows
        WHERE report_id = ?
        ORDER BY source_row ASC, id ASC
        """,
        (report_id,),
    ).fetchall()

    sku_agg: dict[str, dict[str, Any]] = {}
    for r in rows:
        sku = normalize_sku(r["sku"])
        ucost = cost_map.get(sku.lower(), 0.0)
        op_cat = r["op_category"]
        qty = int(r["qty"] or 0)
        payout = float(r["payout_amount"] or 0.0)
        logistics = float(r["logistics_amount"] or 0.0)
        storage = float(r["storage_amount"] or 0.0)
        penalty = float(r["penalty_amount"] or 0.0)
        deduction = float(r["deduction_amount"] or 0.0)

        signed_qty = 0
        if op_cat == "sale":
            signed_qty = abs(qty) if qty != 0 else 1
        elif op_cat == "return":
            signed_qty = -abs(qty) if qty != 0 else -1

        cogs_row = round(signed_qty * ucost, 2)
        row_outflow = abs(logistics) + abs(storage) + abs(penalty) + abs(deduction)
        est_net = round(payout - row_outflow - cogs_row, 2)

        conn.execute(
            "UPDATE wb_report_rows SET unit_cost_used = ?, est_net_profit = ? WHERE id = ?",
            (ucost, est_net, r["id"]),
        )

        agg = sku_agg.setdefault(
            sku,
            {
                "units_sold": 0, "units_returned": 0, "payout_total": 0.0,
                "logistics_total": 0.0, "storage_total": 0.0, "penalties_total": 0.0,
                "deductions_total": 0.0, "cogs_total": 0.0, "net_profit_total": 0.0,
                "worst_score": 0.0, "top_issue_row": None, "top_issue_note": None,
            },
        )
        if op_cat == "sale":
            agg["units_sold"] += abs(qty) if qty != 0 else 1
        elif op_cat == "return":
            agg["units_returned"] += abs(qty) if qty != 0 else 1

        agg["payout_total"] = round(agg["payout_total"] + payout, 2)
        agg["logistics_total"] = round(agg["logistics_total"] + abs(logistics), 2)
        agg["storage_total"] = round(agg["storage_total"] + abs(storage), 2)
        agg["penalties_total"] = round(agg["penalties_total"] + abs(penalty), 2)
        agg["deductions_total"] = round(agg["deductions_total"] + abs(deduction), 2)
        agg["cogs_total"] = round(agg["cogs_total"] + cogs_row, 2)
        agg["net_profit_total"] = round(agg["net_profit_total"] + est_net, 2)

        issue_mag = max(abs(penalty), abs(deduction), abs(logistics), abs(storage), abs(est_net) if est_net < 0 else 0.0)
        source_row = int(r["source_row"])
        if issue_mag > agg["worst_score"] and issue_mag > 0:
            agg["worst_score"] = issue_mag
            agg["top_issue_row"] = source_row
            reasons = []
            if abs(penalty) > 0: reasons.append(f"штраф {abs(penalty):.2f}")
            if abs(deduction) > 0: reasons.append(f"удержание {abs(deduction):.2f}")
            if abs(logistics) > 0: reasons.append(f"логистика {abs(logistics):.2f}")
            if abs(storage) > 0: reasons.append(f"хранение {abs(storage):.2f}")
            if est_net < 0: reasons.append(f"убыток по строке {est_net:.2f}")
            label_op = r["op_raw_type"] or op_cat
            agg["top_issue_note"] = f"Строка {source_row} ({label_op}): " + ", ".join(reasons)

    conn.execute("DELETE FROM wb_sku_summaries WHERE report_id = ?", (report_id,))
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
    conn.commit()


@app.get("/", response_class=HTMLResponse)
def dashboard(
    request: Request,
    report_id: int | None = None,
    sim_id: int | None = None,
    message: str | None = None,
) -> HTMLResponse:
    conn = _get_db()
    try:
        reports = _fetch_reports(conn)
        sku_costs = _fetch_sku_costs(conn)
        sub = get_or_create_subscription(conn)
        access = evaluate_subscription_access(sub)
        promo_sim = _fetch_latest_promo_sim(conn, sim_id=sim_id)

        active_summary: dict[str, Any] | None = None
        core_audit: dict[str, Any] | None = None
        comparison: dict[str, Any] | None = None
        tg_digest: str | None = None
        sku_table: list[dict[str, Any]] = []
        selected_id = report_id if report_id is not None else (reports[0]["id"] if reports else None)

        if selected_id is not None:
            rep = conn.execute("SELECT * FROM wb_reports WHERE id = ?", (selected_id,)).fetchone()
            if rep and rep["status"] == "parsed":
                active_summary = build_reconciliation_summary(conn, selected_id)
                core_audit = build_core_audit_modules(conn, selected_id)
                comparison = build_week_comparison(conn, selected_id)
                tg_digest = format_telegram_digest(active_summary, core_audit, comparison)
                sku_table = [
                    dict(r)
                    for r in conn.execute(
                        """
                        SELECT sku, units_sold, units_returned, payout_total, logistics_total,
                               storage_total, penalties_total, deductions_total, cogs_total,
                               net_profit_total, top_issue_row, top_issue_note
                        FROM wb_sku_summaries WHERE report_id = ? ORDER BY net_profit_total ASC, sku ASC
                        """,
                        (selected_id,),
                    ).fetchall()
                ]
            elif rep:
                active_summary = {
                    "report_id": rep["id"], "filename": rep["filename"],
                    "period_label": rep["period_label"], "status": rep["status"],
                    "rows_total": rep["rows_total"], "column_map": json.loads(rep["column_map_json"] or "{}"),
                }

        return templates.TemplateResponse(
            "dashboard.html",
            {
                "request": request,
                "reports": reports,
                "selected_report_id": selected_id,
                "summary": active_summary,
                "core_audit": core_audit,
                "comparison": comparison,
                "tg_digest": tg_digest,
                "sku_table": sku_table,
                "sku_costs": sku_costs,
                "promo_sim": promo_sim,
                "subscription": sub,
                "access": access,
                "message": message,
            },
        )
    finally:
        conn.close()


@app.post("/upload-report")
async def upload_report(file: UploadFile = File(...), period_label: str = Form("")) -> RedirectResponse:
    if not file.filename:
        raise HTTPException(status_code=400, detail="Файл не выбран.")
    conn = _get_db()
    try:
        sub = get_or_create_subscription(conn)
        acc = evaluate_subscription_access(sub)
        if not acc["allowed"]:
            raise HTTPException(status_code=402, detail=acc["reason"])

        safe_name = Path(file.filename).name
        target_path = UPLOAD_DIR / safe_name
        content = await file.read()
        target_path.write_bytes(content)

        res = parse_wb_report(conn, target_path, period_label=period_label.strip() or None)
        rep_id = res["report_id"]
        return RedirectResponse(url=f"/?report_id={rep_id}&message=Отчёт #{rep_id} разобран (4 модуля ядра готовы)", status_code=303)
    finally:
        conn.close()


@app.post("/promo/simulate")
async def simulate_promo_route(
    file: UploadFile = File(...),
    default_commission_pct: str = Form("22"),
    tax_pct: str = Form("6"),
    min_margin_pct: str = Form("10"),
    default_logistics_rub: str = Form("85"),
    report_id: str = Form(""),
) -> RedirectResponse:
    if not file.filename:
        raise HTTPException(status_code=400, detail="Файл акции WB не выбран.")
    conn = _get_db()
    try:
        safe_name = Path(file.filename).name
        target_path = PROMO_UPLOAD_DIR / safe_name
        target_path.write_bytes(await file.read())

        sim = run_promo_simulation(
            conn,
            target_path,
            default_commission_pct=to_float(default_commission_pct) or 22.0,
            tax_pct=to_float(tax_pct) or 6.0,
            min_margin_pct=to_float(min_margin_pct) or 10.0,
            default_logistics_rub=to_float(default_logistics_rub) or 85.0,
        )
        rep_q = f"report_id={report_id}&" if report_id.strip().isdigit() else ""
        msg = (
            f"Акция разобрана: заходить={sim['enter_count']}, "
            f"на грани={sim['caution_count']}, пропустить={sim['skip_count']}"
        )
        return RedirectResponse(url=f"/?{rep_q}sim_id={sim['simulation_id']}&message={msg}", status_code=303)
    finally:
        conn.close()


@app.get("/promo/export/{sim_id}.xlsx")
def export_promo_xlsx_route(sim_id: int, only_enter: int = 0) -> StreamingResponse:
    conn = _get_db()
    try:
        data = export_promo_decision_xlsx(conn, sim_id, only_enter=bool(only_enter))
        suffix = "only_enter" if only_enter else "full"
        return StreamingResponse(
            io.BytesIO(data),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f'attachment; filename="wb_promo_{sim_id}_{suffix}.xlsx"'},
        )
    finally:
        conn.close()


@app.post("/sku-cost")
def save_sku_cost(
    sku: str = Form(...), cost_price: str = Form("0"), packaging_cost: str = Form("0"),
    extra_unit_cost: str = Form("0"), report_id: str = Form(""),
) -> RedirectResponse:
    clean_sku = normalize_sku(sku)
    if not clean_sku:
        raise HTTPException(status_code=400, detail="Артикул (SKU) обязателен.")
    conn = _get_db()
    try:
        conn.execute(
            """
            INSERT INTO sku_costs(sku, cost_price, packaging_cost, extra_unit_cost, updated_at)
            VALUES (?, ?, ?, ?, CURRENT_TIMESTAMP)
            ON CONFLICT(sku) DO UPDATE SET
                cost_price = excluded.cost_price, packaging_cost = excluded.packaging_cost,
                extra_unit_cost = excluded.extra_unit_cost, updated_at = CURRENT_TIMESTAMP
            """,
            (clean_sku, to_float(cost_price), to_float(packaging_cost), to_float(extra_unit_cost)),
        )
        conn.commit()
        target_rep_id = int(report_id) if report_id.strip().isdigit() else None
        if target_rep_id is None:
            last_rep = conn.execute("SELECT id FROM wb_reports WHERE status = 'parsed' ORDER BY id DESC LIMIT 1").fetchone()
            if last_rep:
                target_rep_id = int(last_rep["id"])
        if target_rep_id is not None:
            _recalculate_report_with_costs(conn, target_rep_id)
        q = f"?report_id={target_rep_id}&" if target_rep_id else "?"
        return RedirectResponse(url=f"/{q}message=Себестоимость для {clean_sku} обновлена", status_code=303)
    finally:
        conn.close()


@app.post("/upload-costs")
async def upload_costs_csv(file: UploadFile = File(...), report_id: str = Form("")) -> RedirectResponse:
    if not file.filename:
        raise HTTPException(status_code=400, detail="Файл себестоимости не выбран.")
    raw = await file.read()
    text = raw.decode("utf-8-sig", errors="replace")
    reader = csv.DictReader(io.StringIO(text), delimiter=";")
    if not reader.fieldnames or "sku" not in [f.strip().lower() for f in reader.fieldnames]:
        reader = csv.DictReader(io.StringIO(text), delimiter=",")

    conn = _get_db()
    try:
        updated_cnt = 0
        for row in reader:
            lower_row = {(k or "").strip().lower(): v for k, v in row.items()}
            sku_val = normalize_sku(lower_row.get("sku"))
            if not sku_val:
                continue
            conn.execute(
                """
                INSERT INTO sku_costs(sku, cost_price, packaging_cost, extra_unit_cost, updated_at)
                VALUES (?, ?, ?, ?, CURRENT_TIMESTAMP)
                ON CONFLICT(sku) DO UPDATE SET
                    cost_price = excluded.cost_price, packaging_cost = excluded.packaging_cost,
                    extra_unit_cost = excluded.extra_unit_cost, updated_at = CURRENT_TIMESTAMP
                """,
                (sku_val, to_float(lower_row.get("cost_price", 0)), to_float(lower_row.get("packaging_cost", 0)), to_float(lower_row.get("extra_unit_cost", 0))),
            )
            updated_cnt += 1
        conn.commit()
        target_rep_id = int(report_id) if report_id.strip().isdigit() else None
        if target_rep_id is None:
            last_rep = conn.execute("SELECT id FROM wb_reports WHERE status = 'parsed' ORDER BY id DESC LIMIT 1").fetchone()
            if last_rep:
                target_rep_id = int(last_rep["id"])
        if target_rep_id is not None:
            _recalculate_report_with_costs(conn, target_rep_id)
        q = f"?report_id={target_rep_id}&" if target_rep_id else "?"
        return RedirectResponse(url=f"/{q}message=Загружено SKU себестоимости: {updated_cnt}", status_code=303)
    finally:
        conn.close()


@app.post("/subscription/activate")
def activate_sub_route(subscription_id: int = Form(...), days: int = Form(30)) -> RedirectResponse:
    conn = _get_db()
    try:
        updated = activate_subscription(conn, subscription_id=subscription_id, days=days)
        return RedirectResponse(url=f"/?message=Подписка #{subscription_id} активирована до {updated['active_until']}", status_code=303)
    finally:
        conn.close()


@app.get("/export/{report_id}.csv")
def export_report_csv(report_id: int) -> StreamingResponse:
    conn = _get_db()
    try:
        rep = conn.execute("SELECT id, filename FROM wb_reports WHERE id = ?", (report_id,)).fetchone()
        if not rep:
            raise HTTPException(status_code=404, detail="Отчёт не найден.")
        rows = conn.execute(
            """
            SELECT sku, units_sold, units_returned, payout_total, logistics_total,
                   storage_total, penalties_total, deductions_total, cogs_total,
                   net_profit_total, top_issue_row, top_issue_note
            FROM wb_sku_summaries WHERE report_id = ? ORDER BY net_profit_total ASC, sku ASC
            """,
            (report_id,),
        ).fetchall()
        buf = io.StringIO()
        writer = csv.writer(buf, delimiter=";")
        writer.writerow([
            "sku", "units_sold", "units_returned", "payout_total", "logistics_total",
            "storage_total", "penalties_total", "deductions_total", "cogs_total",
            "net_profit_total", "top_issue_row", "top_issue_note",
        ])
        for r in rows:
            writer.writerow([
                r["sku"], r["units_sold"], r["units_returned"],
                f"{float(r['payout_total'] or 0.0):.2f}", f"{float(r['logistics_total'] or 0.0):.2f}",
                f"{float(r['storage_total'] or 0.0):.2f}", f"{float(r['penalties_total'] or 0.0):.2f}",
                f"{float(r['deductions_total'] or 0.0):.2f}", f"{float(r['cogs_total'] or 0.0):.2f}",
                f"{float(r['net_profit_total'] or 0.0):.2f}", r["top_issue_row"] or "", r["top_issue_note"] or "",
            ])
        return StreamingResponse(
            io.BytesIO(buf.getvalue().encode("utf-8-sig")),
            media_type="text/csv; charset=utf-8",
            headers={"Content-Disposition": f'attachment; filename="wb_reconcile_report_{report_id}.csv"'},
        )
    finally:
        conn.close()
