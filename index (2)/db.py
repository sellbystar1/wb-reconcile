from __future__ import annotations

import sqlite3
from pathlib import Path

DEFAULT_DB_PATH = Path("data/wb_reconcile.db")

SCHEMA_SQL = """
PRAGMA journal_mode = WAL;
PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS wb_reports (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    filename TEXT NOT NULL,
    period_label TEXT,
    column_map_json TEXT,
    status TEXT NOT NULL DEFAULT 'parsed',
    rows_total INTEGER DEFAULT 0,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS sku_costs (
    sku TEXT PRIMARY KEY,
    cost_price REAL NOT NULL DEFAULT 0.0,
    packaging_cost REAL NOT NULL DEFAULT 0.0,
    extra_unit_cost REAL NOT NULL DEFAULT 0.0,
    updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS wb_report_rows (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    report_id INTEGER NOT NULL REFERENCES wb_reports(id) ON DELETE CASCADE,
    source_row INTEGER NOT NULL,
    sku TEXT NOT NULL,
    nm_id TEXT,
    op_category TEXT NOT NULL,
    op_raw_type TEXT,
    qty INTEGER NOT NULL DEFAULT 0,
    payout_amount REAL NOT NULL DEFAULT 0.0,
    logistics_amount REAL NOT NULL DEFAULT 0.0,
    storage_amount REAL NOT NULL DEFAULT 0.0,
    penalty_amount REAL NOT NULL DEFAULT 0.0,
    deduction_amount REAL NOT NULL DEFAULT 0.0,
    unit_cost_used REAL NOT NULL DEFAULT 0.0,
    est_net_profit REAL NOT NULL DEFAULT 0.0,
    FOREIGN KEY (report_id) REFERENCES wb_reports(id) ON DELETE CASCADE
);

CREATE INDEX IF NOT EXISTS idx_wb_rows_report_sku ON wb_report_rows(report_id, sku);
CREATE INDEX IF NOT EXISTS idx_wb_rows_report_cat ON wb_report_rows(report_id, op_category);

CREATE TABLE IF NOT EXISTS wb_sku_summaries (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    report_id INTEGER NOT NULL REFERENCES wb_reports(id) ON DELETE CASCADE,
    sku TEXT NOT NULL,
    units_sold INTEGER DEFAULT 0,
    units_returned INTEGER DEFAULT 0,
    payout_total REAL DEFAULT 0.0,
    logistics_total REAL DEFAULT 0.0,
    storage_total REAL DEFAULT 0.0,
    penalties_total REAL DEFAULT 0.0,
    deductions_total REAL DEFAULT 0.0,
    cogs_total REAL DEFAULT 0.0,
    net_profit_total REAL DEFAULT 0.0,
    top_issue_row INTEGER,
    top_issue_note TEXT,
    UNIQUE(report_id, sku)
);

CREATE TABLE IF NOT EXISTS subscriptions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    seller_email TEXT NOT NULL,
    plan_name TEXT NOT NULL DEFAULT 'weekly_reconcile',
    price_rub REAL NOT NULL DEFAULT 1490.0,
    status TEXT NOT NULL DEFAULT 'trial',
    trial_ends_at DATETIME,
    active_until DATETIME,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS payment_events (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    subscription_id INTEGER NOT NULL REFERENCES subscriptions(id) ON DELETE CASCADE,
    provider TEXT NOT NULL DEFAULT 'manual',
    amount_rub REAL NOT NULL DEFAULT 0.0,
    status TEXT NOT NULL DEFAULT 'paid',
    external_ref TEXT,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS promo_simulations (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    filename TEXT NOT NULL,
    default_commission_pct REAL NOT NULL DEFAULT 22.0,
    tax_pct REAL NOT NULL DEFAULT 6.0,
    min_margin_pct REAL NOT NULL DEFAULT 10.0,
    total_skus INTEGER DEFAULT 0,
    enter_count INTEGER DEFAULT 0,
    caution_count INTEGER DEFAULT 0,
    skip_count INTEGER DEFAULT 0,
    results_json TEXT NOT NULL,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
);
"""


def get_connection(db_path: Path | str = DEFAULT_DB_PATH) -> sqlite3.Connection:
    path_obj = Path(db_path)
    path_obj.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(path_obj))
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode = WAL;")
    conn.execute("PRAGMA foreign_keys = ON;")
    return conn


def init_db(db_path: Path | str = DEFAULT_DB_PATH) -> sqlite3.Connection:
    conn = get_connection(db_path)
    conn.executescript(SCHEMA_SQL)
    conn.commit()
    return conn
