# db.py
import re
from datetime import datetime

import pandas as pd
import streamlit as st
from sqlalchemy import text

conn = st.connection("supabase", type="sql")

MASTER_TABS = {
    "Users": ["username", "password_hash", "role", "name", "mobile",
              "address", "active", "created_at"],
    "Products": ["product_id", "product_name", "sku", "unit", "active", "created_at"],
    "AuditLog": ["timestamp", "username", "action", "entity", "record_id", "details"],
}
BEAT_TABS = {
    "Beats": ["beat_id", "username", "beat_name", "beat_days", "active", "created_at"],
    "Outlets": ["outlet_id", "username", "beat_id", "outlet_name",
                "owner_name", "mobile", "address", "active", "created_at"],
}
SALES_COLS = [
    "sale_id", "sale_date", "username", "cso_name", "beat_id", "beat_name",
    "outlet_id", "outlet_name", "product_id", "product_name", "quantity",
    "created_at", "updated_at", "updated_by", "status", "sale_type", "nil_reason",
    "beat_days",
]

MASTER_TABLE_MAP = {"Users": "users", "Products": "products", "AuditLog": "audit_log"}
BEAT_TABLE_MAP = {"Beats": "beats", "Outlets": "outlets"}


def ensure_tables():
    """Create all tables if they do not exist and add any new columns."""
    ddls = [
        """CREATE TABLE IF NOT EXISTS users (
            id SERIAL PRIMARY KEY,
            username TEXT, password_hash TEXT, role TEXT, name TEXT,
            mobile TEXT, address TEXT, active TEXT, created_at TEXT
        )""",
        """CREATE TABLE IF NOT EXISTS products (
            id SERIAL PRIMARY KEY,
            product_id TEXT, product_name TEXT, sku TEXT, unit TEXT,
            active TEXT, created_at TEXT
        )""",
        """CREATE TABLE IF NOT EXISTS audit_log (
            id SERIAL PRIMARY KEY,
            timestamp TEXT, username TEXT, action TEXT,
            entity TEXT, record_id TEXT, details TEXT
        )""",
        """CREATE TABLE IF NOT EXISTS beats (
            id SERIAL PRIMARY KEY,
            beat_id TEXT, username TEXT, beat_name TEXT, beat_days TEXT,
            active TEXT, created_at TEXT
        )""",
        """CREATE TABLE IF NOT EXISTS outlets (
            id SERIAL PRIMARY KEY,
            outlet_id TEXT, username TEXT, beat_id TEXT, outlet_name TEXT,
            owner_name TEXT, mobile TEXT, address TEXT, active TEXT, created_at TEXT
        )""",
        """CREATE TABLE IF NOT EXISTS sales (
            id SERIAL PRIMARY KEY,
            sale_id TEXT, sale_date TEXT, username TEXT, cso_name TEXT,
            beat_id TEXT, beat_name TEXT, outlet_id TEXT, outlet_name TEXT,
            product_id TEXT, product_name TEXT, quantity TEXT,
            created_at TEXT, updated_at TEXT, updated_by TEXT,
            status TEXT, sale_type TEXT, nil_reason TEXT,
            beat_days TEXT, month TEXT
        )""",
    ]
    alters = [
        "ALTER TABLE sales ADD COLUMN IF NOT EXISTS beat_days TEXT",
    ]
    with conn.session as s:
        for ddl in ddls:
            s.execute(text(ddl))
        for ddl in alters:
            s.execute(text(ddl))
        s.commit()

    # Add unique constraints so duplicates can't happen again.
    # Each in its own transaction so a failure on one (because duplicates
    # still exist) does not abort the other.
    for stmt in [
        "ALTER TABLE beats ADD CONSTRAINT beats_user_beat_unique "
        "UNIQUE (username, beat_id)",
        "ALTER TABLE outlets ADD CONSTRAINT outlets_user_outlet_unique "
        "UNIQUE (username, outlet_id)",
    ]:
        try:
            with conn.session as s:
                s.execute(text(stmt))
                s.commit()
        except Exception:
            # Constraint already exists, or duplicates still present.
            # Safe to ignore — cleanup via Admin › Data Cleanup will fix.
            pass


def dedupe_beat_data():
    """Remove duplicate beat/outlet rows, keeping one row per (username, id)."""
    result = {"beats": 0, "outlets": 0}
    with conn.session as s:
        before = s.execute(text("SELECT COUNT(*) FROM beats")).scalar()
        s.execute(text(
            "DELETE FROM beats WHERE id NOT IN "
            "(SELECT MIN(id) FROM beats GROUP BY username, beat_id)"
        ))
        after = s.execute(text("SELECT COUNT(*) FROM beats")).scalar()
        result["beats"] = max(0, int(before) - int(after))

        before = s.execute(text("SELECT COUNT(*) FROM outlets")).scalar()
        s.execute(text(
            "DELETE FROM outlets WHERE id NOT IN "
            "(SELECT MIN(id) FROM outlets GROUP BY username, outlet_id)"
        ))
        after = s.execute(text("SELECT COUNT(*) FROM outlets")).scalar()
        result["outlets"] = max(0, int(before) - int(after))
        s.commit()
    st.cache_data.clear()
    return result


def empty_sales():
    return pd.DataFrame(columns=SALES_COLS)


@st.cache_data(ttl=300)
def read_master(tab: str) -> pd.DataFrame:
    table = MASTER_TABLE_MAP[tab]
    cols = MASTER_TABS[tab]
    df = conn.query(f"SELECT {', '.join(cols)} FROM {table}")
    for c in cols:
        if c not in df.columns:
            df[c] = ""
    return df[cols]


def write_master(tab: str, df: pd.DataFrame):
    table = MASTER_TABLE_MAP[tab]
    cols = MASTER_TABS[tab]
    work = df.copy()
    for c in cols:
        if c not in work.columns:
            work[c] = ""
    rows = work[cols].fillna("").astype(str).to_dict("records")
    placeholders = ", ".join(f":{c}" for c in cols)
    with conn.session as s:
        s.execute(text(f"DELETE FROM {table}"))
        if rows:
            s.execute(
                text(f"INSERT INTO {table} ({', '.join(cols)}) VALUES ({placeholders})"),
                rows,
            )
        s.commit()
    st.cache_data.clear()


def log_action(username, action, entity, record_id="", details=""):
    sql = text("""INSERT INTO audit_log
                  (timestamp, username, action, entity, record_id, details)
                  VALUES (:ts, :u, :a, :e, :r, :d)""")
    with conn.session as s:
        s.execute(sql, {
            "ts": datetime.now().isoformat(timespec="seconds"),
            "u": str(username), "a": str(action), "e": str(entity),
            "r": str(record_id), "d": str(details),
        })
        s.commit()


@st.cache_data(ttl=300)
def read_beat_tab(username: str, tab: str) -> pd.DataFrame:
    table = BEAT_TABLE_MAP[tab]
    cols = BEAT_TABS[tab]
    df = conn.query(
        f"SELECT {', '.join(cols)} FROM {table} WHERE username = :u",
        params={"u": username},
    )
    for c in cols:
        if c not in df.columns:
            df[c] = ""
    return df[cols]


@st.cache_data(ttl=300)
def read_all_beats() -> pd.DataFrame:
    cols = BEAT_TABS["Beats"]
    df = conn.query(f"SELECT {', '.join(cols)} FROM beats")
    for c in cols:
        if c not in df.columns:
            df[c] = ""
    return df[cols]


@st.cache_data(ttl=300)
def read_all_outlets() -> pd.DataFrame:
    cols = BEAT_TABS["Outlets"]
    df = conn.query(f"SELECT {', '.join(cols)} FROM outlets")
    for c in cols:
        if c not in df.columns:
            df[c] = ""
    return df[cols]


def write_beat_tab(username: str, tab: str, df: pd.DataFrame):
    table = BEAT_TABLE_MAP[tab]
    cols = BEAT_TABS[tab]
    work = df.copy()
    for c in cols:
        if c not in work.columns:
            work[c] = ""
    work["username"] = username
    # Drop in-batch duplicates so we never persist a duplicate row.
    id_col = "beat_id" if tab == "Beats" else "outlet_id"
    work = work.drop_duplicates(subset=["username", id_col], keep="first")
    rows = work[cols].fillna("").astype(str).to_dict("records")
    placeholders = ", ".join(f":{c}" for c in cols)
    with conn.session as s:
        s.execute(text(f"DELETE FROM {table} WHERE username = :u"), {"u": username})
        if rows:
            s.execute(
                text(f"INSERT INTO {table} ({', '.join(cols)}) VALUES ({placeholders})"),
                rows,
            )
        s.commit()
    st.cache_data.clear()


@st.cache_data(ttl=300)
def read_sales(username: str, month: str) -> pd.DataFrame:
    df = conn.query(
        f"SELECT {', '.join(SALES_COLS)} FROM sales "
        f"WHERE username = :u AND month = :m",
        params={"u": username, "m": month},
    )
    for c in SALES_COLS:
        if c not in df.columns:
            df[c] = ""
    return df[SALES_COLS]


def append_sale_rows(username: str, month: str, rows: list[dict]):
    if not rows:
        return
    clean = []
    for r in rows:
        row = {c: str(r.get(c, "")) for c in SALES_COLS}
        row["username"] = username
        row["month"] = month
        clean.append(row)
    cols = SALES_COLS + ["month"]
    placeholders = ", ".join(f":{c}" for c in cols)
    with conn.session as s:
        s.execute(
            text(f"INSERT INTO sales ({', '.join(cols)}) VALUES ({placeholders})"),
            clean,
        )
        s.commit()
    st.cache_data.clear()


def write_sales(username: str, month: str, df: pd.DataFrame):
    work = df.copy()
    for c in SALES_COLS:
        if c not in work.columns:
            work[c] = ""
    work["username"] = username
    work["month"] = month
    insert_cols = SALES_COLS + ["month"]
    rows = work[insert_cols].fillna("").astype(str).to_dict("records")
    placeholders = ", ".join(f":{c}" for c in insert_cols)
    with conn.session as s:
        s.execute(
            text("DELETE FROM sales WHERE username = :u AND month = :m"),
            {"u": username, "m": month},
        )
        if rows:
            s.execute(
                text(f"INSERT INTO sales ({', '.join(insert_cols)}) VALUES ({placeholders})"),
                rows,
            )
        s.commit()
    st.cache_data.clear()


@st.cache_data(ttl=300)
def all_sales(start=None, end=None, username=None) -> pd.DataFrame:
    conditions, params = [], {}
    if username:
        conditions.append("s.username = :u")
        params["u"] = username
    if start is not None:
        start_str = start.isoformat() if hasattr(start, "isoformat") else str(start)
        conditions.append("s.sale_date >= :start")
        params["start"] = start_str
    if end is not None:
        end_str = end.isoformat() if hasattr(end, "isoformat") else str(end)
        conditions.append("s.sale_date <= :end")
        params["end"] = end_str
    where = (" WHERE " + " AND ".join(conditions)) if conditions else ""
    base_cols = [c for c in SALES_COLS if c != "beat_days"]
    select_cols = ", ".join(f"s.{c}" for c in base_cols)
    # Scalar subquery keeps beat_days lookup immune to duplicate beats rows.
    sql = f"""
        SELECT {select_cols},
               COALESCE(
                   NULLIF(s.beat_days, ''),
                   (SELECT b.beat_days FROM beats b
                    WHERE b.username = s.username
                      AND b.beat_id = s.beat_id
                    LIMIT 1),
                   ''
               ) AS beat_days
        FROM sales s
        {where}
    """
    df = conn.query(sql, params=params)
    if df.empty:
        return empty_sales()
    for c in SALES_COLS:
        if c not in df.columns:
            df[c] = ""
    df = df[df["status"].astype(str).str.lower() != "deleted"]
    df["sale_date_dt"] = pd.to_datetime(df["sale_date"], errors="coerce")
    if start is not None:
        start_d = pd.to_datetime(start).date()
        df = df[df["sale_date_dt"].dt.date >= start_d]
    if end is not None:
        end_d = pd.to_datetime(end).date()
        df = df[df["sale_date_dt"].dt.date <= end_d]
    df["sale_type"] = df["sale_type"].astype(str).str.strip().replace("", "Sale")
    return df.drop(columns=["sale_date_dt"], errors="ignore")
