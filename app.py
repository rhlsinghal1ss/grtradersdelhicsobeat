import hashlib
import hmac
import re
import secrets
from datetime import date, datetime
from io import BytesIO

import pandas as pd
import streamlit as st
from openpyxl.utils import get_column_letter

from db import (
    read_master,
    write_master,
    log_action,
    read_beat_tab,
    write_beat_tab,
    read_all_beats,
    read_all_outlets,
    read_sales,
    append_sale_rows,
    write_sales,
    all_sales,
    empty_sales,
    ensure_tables,
)

APP_TITLE = "G.R. Traders | Campa Beat Management"

MASTER_TABS = {
    "Users": [
        "username", "password_hash", "role", "name",
        "mobile", "address", "active", "created_at"
    ],
    "Products": [
        "product_id", "product_name", "sku", "unit",
        "active", "created_at"
    ],
    "AuditLog": [
        "timestamp", "username", "action", "entity",
        "record_id", "details"
    ],
}

BEAT_TABS = {
    "Beats": [
        "beat_id", "username", "beat_name", "beat_days",
        "active", "created_at"
    ],
    "Outlets": [
        "outlet_id", "username", "beat_id", "outlet_name",
        "owner_name", "mobile", "address", "active",
        "created_at"
    ],
}

SALES_COLS = [
    "sale_id", "sale_date", "username", "cso_name",
    "beat_id", "beat_name", "outlet_id", "outlet_name",
    "product_id", "product_name", "quantity",
    "created_at", "updated_at", "updated_by", "status",
    "sale_type", "nil_reason", "beat_days",
]

EXPORT_COLS = SALES_COLS + ["jump_call"]

NIL_REASONS = [
    "Stock not available",
    "Outlet closed",
    "Owner not available",
    "Credit issue",
    "Wholesale supply",
    "Any dispute",
    "Other",
]

DISPLAY_NAMES = {
    "sale_id": "Sale ID",
    "sale_date": "Sale Date",
    "username": "Username",
    "cso_name": "CSO Name",
    "beat_id": "Beat ID",
    "beat_name": "Beat Name",
    "outlet_id": "Outlet ID",
    "outlet_name": "Outlet Name",
    "product_id": "Product ID",
    "product_name": "Product Name",
    "quantity": "Quantity (Cases)",
    "created_at": "Created At",
    "updated_at": "Updated At",
    "updated_by": "Updated By",
    "status": "Status",
    "sale_type": "Call Type",
    "nil_reason": "NIL Reason",
    "beat_days": "Scheduled Days",
    "jump_call": "Jump Call?",
}

st.set_page_config(
    page_title=APP_TITLE,
    page_icon="🥤",
    layout="wide",
)


# ---------------------------------------------------------------------
# Password helpers
# ---------------------------------------------------------------------

def pw_hash(password, salt=None):
    salt = salt or secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac(
        "sha256", password.encode(),
        salt.encode(), 180000
    ).hex()
    return f"{salt}${digest}"


def pw_check(password, stored):
    try:
        salt, digest = stored.split("$", 1)
        return hmac.compare_digest(
            pw_hash(password, salt).split("$", 1)[1],
            digest,
        )
    except Exception:
        return False


# ---------------------------------------------------------------------
# Sequential ID helpers
# ---------------------------------------------------------------------

def _allocate_ids(existing_ids, requested_ids, prefix, width=3):
    """Return final IDs aligned with requested_ids.

    Non-blank requested IDs are kept as-is (upsert semantics). Blank IDs
    receive the next serial number after the highest numeric suffix already
    in use. Duplicate requested IDs inside the same batch are also given
    fresh numbers so the series never contains duplicates.
    """
    existing = {str(x).strip().upper() for x in existing_ids if str(x).strip()}
    used = set(existing)
    requested = [str(x).strip().upper() for x in requested_ids]
    result = []
    needs_number = []
    seen_batch = set()
    for idx, rid in enumerate(requested):
        if rid and rid not in seen_batch:
            result.append(rid)
            seen_batch.add(rid)
            used.add(rid)
        else:
            result.append("")
            needs_number.append(idx)
    nums = []
    for u in used:
        m = re.match(rf"^{re.escape(prefix)}(\d+)$", u)
        if m:
            nums.append(int(m.group(1)))
    n = (max(nums) + 1) if nums else 1
    for idx in needs_number:
        while True:
            candidate = f"{prefix}{n:0{width}d}"
            n += 1
            if candidate not in used:
                break
        result[idx] = candidate
        used.add(candidate)
    return result


def next_id(existing_ids, prefix, width=3):
    return _allocate_ids(existing_ids, [""], prefix, width)[0]


_DAY_ALIASES = {
    "mon": "Monday", "monday": "Monday",
    "tue": "Tuesday", "tues": "Tuesday", "tuesday": "Tuesday",
    "wed": "Wednesday", "weds": "Wednesday", "wednesday": "Wednesday",
    "thu": "Thursday", "thur": "Thursday", "thurs": "Thursday", "thursday": "Thursday",
    "fri": "Friday", "friday": "Friday",
    "sat": "Saturday", "saturday": "Saturday",
    "sun": "Sunday", "sunday": "Sunday",
}


def _normalise_days(text):
    """Return (normalised 'Monday, Wednesday', bad_tokens)."""
    tokens = re.split(r"[,\s;/|]+", str(text).strip())
    out, bad = [], []
    for t in tokens:
        if not t:
            continue
        key = t.strip().lower().rstrip(".")
        if key in _DAY_ALIASES:
            day = _DAY_ALIASES[key]
            if day not in out:
                out.append(day)
        else:
            bad.append(t)
    return ", ".join(out), bad


def _resolve_beat(beats_df, value):
    """Resolve a beat reference (ID or name) against a beats dataframe."""
    v = str(value).strip()
    if not v or beats_df is None or beats_df.empty:
        return ""
    ids = beats_df["beat_id"].astype(str).str.strip().str.upper()
    m = ids == v.upper()
    if m.any():
        return str(beats_df.loc[m, "beat_id"].iloc[0]).strip()
    names = beats_df["beat_name"].astype(str).str.strip().str.lower()
    m = names == v.lower()
    if m.any():
        return str(beats_df.loc[m, "beat_id"].iloc[0]).strip()
    return ""


# ---------------------------------------------------------------------
# Setup and seed
# ---------------------------------------------------------------------

def ensure_setup():
    ensure_tables()
    users = read_master("Users")
    if users.empty:
        users = pd.DataFrame(
            [[
                "admin",
                pw_hash("ChangeMe@123"),
                "Admin",
                "Administrator",
                "",
                "",
                "Yes",
                datetime.now().isoformat(timespec="seconds"),
            ]],
            columns=MASTER_TABS["Users"],
        )
        write_master("Users", users)
    products = read_master("Products")
    if products.empty:
        now = datetime.now().isoformat(timespec="seconds")
        products = pd.DataFrame(
            [
                ["P001", "Campa Cola 200ml", "", "Bottle", "Yes", now],
                ["P002", "Campa Orange 200ml", "", "Bottle", "Yes", now],
            ],
            columns=MASTER_TABS["Products"],
        )
        write_master("Products", products)


# ---------------------------------------------------------------------
# General helpers
# ---------------------------------------------------------------------

def active(df):
    if df.empty:
        return df
    return df[
        df["active"].astype(str).str.lower().isin(["yes", "true", "1"])
    ]


def sidebar_user(user):
    st.sidebar.markdown("### G.R. Traders")
    st.sidebar.caption("Campa Beat Management")
    st.sidebar.write(f"**{user['name']}**")
    st.sidebar.caption(f"{user['role']} · @{user['username']}")
    st.sidebar.divider()
    if st.sidebar.button("Log out", use_container_width=True):
        st.session_state.clear()
        st.rerun()


def _add_jump_flag(df):
    """Add is_jump column: True when sale weekday is not in beat_days."""
    d = df.copy()
    if d.empty:
        d["is_jump"] = pd.Series(dtype=bool)
        return d
    sale_dt = pd.to_datetime(d["sale_date"], errors="coerce")
    weekday = sale_dt.dt.day_name()
    if "beat_days" in d.columns:
        days_text = d["beat_days"].fillna("").astype(str)
    else:
        days_text = pd.Series([""] * len(d), index=d.index)
    flags = []
    for wd, txt in zip(weekday, days_text):
        if pd.isna(wd) or not str(txt).strip():
            flags.append(False)
            continue
        scheduled = {x.strip().lower() for x in str(txt).split(",") if x.strip()}
        flags.append(str(wd).strip().lower() not in scheduled)
    d["is_jump"] = flags
    return d


def metrics_tuple(df):
    if df.empty:
        return 0.0, 0, 0, 0, 0, 0.0
    qty = pd.to_numeric(df["quantity"], errors="coerce").fillna(0)
    sale_type = df["sale_type"].astype(str).str.upper().replace("", "SALE")
    is_sale = sale_type.eq("SALE")
    if "is_jump" in df.columns:
        is_jump = df["is_jump"].astype(bool)
    else:
        is_jump = pd.Series(False, index=df.index)
    total_cases = float(qty[is_sale].sum())
    total_calls = int(df["sale_id"].nunique())
    productive_calls = int(df.loc[is_sale & (qty > 0), "sale_id"].nunique())
    jump_calls = int(df.loc[is_jump, "sale_id"].nunique())
    productive_jump_calls = int(
        df.loc[is_jump & is_sale & (qty > 0), "sale_id"].nunique()
    )
    jump_cases = float(qty[is_jump & is_sale].sum())
    return (
        total_cases,
        total_calls,
        productive_calls,
        jump_calls,
        productive_jump_calls,
        jump_cases,
    )


def metric_row(df):
    (
        total_cases, total_calls, productive_calls,
        jump_calls, productive_jump_calls, jump_cases,
    ) = metrics_tuple(df)
    a, b, c = st.columns(3)
    a.metric("Total Cases Sold", f"{total_cases:,.0f}")
    b.metric("Total Calls (Outlets Visited)", f"{total_calls:,}")
    c.metric("Total Productive Calls (Outlets with Sale)", f"{productive_calls:,}")
    d, e, f = st.columns(3)
    d.metric(
        "Jump Calls",
        f"{jump_calls:,}",
        help="Outlets visited on a day that is not in the beat's scheduled days.",
    )
    e.metric(
        "Productive Jump Calls",
        f"{productive_jump_calls:,}",
        help="Jump calls where at least one case was sold.",
    )
    f.metric("Cases Sold on Jump Calls", f"{jump_cases:,.0f}")


def _existing_entry_for_day(username, outlet_id, day):
    df = read_sales(username, day.strftime("%Y%m"))
    if df.empty:
        return df
    return df[
        (df["outlet_id"] == outlet_id)
        & (df["sale_date"] == day.isoformat())
        & (df["status"].astype(str).str.lower() != "deleted")
    ]


# ---------------------------------------------------------------------
# Login
# ---------------------------------------------------------------------

def login():
    st.title("🥤 G.R. Traders")
    st.subheader("Campa Beat Management System")
    with st.form("login_form"):
        username = st.text_input("Username")
        password = st.text_input("Password", type="password")
        submit = st.form_submit_button("Sign in", use_container_width=True)
    if submit:
        users = active(read_master("Users"))
        match = users[
            users["username"].str.lower() == username.strip().lower()
        ]
        if not match.empty and pw_check(password, match.iloc[0]["password_hash"]):
            row = match.iloc[0].to_dict()
            st.session_state.user = {
                k: row[k]
                for k in ["username", "role", "name", "mobile", "address"]
            }
            st.rerun()
        else:
            st.error("Invalid username or password, or account is inactive.")
    st.caption(
        "Default first-time login: admin / ChangeMe@123. "
        "Change the password immediately."
    )


# ---------------------------------------------------------------------
# CSO profile
# ---------------------------------------------------------------------

def cso_profile(user):
    st.subheader("My Profile")
    users = read_master("Users")
    idx = users.index[users["username"] == user["username"]]
    if len(idx) == 0:
        st.error("Profile not found.")
        return
    r = users.loc[idx[0]]
    with st.form("profile"):
        name = st.text_input("CSO Name", r["name"])
        mobile = st.text_input("Mobile Number", r["mobile"])
        address = st.text_area("Address", r["address"])
        password = st.text_input(
            "Change password (leave blank to keep current)",
            type="password",
        )
        ok = st.form_submit_button("Save profile")
    if ok:
        users.loc[idx[0], ["name", "mobile", "address"]] = [name, mobile, address]
        if password:
            users.loc[idx[0], "password_hash"] = pw_hash(password)
        write_master("Users", users)
        st.session_state.user.update(name=name, mobile=mobile, address=address)
        log_action(user["username"], "UPDATE", "User", user["username"], "Profile updated")
        st.success("Profile updated.")


# ---------------------------------------------------------------------
# Beat plan
# ---------------------------------------------------------------------

def beat_plan(user):
    st.subheader("Beat Plan Management")
    beats = read_beat_tab(user["username"], "Beats")
    outlets = read_beat_tab(user["username"], "Outlets")
    mine = beats[beats["username"] == user["username"]]
    days = [
        "Monday", "Tuesday", "Wednesday",
        "Thursday", "Friday", "Saturday", "Sunday",
    ]

    with st.expander("➕ Add a new beat", expanded=mine.empty):
        with st.form("add_beat"):
            bname = st.text_input("Beat name")
            bdays = st.multiselect("Beat days", days)
            add = st.form_submit_button("Add beat")
        if add:
            if not bname.strip() or not bdays:
                st.error("Enter a beat name and select at least one day.")
            elif (
                (mine["beat_name"].str.lower() == bname.strip().lower())
                & (mine["active"] == "Yes")
            ).any():
                st.error("This beat already exists.")
            else:
                bid = next_id(
                    read_all_beats()["beat_id"].tolist(), "B"
                )
                beats.loc[len(beats)] = [
                    bid,
                    user["username"],
                    bname.strip(),
                    ", ".join(bdays),
                    "Yes",
                    datetime.now().isoformat(timespec="seconds"),
                ]
                write_beat_tab(user["username"], "Beats", beats)
                log_action(user["username"], "CREATE", "Beat", bid, bname)
                st.success(f"Beat created with ID {bid}.")
                st.rerun()

    if not mine.empty:
        for _, beat in mine.iterrows():
            with st.expander(f"{beat['beat_name']} · {beat['beat_days']} · {beat['beat_id']}"):
                with st.form(f"edit_{beat['beat_id']}"):
                    name = st.text_input("Beat name", beat["beat_name"])
                    selected = [d for d in days if d in beat["beat_days"]]
                    newdays = st.multiselect("Beat days", days, default=selected)
                    c1, c2 = st.columns(2)
                    update = c1.form_submit_button("Update beat")
                    delete = c2.form_submit_button("Delete beat")
                if update:
                    if not name.strip() or not newdays:
                        st.error("Beat name and days are required.")
                    else:
                        beats.loc[
                            beats["beat_id"] == beat["beat_id"],
                            ["beat_name", "beat_days"],
                        ] = [name.strip(), ", ".join(newdays)]
                        write_beat_tab(user["username"], "Beats", beats)
                        log_action(
                            user["username"], "UPDATE", "Beat",
                            beat["beat_id"], name,
                        )
                        st.rerun()
                if delete:
                    beats.loc[beats["beat_id"] == beat["beat_id"], "active"] = "No"
                    outlets.loc[outlets["beat_id"] == beat["beat_id"], "active"] = "No"
                    write_beat_tab(user["username"], "Beats", beats)
                    write_beat_tab(user["username"], "Outlets", outlets)
                    log_action(
                        user["username"], "DELETE", "Beat",
                        beat["beat_id"], "Beat and its outlets deactivated",
                    )
                    st.rerun()

    st.divider()
    st.markdown("#### Outlet management")
    active_beats = active(mine)
    if active_beats.empty:
        st.info("Create a beat before adding outlets.")
        return

    with st.expander("➕ Add outlet"):
        with st.form("add_outlet"):
            beatid = st.selectbox(
                "Beat",
                active_beats["beat_id"],
                format_func=lambda x: active_beats.loc[
                    active_beats["beat_id"] == x, "beat_name"
                ].iloc[0],
            )
            oname = st.text_input("Outlet name")
            owner = st.text_input("Owner's name")
            mobile = st.text_input("Mobile number")
            address = st.text_input("Address (optional)")
            add = st.form_submit_button("Add outlet")
        if add:
            if not oname.strip():
                st.error("Outlet name is required.")
            else:
                oid = next_id(
                    read_all_outlets()["outlet_id"].tolist(), "O"
                )
                outlets.loc[len(outlets)] = [
                    oid,
                    user["username"],
                    beatid,
                    oname.strip(),
                    owner,
                    mobile,
                    address,
                    "Yes",
                    datetime.now().isoformat(timespec="seconds"),
                ]
                write_beat_tab(user["username"], "Outlets", outlets)
                log_action(user["username"], "CREATE", "Outlet", oid, oname)
                st.success(f"Outlet added with ID {oid}.")
                st.rerun()

    mineout = outlets[outlets["username"] == user["username"]]
    if not mineout.empty:
        st.markdown("#### Edit or deactivate outlets")
        options = mineout["outlet_id"].tolist()
        oid = st.selectbox(
            "Select outlet",
            options,
            format_func=lambda x: mineout.loc[
                mineout["outlet_id"] == x, "outlet_name"
            ].iloc[0],
            key="outlet_edit_select",
        )
        o = mineout[mineout["outlet_id"] == oid].iloc[0]
        with st.form("edit_outlet"):
            bchoices = active_beats["beat_id"].tolist()
            bidx = bchoices.index(o["beat_id"]) if o["beat_id"] in bchoices else 0
            newbeat = st.selectbox(
                "Beat",
                bchoices,
                index=bidx,
                format_func=lambda x: active_beats.loc[
                    active_beats["beat_id"] == x, "beat_name"
                ].iloc[0],
            )
            on = st.text_input("Outlet name", o["outlet_name"])
            ow = st.text_input("Owner name", o["owner_name"])
            mo = st.text_input("Mobile", o["mobile"])
            ad = st.text_input("Address", o["address"])
            status = st.selectbox(
                "Status",
                ["Yes", "No"],
                index=(0 if o["active"] == "Yes" else 1),
                help=(
                    "Set to 'No' to mark this outlet as inactive. "
                    "Inactive outlets will not appear in Daily Sale."
                ),
            )
            save = st.form_submit_button("Save outlet")
        if save:
            outlets.loc[
                outlets["outlet_id"] == oid,
                ["beat_id", "outlet_name", "owner_name", "mobile", "address", "active"],
            ] = [newbeat, on, ow, mo, ad, status]
            write_beat_tab(user["username"], "Outlets", outlets)
            log_action(user["username"], "UPDATE", "Outlet", oid, on)
            st.success("Outlet saved.")
            st.rerun()


# ---------------------------------------------------------------------
# Daily sale
# ---------------------------------------------------------------------

def daily_sale(user):
    st.subheader("Daily Beat-wise Sale")
    today = date.today()
    weekday = today.strftime("%A")

    beats = active(read_beat_tab(user["username"], "Beats"))
    outlets = active(read_beat_tab(user["username"], "Outlets"))
    products = active(read_master("Products"))

    if beats.empty:
        st.warning("No active beats found. Add your beat plan first.")
        return

    default = beats[
        beats["beat_days"].str.contains(weekday, case=False, na=False)
    ]
    options = beats["beat_id"].tolist()
    chosen = st.selectbox(
        "Select beat",
        options,
        index=(
            options.index(default.iloc[0]["beat_id"])
            if not default.empty else 0
        ),
        format_func=lambda x: beats.loc[beats["beat_id"] == x, "beat_name"].iloc[0],
    )
    boutlets = outlets[outlets["beat_id"] == chosen]
    if boutlets.empty:
        st.info("No active outlets in this beat.")
        return

    oid = st.selectbox(
        "Select outlet",
        boutlets["outlet_id"],
        format_func=lambda x: boutlets.loc[
            boutlets["outlet_id"] == x, "outlet_name"
        ].iloc[0],
    )
    outlet = boutlets[boutlets["outlet_id"] == oid].iloc[0]
    beat = beats[beats["beat_id"] == chosen].iloc[0]

    scheduled_days = str(beat.get("beat_days", "") or "")
    is_jump_today = weekday.lower() not in {
        d.strip().lower() for d in scheduled_days.split(",") if d.strip()
    }
    st.caption(
        f"Owner: {outlet['owner_name'] or '—'} · "
        f"Mobile: {outlet['mobile'] or '—'}"
    )
    if is_jump_today:
        st.warning(
            f"⚠️ Jump call: this beat is scheduled on {scheduled_days or '—'}, "
            f"not {weekday}."
        )

    draft = st.session_state.get("sale_draft")
    if draft and (
        draft.get("date") != today.isoformat()
        or draft.get("outlet", {}).get("outlet_id") != oid
    ):
        st.session_state.pop("sale_draft", None)
        draft = None

    mode = st.radio(
        "What happened at this outlet?",
        ["Sale", "No Sale (NIL)"],
        horizontal=True,
        key=f"mode_{oid}_{today.isoformat()}",
    )

    # ---- NIL sale path ------------------------------------------------
    if mode == "No Sale (NIL)":
        st.markdown("#### NIL sale")
        with st.form(f"nil_{oid}_{today.isoformat()}"):
            reason = st.selectbox("Reason for no sale", NIL_REASONS)
            other = st.text_input("Details (required if 'Other')")
            submit_nil = st.form_submit_button(
                "Save NIL entry", use_container_width=True
            )
        if submit_nil:
            final_reason = reason
            if reason == "Other":
                if not other.strip():
                    st.error("Please enter details for 'Other'.")
                    return
                final_reason = f"Other - {other.strip()}"
            if not _existing_entry_for_day(user["username"], oid, today).empty:
                st.warning(
                    "An entry already exists for this outlet today. "
                    "Use Sale History to correct it."
                )
                return
            sid = "S" + secrets.token_hex(6).upper()
            now = datetime.now().isoformat(timespec="seconds")
            row = {
                "sale_id": sid,
                "sale_date": today.isoformat(),
                "username": user["username"],
                "cso_name": user["name"],
                "beat_id": beat["beat_id"],
                "beat_name": beat["beat_name"],
                "outlet_id": outlet["outlet_id"],
                "outlet_name": outlet["outlet_name"],
                "product_id": "",
                "product_name": "",
                "quantity": "0",
                "created_at": now,
                "updated_at": now,
                "updated_by": user["username"],
                "status": "Active",
                "sale_type": "NIL",
                "nil_reason": final_reason,
                "beat_days": scheduled_days,
            }
            append_sale_rows(user["username"], today.strftime("%Y%m"), [row])
            log_action(
                user["username"], "CREATE_NIL", "Sale", sid,
                f"{outlet['outlet_name']} · {final_reason}",
            )
            st.session_state.pop("sale_draft", None)
            st.success("NIL sale saved successfully.")
            st.rerun()
        return

    # ---- Normal sale path ----------------------------------------------
    if products.empty:
        st.warning("No active products. Ask Admin to add products.")
        return
    st.markdown("#### Enter quantity sold")
    with st.form(f"sale_{oid}_{today.isoformat()}"):
        quantities = {}
        cols = st.columns(2)
        for i, (_, p) in enumerate(products.iterrows()):
            with cols[i % 2]:
                quantities[p["product_id"]] = st.number_input(
                    f"{p['product_name']} ({p['unit']})",
                    min_value=0,
                    step=1,
                    value=0,
                    key=f"qty_{oid}_{p['product_id']}_{today.isoformat()}",
                )
        submit = st.form_submit_button(
            "Review and save sale", use_container_width=True
        )
    if submit:
        entered = [(pid, int(q)) for pid, q in quantities.items() if q > 0]
        if not entered:
            st.warning(
                "Enter a quantity for at least one product. "
                "If nothing was sold, choose 'No Sale (NIL)'."
            )
        elif not _existing_entry_for_day(user["username"], oid, today).empty:
            st.warning(
                "An entry already exists for this outlet today. "
                "Use Sale History to correct it."
            )
        else:
            st.session_state.sale_draft = {
                "outlet": outlet.to_dict(),
                "beat": beat.to_dict(),
                "beat_days": scheduled_days,
                "date": today.isoformat(),
                "items": entered,
            }
            st.rerun()

    draft = st.session_state.get("sale_draft")
    if (
        draft
        and draft["outlet"]["outlet_id"] == oid
        and draft["date"] == today.isoformat()
    ):
        with st.container(border=True):
            st.warning("Please confirm this sale before it is saved.")
            st.write(
                f"**Outlet:** {draft['outlet']['outlet_name']} · "
                f"**Beat:** {draft['beat']['beat_name']} · "
                f"**Date:** {draft['date']}"
            )
            pmap = products.set_index("product_id")["product_name"].to_dict()
            preview = pd.DataFrame(
                [
                    {
                        "Product Name": pmap.get(pid, pid),
                        "Quantity (Cases)": q,
                    }
                    for pid, q in draft["items"]
                ]
            )
            st.dataframe(preview, hide_index=True, use_container_width=True)
            c1, c2 = st.columns(2)
            if c1.button(
                "Confirm and save", type="primary", use_container_width=True
            ):
                if not _existing_entry_for_day(user["username"], oid, today).empty:
                    st.error(
                        "This outlet already has an entry for today. "
                        "The sale was not saved."
                    )
                    st.session_state.pop("sale_draft", None)
                    st.rerun()
                month = draft["date"][:7].replace("-", "")
                sid = "S" + secrets.token_hex(6).upper()
                now = datetime.now().isoformat(timespec="seconds")
                rows = []
                for pid, q in draft["items"]:
                    prod = products[products["product_id"] == pid].iloc[0]
                    rows.append(
                        {
                            "sale_id": sid,
                            "sale_date": draft["date"],
                            "username": user["username"],
                            "cso_name": user["name"],
                            "beat_id": draft["beat"]["beat_id"],
                            "beat_name": draft["beat"]["beat_name"],
                            "outlet_id": draft["outlet"]["outlet_id"],
                            "outlet_name": draft["outlet"]["outlet_name"],
                            "product_id": pid,
                            "product_name": prod["product_name"],
                            "quantity": str(q),
                            "created_at": now,
                            "updated_at": now,
                            "updated_by": user["username"],
                            "status": "Active",
                            "sale_type": "Sale",
                            "nil_reason": "",
                            "beat_days": draft.get("beat_days", ""),
                        }
                    )
                append_sale_rows(user["username"], month, rows)
                log_action(
                    user["username"], "CREATE", "Sale", sid,
                    draft["outlet"]["outlet_name"],
                )
                st.session_state.pop("sale_draft", None)
                st.success("Sale saved successfully.")
                st.rerun()
            if c2.button("Cancel", use_container_width=True):
                st.session_state.pop("sale_draft", None)
                st.rerun()


# ---------------------------------------------------------------------
# Sale history and corrections
# ---------------------------------------------------------------------

def sale_history(user):
    st.subheader("Sale History & Corrections")
    start = st.date_input(
        "From date",
        value=date.today().replace(day=1),
        key="hist_start",
    )
    end = st.date_input("To date", value=date.today(), key="hist_end")
    df = all_sales(start, end, username=user["username"])
    if df.empty:
        st.info("No sales found for this period.")
        return
    df = _add_jump_flag(df)
    df["jump_call"] = df["is_jump"].map({True: "Yes", False: "No"})

    show_cols = [
        "sale_date", "sale_type", "beat_name", "outlet_name",
        "product_name", "quantity", "nil_reason", "jump_call", "sale_id",
    ]
    show = df.rename(columns=DISPLAY_NAMES)[
        [DISPLAY_NAMES[c] for c in show_cols]
    ]
    st.dataframe(show, hide_index=True, use_container_width=True)

    ids = df["sale_id"].drop_duplicates().tolist()
    sid = st.selectbox("Select sale entry to correct", ids)
    group = df[df["sale_id"] == sid]
    row = group.iloc[0]
    st.caption(
        f"{row['outlet_name']} · {row['sale_date']} · "
        f"{row['beat_name']} · {row['sale_type']} · "
        f"Jump call: {'Yes' if row.get('is_jump') else 'No'}"
    )

    # ---- NIL correction ------------------------------------------------
    if str(row["sale_type"]).upper() == "NIL":
        st.info(f"NIL sale · Reason: {row['nil_reason'] or '—'}")
        old_reason = (
            "" if pd.isna(row["nil_reason"]) else str(row["nil_reason"]).strip()
        )
        if old_reason in NIL_REASONS:
            default_idx = NIL_REASONS.index(old_reason)
            default_details = ""
        elif old_reason.startswith("Other - "):
            default_idx = NIL_REASONS.index("Other")
            default_details = old_reason[8:]
        else:
            default_idx = 0
            default_details = old_reason
        with st.form(f"correct_nil_{sid}"):
            newdate = st.date_input(
                "Sale date",
                value=pd.to_datetime(row["sale_date"]).date(),
            )
            reason = st.selectbox("Reason", NIL_REASONS, index=default_idx)
            other = st.text_input(
                "Details (required if 'Other')", value=default_details
            )
            save = st.form_submit_button("Save NIL correction")
        if save:
            if reason == "Other" and not other.strip():
                st.error("Please enter details for 'Other'.")
                return
            final_reason = (
                reason if reason != "Other" else f"Other - {other.strip()}"
            )
            original_month = str(row["sale_date"])[:7].replace("-", "")
            olddf = read_sales(user["username"], original_month)
            olddf = olddf[olddf["sale_id"] != sid]
            write_sales(user["username"], original_month, olddf)
            now = datetime.now().isoformat(timespec="seconds")
            new_sid = "S" + secrets.token_hex(6).upper()
            new_row = {
                "sale_id": new_sid,
                "sale_date": newdate.isoformat(),
                "username": user["username"],
                "cso_name": user["name"],
                "beat_id": row["beat_id"],
                "beat_name": row["beat_name"],
                "outlet_id": row["outlet_id"],
                "outlet_name": row["outlet_name"],
                "product_id": "",
                "product_name": "",
                "quantity": "0",
                "created_at": row["created_at"],
                "updated_at": now,
                "updated_by": user["username"],
                "status": "Active",
                "sale_type": "NIL",
                "nil_reason": final_reason,
                "beat_days": str(row.get("beat_days", "") or ""),
            }
            append_sale_rows(
                user["username"], newdate.strftime("%Y%m"), [new_row]
            )
            log_action(
                user["username"], "CORRECT_NIL", "Sale", sid, final_reason
            )
            st.success("NIL correction saved.")
            st.rerun()
        return

    # ---- Normal sale correction ----------------------------------------
    products = active(read_master("Products"))
    with st.form(f"correct_sale_{sid}"):
        newdate = st.date_input(
            "Sale date",
            value=pd.to_datetime(row["sale_date"]).date(),
        )
        vals = {}
        for _, p in products.iterrows():
            old = group[group["product_id"] == p["product_id"]]
            old_qty = int(
                pd.to_numeric(old["quantity"], errors="coerce").fillna(0).sum()
            )
            vals[p["product_id"]] = st.number_input(
                p["product_name"],
                min_value=0,
                step=1,
                value=old_qty,
                key=f"corr_{sid}_{p['product_id']}",
            )
        reason = st.text_input(
            "Reason for correction", placeholder="Required"
        )
        save = st.form_submit_button("Save correction")
    if save:
        if not reason.strip():
            st.error("Please enter a correction reason.")
            return
        original_month = str(row["sale_date"])[:7].replace("-", "")
        olddf = read_sales(user["username"], original_month)
        olddf = olddf[olddf["sale_id"] != sid]
        write_sales(user["username"], original_month, olddf)
        prodmap = products.set_index("product_id")["product_name"].to_dict()
        now = datetime.now().isoformat(timespec="seconds")
        new_sid = "S" + secrets.token_hex(6).upper()
        rows = []
        for pid, q in vals.items():
            if q > 0:
                rows.append(
                    {
                        "sale_id": new_sid,
                        "sale_date": newdate.isoformat(),
                        "username": user["username"],
                        "cso_name": user["name"],
                        "beat_id": row["beat_id"],
                        "beat_name": row["beat_name"],
                        "outlet_id": row["outlet_id"],
                        "outlet_name": row["outlet_name"],
                        "product_id": pid,
                        "product_name": prodmap.get(pid, pid),
                        "quantity": str(q),
                        "created_at": row["created_at"],
                        "updated_at": now,
                        "updated_by": user["username"],
                        "status": "Active",
                        "sale_type": "Sale",
                        "nil_reason": "",
                        "beat_days": str(row.get("beat_days", "") or ""),
                    }
                )
        if rows:
            append_sale_rows(
                user["username"], newdate.strftime("%Y%m"), rows
            )
        log_action(user["username"], "CORRECT", "Sale", sid, reason)
        st.success(
            "Correction saved. Previous values remain in AuditLog."
        )
        st.rerun()


# ---------------------------------------------------------------------
# Reports
# ---------------------------------------------------------------------

def _prepare_report_frames(df):
    d = df.copy()
    if "is_jump" not in d.columns:
        d = _add_jump_flag(d)
    d["_jump"] = d["is_jump"].astype(bool)
    d["quantity_num"] = pd.to_numeric(
        d["quantity"], errors="coerce"
    ).fillna(0)
    d["sale_type_upper"] = (
        d["sale_type"].astype(str).str.upper().replace("", "SALE")
    )
    sale = d[d["sale_type_upper"] == "SALE"]

    if sale.empty:
        product_df = pd.DataFrame(columns=["Product Name", "Cases Sold"])
    else:
        product_df = (
            sale.groupby("product_name", as_index=False)
            .agg(cases=("quantity_num", "sum"))
            .rename(
                columns={
                    "product_name": "Product Name",
                    "cases": "Cases Sold",
                }
            )
            .sort_values("Cases Sold", ascending=False)
        )

    beat_all = (
        d.groupby("beat_name", as_index=False)["sale_id"].nunique()
        .rename(columns={"beat_name": "Beat Name", "sale_id": "Total Calls"})
    )
    if sale.empty:
        beat_prod = pd.DataFrame(
            columns=["Beat Name", "Productive Calls", "Cases Sold"]
        )
    else:
        beat_prod = (
            sale[sale["quantity_num"] > 0]
            .groupby("beat_name", as_index=False)
            .agg(
                productive=("sale_id", "nunique"),
                cases=("quantity_num", "sum"),
            )
            .rename(
                columns={
                    "beat_name": "Beat Name",
                    "productive": "Productive Calls",
                    "cases": "Cases Sold",
                }
            )
        )
    beat_df = beat_all.merge(beat_prod, on="Beat Name", how="left")

    jump_beat = (
        d[d["_jump"]]
        .groupby("beat_name", as_index=False)["sale_id"].nunique()
        .rename(columns={"sale_id": "Jump Calls"})
        .rename(columns={"beat_name": "Beat Name"})
    )
    beat_df = beat_df.merge(jump_beat, on="Beat Name", how="left")

    sale_jump = sale[sale["_jump"] & (sale["quantity_num"] > 0)]
    if sale_jump.empty:
        jump_cases_beat = pd.DataFrame(
            columns=["Beat Name", "Jump Cases Sold"]
        )
    else:
        jump_cases_beat = (
            sale_jump.groupby("beat_name", as_index=False)["quantity_num"].sum()
            .rename(
                columns={
                    "beat_name": "Beat Name",
                    "quantity_num": "Jump Cases Sold",
                }
            )
        )
    beat_df = beat_df.merge(jump_cases_beat, on="Beat Name", how="left")

    for c in [
        "Productive Calls", "Cases Sold", "Jump Calls", "Jump Cases Sold"
    ]:
        if c not in beat_df.columns:
            beat_df[c] = 0
        beat_df[c] = beat_df[c].fillna(0)
    beat_df = beat_df[
        [
            "Beat Name",
            "Total Calls",
            "Productive Calls",
            "Cases Sold",
            "Jump Calls",
            "Jump Cases Sold",
        ]
    ].sort_values("Cases Sold", ascending=False)

    keys = ["cso_name", "beat_name", "outlet_name"]
    out_all = (
        d.groupby(keys, as_index=False)["sale_id"].nunique()
        .rename(columns={"sale_id": "Total Calls"})
    )
    if sale.empty:
        out_prod = pd.DataFrame(
            columns=keys + ["Productive Calls", "Cases Sold"]
        )
    else:
        out_prod = (
            sale[sale["quantity_num"] > 0]
            .groupby(keys, as_index=False)
            .agg(
                productive=("sale_id", "nunique"),
                cases=("quantity_num", "sum"),
            )
            .rename(
                columns={
                    "productive": "Productive Calls",
                    "cases": "Cases Sold",
                }
            )
        )
    out_df = out_all.merge(out_prod, on=keys, how="left")
    nil = (
        d[d["sale_type_upper"] == "NIL"]
        .groupby(keys, as_index=False)["sale_id"].nunique()
        .rename(columns={"sale_id": "NIL Calls"})
    )
    out_df = out_df.merge(nil, on=keys, how="left")
    jump_out = (
        d[d["_jump"]]
        .groupby(keys, as_index=False)["sale_id"].nunique()
        .rename(columns={"sale_id": "Jump Calls"})
    )
    out_df = out_df.merge(jump_out, on=keys, how="left")
    for c in [
        "Productive Calls", "Cases Sold", "NIL Calls", "Jump Calls"
    ]:
        if c not in out_df.columns:
            out_df[c] = 0
        out_df[c] = out_df[c].fillna(0)
    out_df = out_df.rename(
        columns={
            "cso_name": "CSO Name",
            "beat_name": "Beat Name",
            "outlet_name": "Outlet Name",
        }
    )
    out_df = out_df[
        [
            "CSO Name",
            "Beat Name",
            "Outlet Name",
            "Total Calls",
            "Productive Calls",
            "NIL Calls",
            "Jump Calls",
            "Cases Sold",
        ]
    ].sort_values("Cases Sold", ascending=False)
    return product_df, beat_df, out_df


def _excel_report_bytes(
    df, product_df, beat_df, outlet_df, start, end, filters_text
):
    (
        total_cases, total_calls, productive_calls,
        jump_calls, productive_jump_calls, jump_cases,
    ) = metrics_tuple(df)
    summary = pd.DataFrame(
        {
            "Metric": [
                "Total Cases Sold",
                "Total Calls (Outlets Visited)",
                "Total Productive Calls (Outlets with Sale)",
                "Jump Calls",
                "Productive Jump Calls",
                "Cases Sold on Jump Calls",
                "From Date",
                "To Date",
                "Filters",
                "Generated At",
            ],
            "Value": [
                total_cases,
                total_calls,
                productive_calls,
                jump_calls,
                productive_jump_calls,
                jump_cases,
                start.isoformat(),
                end.isoformat(),
                filters_text,
                datetime.now().isoformat(timespec="seconds"),
            ],
        }
    )
    raw_df = df.copy()
    if "jump_call" not in raw_df.columns:
        raw_df["jump_call"] = (
            raw_df["is_jump"].map({True: "Yes", False: "No"})
            if "is_jump" in raw_df.columns else ""
        )
    raw = (
        raw_df.rename(columns=DISPLAY_NAMES)
        .reindex(columns=[DISPLAY_NAMES[c] for c in EXPORT_COLS])
    )
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        product_df.to_excel(writer, sheet_name="Product Wise", index=False)
        beat_df.to_excel(writer, sheet_name="Beat Wise", index=False)
        outlet_df.to_excel(writer, sheet_name="Outlet Wise", index=False)
        raw.to_excel(writer, sheet_name="Raw Filtered Data", index=False)
        sheets = {
            "Summary": summary,
            "Product Wise": product_df,
            "Beat Wise": beat_df,
            "Outlet Wise": outlet_df,
            "Raw Filtered Data": raw,
        }
        for sheet_name, frame in sheets.items():
            ws = writer.sheets[sheet_name]
            for idx, col in enumerate(frame.columns, 1):
                width = min(max(14, len(str(col)) + 2), 40)
                ws.column_dimensions[get_column_letter(idx)].width = width
    return buf.getvalue()


def reports(user, admin=False):
    st.subheader("Sales Reports")
    c1, c2 = st.columns(2)
    start = c1.date_input(
        "From", value=date.today().replace(day=1), key="rstart"
    )
    end = c2.date_input("To", value=date.today(), key="rend")
    df = all_sales(
        start, end,
        username=(None if admin else user["username"]),
    )
    df = _add_jump_flag(df)

    cso = "All"
    if admin:
        cso_opts = ["All"] + sorted(
            df["cso_name"].dropna().astype(str).unique().tolist()
        )
        cso = st.selectbox("CSO", cso_opts)
        if cso != "All":
            df = df[df["cso_name"] == cso]
    beat_opts = ["All"] + sorted(
        df["beat_name"].dropna().astype(str).unique().tolist()
    )
    beat = st.selectbox("Beat", beat_opts)
    if beat != "All":
        df = df[df["beat_name"] == beat]
    product_opts = ["All"] + sorted(
        df["product_name"].dropna().astype(str).unique().tolist()
    )
    product = st.selectbox("Product", product_opts)
    if product != "All":
        df = df[df["product_name"] == product]
    call_type = st.selectbox("Call Type", ["All", "Sale", "NIL"])
    if call_type != "All":
        df = df[
            df["sale_type"].astype(str).str.upper() == call_type.upper()
        ]
    jump_filter = st.selectbox(
        "Jump Call",
        ["All", "Jump Calls only", "On-schedule only"],
        help=(
            "A jump call is an outlet visited on a day that is not in the "
            "beat's scheduled days."
        ),
    )
    if jump_filter == "Jump Calls only":
        df = df[df["is_jump"]]
    elif jump_filter == "On-schedule only":
        df = df[~df["is_jump"]]

    if df.empty:
        st.info("No sales match the selected filters.")
        return
    df = df.copy()
    metric_row(df)
    product_df, beat_df, outlet_df = _prepare_report_frames(df)
    a, b = st.columns(2)
    with a:
        st.markdown("#### Product-wise Cases Sold")
        st.dataframe(product_df, hide_index=True, use_container_width=True)
    with b:
        st.markdown("#### Beat-wise Calls, Cases and Jump Calls")
        st.dataframe(beat_df, hide_index=True, use_container_width=True)
    st.markdown("#### Outlet-wise Sale")
    st.dataframe(outlet_df, hide_index=True, use_container_width=True)

    filters = [
        f"From={start.isoformat()}",
        f"To={end.isoformat()}",
    ]
    if admin and cso != "All":
        filters.append(f"CSO={cso}")
    if beat != "All":
        filters.append(f"Beat={beat}")
    if product != "All":
        filters.append(f"Product={product}")
    if call_type != "All":
        filters.append(f"CallType={call_type}")
    if jump_filter != "All":
        filters.append(f"JumpCall={jump_filter}")
    filters_text = " | ".join(filters)

    raw_df = df.copy()
    raw_df["jump_call"] = raw_df["is_jump"].map({True: "Yes", False: "No"})
    raw = (
        raw_df.rename(columns=DISPLAY_NAMES)
        .reindex(columns=[DISPLAY_NAMES[c] for c in EXPORT_COLS])
    )
    base_name = (
        f"campa_sales_report_{start.strftime('%Y%m%d')}_"
        f"{end.strftime('%Y%m%d')}"
    )
    csv_bytes = raw.to_csv(index=False).encode("utf-8-sig")
    if admin:
        excel_bytes = _excel_report_bytes(
            df, product_df, beat_df, outlet_df, start, end, filters_text
        )
        d1, d2 = st.columns(2)
        d1.download_button(
            "Download filtered report (Excel)",
            data=excel_bytes,
            file_name=f"{base_name}.xlsx",
            mime=(
                "application/vnd.openxmlformats-officedocument"
                ".spreadsheetml.sheet"
            ),
            use_container_width=True,
            key="download_excel_report",
        )
        d2.download_button(
            "Download filtered raw data (CSV)",
            data=csv_bytes,
            file_name=f"{base_name}.csv",
            mime="text/csv",
            use_container_width=True,
            key="download_csv_report",
        )
    else:
        st.download_button(
            "Download filtered report (CSV)",
            data=csv_bytes,
            file_name=f"{base_name}.csv",
            mime="text/csv",
            use_container_width=True,
            key="download_cso_csv",
        )


# ---------------------------------------------------------------------
# Admin - accounts
# ---------------------------------------------------------------------

def admin_accounts():
    st.subheader("Account Management")
    users = read_master("Users")
    with st.expander("➕ Create account", expanded=False):
        with st.form("create_user"):
            username = st.text_input("Username")
            name = st.text_input("Full name")
            role = st.selectbox(
                "Account type", ["CSO", "ASE/ASM", "Admin"]
            )
            mobile = st.text_input("Mobile number")
            address = st.text_area("Address")
            password = st.text_input("Temporary password", type="password")
            create = st.form_submit_button("Create account")
        if create:
            if not all([username.strip(), name.strip(), password]):
                st.error("Username, name and password are required.")
            elif (
                users["username"].str.lower() == username.strip().lower()
            ).any():
                st.error("Username already exists.")
            else:
                users.loc[len(users)] = [
                    username.strip(),
                    pw_hash(password),
                    role,
                    name.strip(),
                    mobile,
                    address,
                    "Yes",
                    datetime.now().isoformat(timespec="seconds"),
                ]
                write_master("Users", users)
                log_action("admin", "CREATE", "User", username, role)
                st.success("Account created.")
                st.rerun()
    st.markdown("#### Existing accounts")
    if users.empty:
        st.info("No accounts.")
        return
    for _, u in users.iterrows():
        with st.expander(
            f"{u['name']} · {u['role']} · @{u['username']} · {u['active']}"
        ):
            with st.form(f"user_{u['username']}"):
                nm = st.text_input("Name", u["name"])
                mob = st.text_input("Mobile", u["mobile"])
                addr = st.text_area("Address", u["address"])
                role_opts = ["CSO", "ASE/ASM", "Admin"]
                role_idx = (
                    role_opts.index(u["role"])
                    if u["role"] in role_opts else 0
                )
                rl = st.selectbox("Role", role_opts, index=role_idx)
                activeval = st.selectbox(
                    "Status", ["Yes", "No"],
                    index=(0 if u["active"] == "Yes" else 1),
                )
                newpw = st.text_input(
                    "Reset password (optional)", type="password"
                )
                x, y = st.columns(2)
                upd = x.form_submit_button("Update")
                delete = y.form_submit_button("Deactivate account")
            if upd:
                users.loc[
                    users["username"] == u["username"],
                    ["name", "mobile", "address", "role", "active"],
                ] = [nm, mob, addr, rl, activeval]
                if newpw:
                    users.loc[
                        users["username"] == u["username"],
                        "password_hash",
                    ] = pw_hash(newpw)
                write_master("Users", users)
                log_action(
                    "admin", "UPDATE", "User", u["username"], "Account updated"
                )
                st.rerun()
            if delete:
                if u["username"] == "admin":
                    st.error(
                        "The default admin account cannot be deactivated."
                    )
                else:
                    users.loc[
                        users["username"] == u["username"], "active"
                    ] = "No"
                    write_master("Users", users)
                    log_action(
                        "admin", "DEACTIVATE", "User", u["username"],
                        "Account deactivated",
                    )
                    st.rerun()


# ---------------------------------------------------------------------
# Admin - products
# ---------------------------------------------------------------------

def admin_products():
    st.subheader("Product Master")
    products = read_master("Products")
    with st.expander("➕ Add product"):
        with st.form("new_product"):
            name = st.text_input("Product name")
            sku = st.text_input("SKU / code")
            unit = st.text_input("Unit", value="Case")
            add = st.form_submit_button("Add product")
        if add:
            if not name.strip():
                st.error("Product name required.")
            elif (
                products["product_name"].str.lower() == name.strip().lower()
            ).any():
                st.error("Product already exists.")
            else:
                pid = next_id(products["product_id"].tolist(), "P")
                products.loc[len(products)] = [
                    pid,
                    name.strip(),
                    sku,
                    unit,
                    "Yes",
                    datetime.now().isoformat(timespec="seconds"),
                ]
                write_master("Products", products)
                log_action("admin", "CREATE", "Product", pid, name)
                st.rerun()
    if not products.empty:
        st.dataframe(
            products[
                ["product_id", "product_name", "sku", "unit", "active"]
            ],
            hide_index=True,
            use_container_width=True,
        )
        pid = st.selectbox(
            "Select product to edit",
            products["product_id"],
            format_func=lambda x: products.loc[
                products["product_id"] == x, "product_name"
            ].iloc[0],
        )
        p = products[products["product_id"] == pid].iloc[0]
        with st.form("edit_product"):
            nm = st.text_input("Product name", p["product_name"])
            sku = st.text_input("SKU", p["sku"])
            unit = st.text_input("Unit", p["unit"])
            status = st.selectbox(
                "Status", ["Yes", "No"],
                index=(0 if p["active"] == "Yes" else 1),
            )
            save = st.form_submit_button("Save product")
        if save:
            products.loc[
                products["product_id"] == pid,
                ["product_name", "sku", "unit", "active"],
            ] = [nm, sku, unit, status]
            write_master("Products", products)
            log_action("admin", "UPDATE", "Product", pid, nm)
            st.rerun()


# ---------------------------------------------------------------------
# Admin - bulk upload
# ---------------------------------------------------------------------

BULK_SHEETS = {
    "Users": [
        "username", "password", "role", "name",
        "mobile", "address", "active",
    ],
    "Products": ["product_id", "product_name", "sku", "unit", "active"],
    "Beats": ["beat_id", "username", "beat_name", "beat_days", "active"],
    "Outlets": [
        "outlet_id", "username", "beat_id", "outlet_name",
        "owner_name", "mobile", "address", "active",
    ],
}

_BULK_SYNONYMS = {
    "user": "username", "user_name": "username", "login": "username",
    "cso": "username", "cso_username": "username",
    "pass": "password",
    "account_type": "role", "type": "role",
    "full_name": "name", "cso_name": "name",
    "mobile_number": "mobile", "phone": "mobile", "owner_mobile": "mobile",
    "status": "active", "is_active": "active",
    "product": "product_name",
    "product_code": "product_id", "pid": "product_id",
    "code": "sku", "uom": "unit",
    "beat": "beat_name", "beat_code": "beat_id",
    "days": "beat_days", "beat_day": "beat_days", "beat_day_list": "beat_days",
    "outlet": "outlet_name", "outlet_code": "outlet_id",
    "owner": "owner_name",
}


def _bulk_clean_text(value):
    return str(value).strip() if value is not None else ""


def _bulk_normalise_active(value):
    v = _bulk_clean_text(value).lower()
    if v in ("", "yes", "y", "true", "1", "active"):
        return "Yes"
    if v in ("no", "n", "false", "0", "inactive"):
        return "No"
    return "Yes"


def _normalise_bulk_columns(df):
    d = df.copy()
    new = []
    for c in d.columns:
        key = str(c).strip().lower().replace(" ", "_").replace("-", "_")
        new.append(_BULK_SYNONYMS.get(key, key))
    d.columns = new
    return d


def _read_bulk_file(uploaded, csv_entity):
    frames, errors = {}, []
    name = str(uploaded.name).lower()
    mapping = {
        "users": "Users",
        "products": "Products",
        "beats": "Beats",
        "outlets": "Outlets",
    }
    if name.endswith((".xlsx", ".xls")):
        try:
            xls = pd.ExcelFile(uploaded)
        except Exception as exc:
            return {}, [f"Could not read Excel file: {exc}"]
        for sheet in xls.sheet_names:
            key = sheet.strip().lower()
            if key in mapping:
                df = xls.parse(sheet, dtype=str)
                frames[mapping[key]] = _normalise_bulk_columns(df.fillna(""))
    else:
        try:
            df = pd.read_csv(uploaded, dtype=str)
        except Exception as exc:
            return {}, [f"Could not read CSV file: {exc}"]
        frames[csv_entity] = _normalise_bulk_columns(df.fillna(""))
    if not frames:
        return {}, [
            "No recognised sheet found. Use sheet names: Users, Products, Beats, Outlets."
        ]
    return frames, errors


def _validate_users_bulk(df, existing_usernames):
    rows, errors, seen = [], [], set()
    role_map = {
        "CSO": "CSO",
        "ASE": "ASE/ASM",
        "ASM": "ASE/ASM",
        "ASE/ASM": "ASE/ASM",
        "ADMIN": "Admin",
    }
    for i, r in df.iterrows():
        excel_row = i + 2
        uname = _bulk_clean_text(r.get("username", ""))
        if not uname:
            errors.append(f"Users row {excel_row}: username is required.")
            continue
        key = uname.lower()
        if key in seen:
            errors.append(
                f"Users row {excel_row}: duplicate username '{uname}' in file."
            )
            continue
        seen.add(key)
        role_raw = _bulk_clean_text(r.get("role", "")).upper()
        role = role_map.get(role_raw, "CSO" if not role_raw else "")
        if not role:
            errors.append(
                f"Users row {excel_row}: role '{role_raw}' is not valid "
                "(use CSO, ASE/ASM or Admin)."
            )
            continue
        password = str(r.get("password", "") or "")
        if key not in existing_usernames and not password.strip():
            errors.append(
                f"Users row {excel_row}: password is required for new user '{uname}'."
            )
            continue
        rows.append(
            {
                "username": uname,
                "password": password,
                "role": role,
                "name": _bulk_clean_text(r.get("name", "")) or uname,
                "mobile": _bulk_clean_text(r.get("mobile", "")),
                "address": _bulk_clean_text(r.get("address", "")),
                "active": _bulk_normalise_active(r.get("active", "Yes")),
            }
        )
    return pd.DataFrame(rows), errors


def _validate_products_bulk(df):
    rows, errors, seen = [], [], set()
    for i, r in df.iterrows():
        excel_row = i + 2
        pname = _bulk_clean_text(r.get("product_name", ""))
        if not pname:
            errors.append(
                f"Products row {excel_row}: product_name is required."
            )
            continue
        pid = _bulk_clean_text(r.get("product_id", ""))
        if pid:
            if pid.upper() in seen:
                errors.append(
                    f"Products row {excel_row}: duplicate product_id "
                    f"'{pid}' in file."
                )
                continue
            seen.add(pid.upper())
        rows.append(
            {
                "product_id": pid,
                "product_name": pname,
                "sku": _bulk_clean_text(r.get("sku", "")),
                "unit": _bulk_clean_text(r.get("unit", "")) or "Case",
                "active": _bulk_normalise_active(r.get("active", "Yes")),
            }
        )
    return pd.DataFrame(rows), errors


def _validate_beats_bulk(df, valid_usernames):
    rows, errors = [], []
    seen_id, seen_name = set(), set()
    for i, r in df.iterrows():
        excel_row = i + 2
        uname = _bulk_clean_text(r.get("username", ""))
        bname = _bulk_clean_text(r.get("beat_name", ""))
        if not uname:
            errors.append(f"Beats row {excel_row}: username is required.")
            continue
        if uname.lower() not in valid_usernames:
            errors.append(
                f"Beats row {excel_row}: user '{uname}' does not exist "
                "(add them in the Users sheet first)."
            )
            continue
        if not bname:
            errors.append(f"Beats row {excel_row}: beat_name is required.")
            continue
        days_norm, bad = _normalise_days(r.get("beat_days", ""))
        if bad:
            errors.append(
                f"Beats row {excel_row}: invalid day(s) {', '.join(bad)}. "
                "Use Monday…Sunday."
            )
            continue
        if not days_norm:
            errors.append(
                f"Beats row {excel_row}: beat_days is required "
                "(e.g. 'Monday, Wednesday')."
            )
            continue
        bid = _bulk_clean_text(r.get("beat_id", ""))
        if bid:
            if bid.upper() in seen_id:
                errors.append(
                    f"Beats row {excel_row}: duplicate beat_id '{bid}' in file."
                )
                continue
            seen_id.add(bid.upper())
        name_key = (uname.lower(), bname.lower())
        if name_key in seen_name:
            errors.append(
                f"Beats row {excel_row}: duplicate beat_name '{bname}' "
                f"for user '{uname}' in file."
            )
            continue
        seen_name.add(name_key)
        rows.append(
            {
                "beat_id": bid,
                "username": uname,
                "beat_name": bname,
                "beat_days": days_norm,
                "active": _bulk_normalise_active(r.get("active", "Yes")),
            }
        )
    return pd.DataFrame(rows), errors


def _beats_for_user_with_uploads(username, beats_preview):
    existing = read_beat_tab(username, "Beats")
    if beats_preview is None or beats_preview.empty:
        return existing
    up = beats_preview[
        beats_preview["username"].astype(str).str.lower() == username.lower()
    ]
    if up.empty:
        return existing
    add = up[BEAT_TABS["Beats"]].copy()
    if existing.empty:
        return add.reset_index(drop=True)
    existing_ids = existing["beat_id"].astype(str).str.upper()
    existing = existing[~existing_ids.isin(add["beat_id"].astype(str).str.upper())]
    return pd.concat([existing, add], ignore_index=True)


def _validate_outlets_bulk(df, valid_usernames, beats_preview):
    rows, errors = [], []
    seen_id, seen_name = set(), set()
    beats_cache = {}
    for i, r in df.iterrows():
        excel_row = i + 2
        uname = _bulk_clean_text(r.get("username", ""))
        oname = _bulk_clean_text(r.get("outlet_name", ""))
        if not uname:
            errors.append(f"Outlets row {excel_row}: username is required.")
            continue
        if uname.lower() not in valid_usernames:
            errors.append(
                f"Outlets row {excel_row}: user '{uname}' does not exist "
                "(add them in the Users sheet first)."
            )
            continue
        if not oname:
            errors.append(f"Outlets row {excel_row}: outlet_name is required.")
            continue
        beat_ref = _bulk_clean_text(r.get("beat_id", ""))
        if not beat_ref:
            errors.append(
                f"Outlets row {excel_row}: beat_id (beat code or beat name) "
                "is required."
            )
            continue
        if uname.lower() not in beats_cache:
            beats_cache[uname.lower()] = _beats_for_user_with_uploads(
                uname, beats_preview
            )
        resolved = _resolve_beat(beats_cache[uname.lower()], beat_ref)
        if not resolved:
            errors.append(
                f"Outlets row {excel_row}: beat '{beat_ref}' not found for "
                f"user '{uname}' (check the Beats sheet)."
            )
            continue
        oid = _bulk_clean_text(r.get("outlet_id", ""))
        if oid:
            if oid.upper() in seen_id:
                errors.append(
                    f"Outlets row {excel_row}: duplicate outlet_id '{oid}' in file."
                )
                continue
            seen_id.add(oid.upper())
        name_key = (uname.lower(), oname.lower())
        if name_key in seen_name and not oid:
            errors.append(
                f"Outlets row {excel_row}: duplicate outlet_name '{oname}' "
                f"for user '{uname}' in file."
            )
            continue
        seen_name.add(name_key)
        rows.append(
            {
                "outlet_id": oid,
                "username": uname,
                "beat_id": resolved,
                "outlet_name": oname,
                "owner_name": _bulk_clean_text(r.get("owner_name", "")),
                "mobile": _bulk_clean_text(r.get("mobile", "")),
                "address": _bulk_clean_text(r.get("address", "")),
                "active": _bulk_normalise_active(r.get("active", "Yes")),
            }
        )
    return pd.DataFrame(rows), errors


def _bulk_workbook_bytes():
    users = read_master("Users")
    if users.empty:
        users_out = pd.DataFrame(columns=BULK_SHEETS["Users"])
    else:
        users_out = users[
            ["username", "role", "name", "mobile", "address", "active"]
        ].copy()
        users_out.insert(1, "password", "")
    products = read_master("Products")
    products_out = (
        products[["product_id", "product_name", "sku", "unit", "active"]]
        if not products.empty
        else pd.DataFrame(columns=BULK_SHEETS["Products"])
    )
    beats = read_all_beats()
    beats_out = (
        beats[BULK_SHEETS["Beats"]]
        if not beats.empty
        else pd.DataFrame(columns=BULK_SHEETS["Beats"])
    )
    outlets = read_all_outlets()
    outlets_out = (
        outlets[BULK_SHEETS["Outlets"]]
        if not outlets.empty
        else pd.DataFrame(columns=BULK_SHEETS["Outlets"])
    )
    readme = pd.DataFrame(
        {
            "Topic": [
                "How to use this workbook",
                "IDs",
                "Beat days",
                "Users",
                "Passwords",
                "Upsert",
            ],
            "Details": [
                "Download, edit in Excel, then upload the same file on the Bulk Upload page.",
                "Leave beat_id / outlet_id / product_id blank to auto-number in series (B001, O001, P001...).",
                "Full day names or short names, separated by commas: Monday, Wednesday or Mon, Wed.",
                "Existing usernames are updated. New usernames must have a password.",
                "Blank password for an existing user keeps the current password.",
                "Existing rows are updated by ID; new rows are appended.",
            ],
        }
    )
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        users_out.to_excel(writer, sheet_name="Users", index=False)
        products_out.to_excel(writer, sheet_name="Products", index=False)
        beats_out.to_excel(writer, sheet_name="Beats", index=False)
        outlets_out.to_excel(writer, sheet_name="Outlets", index=False)
        readme.to_excel(writer, sheet_name="Read Me", index=False)
        all_sheets = {
            "Users": users_out,
            "Products": products_out,
            "Beats": beats_out,
            "Outlets": outlets_out,
            "Read Me": readme,
        }
        for sheet_name, frame in all_sheets.items():
            ws = writer.sheets[sheet_name]
            for idx, col in enumerate(frame.columns, 1):
                width = min(max(16, len(str(col)) + 2), 45)
                ws.column_dimensions[get_column_letter(idx)].width = width
    return buf.getvalue()


def _commit_bulk(previews):
    now = datetime.now().isoformat(timespec="seconds")

    if "Users" in previews and not previews["Users"].empty:
        up = previews["Users"]
        users = read_master("Users")
        for _, row in up.iterrows():
            uname = str(row["username"]).strip()
            mask = users["username"].astype(str).str.lower() == uname.lower()
            if mask.any():
                idx = users.index[mask][0]
                users.loc[idx, "role"] = row["role"]
                users.loc[idx, "name"] = row["name"]
                users.loc[idx, "mobile"] = row["mobile"]
                users.loc[idx, "address"] = row["address"]
                users.loc[idx, "active"] = row["active"]
                if str(row["password"]).strip():
                    users.loc[idx, "password_hash"] = pw_hash(row["password"])
            else:
                users.loc[len(users)] = [
                    uname,
                    pw_hash(row["password"]),
                    row["role"],
                    row["name"],
                    row["mobile"],
                    row["address"],
                    row["active"],
                    now,
                ]
        write_master("Users", users)

    if "Products" in previews and not previews["Products"].empty:
        up = previews["Products"]
        products = read_master("Products")
        for _, row in up.iterrows():
            pid = str(row["product_id"]).strip()
            mask = (
                products["product_id"].astype(str).str.upper() == pid.upper()
                if not products.empty else pd.Series(False)
            )
            if mask.any():
                idx = products.index[mask][0]
                products.loc[idx, "product_name"] = row["product_name"]
                products.loc[idx, "sku"] = row["sku"]
                products.loc[idx, "unit"] = row["unit"]
                products.loc[idx, "active"] = row["active"]
            else:
                products.loc[len(products)] = [
                    pid,
                    row["product_name"],
                    row["sku"],
                    row["unit"],
                    row["active"],
                    now,
                ]
        write_master("Products", products)

    if "Beats" in previews and not previews["Beats"].empty:
        up = previews["Beats"]
        all_beats = read_all_beats()
        for _, row in up.iterrows():
            bid = str(row["beat_id"]).strip()
            mask = all_beats["beat_id"].astype(str).str.upper() == bid.upper()
            if mask.any():
                idx = all_beats.index[mask][0]
                all_beats.loc[idx, "username"] = row["username"]
                all_beats.loc[idx, "beat_name"] = row["beat_name"]
                all_beats.loc[idx, "beat_days"] = row["beat_days"]
                all_beats.loc[idx, "active"] = row["active"]
            else:
                all_beats.loc[len(all_beats)] = [
                    bid,
                    row["username"],
                    row["beat_name"],
                    row["beat_days"],
                    row["active"],
                    now,
                ]
        affected = {str(u).lower() for u in up["username"]}
        for uname_lower in affected:
            grp = all_beats[
                all_beats["username"].astype(str).str.lower() == uname_lower
            ]
            if grp.empty:
                continue
            write_beat_tab(
                grp["username"].iloc[0], "Beats", grp.reset_index(drop=True)
            )

    if "Outlets" in previews and not previews["Outlets"].empty:
        up = previews["Outlets"]
        all_outlets = read_all_outlets()
        for _, row in up.iterrows():
            oid = str(row["outlet_id"]).strip()
            mask = (
                all_outlets["outlet_id"].astype(str).str.upper() == oid.upper()
            )
            if mask.any():
                idx = all_outlets.index[mask][0]
                all_outlets.loc[idx, "username"] = row["username"]
                all_outlets.loc[idx, "beat_id"] = row["beat_id"]
                all_outlets.loc[idx, "outlet_name"] = row["outlet_name"]
                all_outlets.loc[idx, "owner_name"] = row["owner_name"]
                all_outlets.loc[idx, "mobile"] = row["mobile"]
                all_outlets.loc[idx, "address"] = row["address"]
                all_outlets.loc[idx, "active"] = row["active"]
            else:
                all_outlets.loc[len(all_outlets)] = [
                    oid,
                    row["username"],
                    row["beat_id"],
                    row["outlet_name"],
                    row["owner_name"],
                    row["mobile"],
                    row["address"],
                    row["active"],
                    now,
                ]
        affected = {str(u).lower() for u in up["username"]}
        for uname_lower in affected:
            grp = all_outlets[
                all_outlets["username"].astype(str).str.lower() == uname_lower
            ]
            if grp.empty:
                continue
            write_beat_tab(
                grp["username"].iloc[0], "Outlets", grp.reset_index(drop=True)
            )


def admin_bulk_upload():
    st.subheader("Bulk Upload (Excel / CSV)")
    st.caption(
        "Download the workbook, edit it in Excel, and upload it back. "
        "Leave ID columns blank to auto-number them in series "
        "(B001, B002..., O001..., P001...)."
    )
    c1, c2 = st.columns(2)
    with c1:
        st.download_button(
            "⬇️ Download current data (Excel template)",
            data=_bulk_workbook_bytes(),
            file_name="grtraders_bulk_data.xlsx",
            mime=(
                "application/vnd.openxmlformats-officedocument"
                ".spreadsheetml.sheet"
            ),
            use_container_width=True,
            key="bulk_download",
        )
    with c2:
        csv_entity = st.selectbox(
            "If uploading a CSV, which data does it contain?",
            list(BULK_SHEETS.keys()),
            key="bulk_csv_entity",
        )
    uploaded = st.file_uploader(
        "Upload Excel (sheets: Users / Products / Beats / Outlets) or CSV",
        type=["xlsx", "xls", "csv"],
        key="bulk_upload",
    )
    if uploaded is None:
        st.info(
            "Nothing uploaded yet. Download the template above, "
            "edit it, then upload it here."
        )
        return

    frames, read_errors = _read_bulk_file(uploaded, csv_entity)
    if read_errors:
        for e in read_errors:
            st.error(e)
        return

    users_now = read_master("Users")
    existing_usernames = (
        set(users_now["username"].astype(str).str.lower())
        if not users_now.empty else set()
    )

    previews = {}
    all_errors = []

    if "Users" in frames:
        users_preview, errs = _validate_users_bulk(
            frames["Users"], existing_usernames
        )
        all_errors += errs
        previews["Users"] = users_preview
        if not users_preview.empty:
            existing_usernames |= set(
                users_preview["username"].astype(str).str.lower()
            )

    if "Products" in frames:
        products_preview, errs = _validate_products_bulk(frames["Products"])
        all_errors += errs
        if not products_preview.empty:
            prod_now = read_master("Products")
            allocated = _allocate_ids(
                prod_now["product_id"].tolist() if not prod_now.empty else [],
                products_preview["product_id"].tolist(),
                "P",
            )
            products_preview["product_id"] = allocated
        previews["Products"] = products_preview

    beats_preview = pd.DataFrame(columns=BULK_SHEETS["Beats"])
    if "Beats" in frames:
        beats_preview, errs = _validate_beats_bulk(
            frames["Beats"], existing_usernames
        )
        all_errors += errs
        if not beats_preview.empty:
            all_now = read_all_beats()
            allocated = _allocate_ids(
                all_now["beat_id"].tolist() if not all_now.empty else [],
                beats_preview["beat_id"].tolist(),
                "B",
            )
            beats_preview["beat_id"] = allocated
        previews["Beats"] = beats_preview

    if "Outlets" in frames:
        outlets_preview, errs = _validate_outlets_bulk(
            frames["Outlets"], existing_usernames, beats_preview
        )
        all_errors += errs
        if not outlets_preview.empty:
            all_now = read_all_outlets()
            allocated = _allocate_ids(
                all_now["outlet_id"].tolist() if not all_now.empty else [],
                outlets_preview["outlet_id"].tolist(),
                "O",
            )
            outlets_preview["outlet_id"] = allocated
        previews["Outlets"] = outlets_preview

    st.markdown("#### Preview")
    for entity, frame in previews.items():
        with st.expander(f"{entity} · {len(frame)} valid row(s)"):
            st.dataframe(frame, hide_index=True, use_container_width=True)

    if all_errors:
        st.error(f"Fix {len(all_errors)} issue(s) before uploading:")
        for e in all_errors[:60]:
            st.write(f"- {e}")
        if len(all_errors) > 60:
            st.caption(f"…and {len(all_errors) - 60} more.")
        return

    st.success(
        "All rows passed validation. Review the preview above, then commit."
    )
    if st.button(
        "✅ Commit to database", type="primary", use_container_width=True
    ):
        with st.spinner("Saving to database..."):
            _commit_bulk(previews)
        log_action(
            "admin",
            "BULK_UPLOAD",
            "Bulk",
            "",
            ", ".join(f"{k}:{len(v)}" for k, v in previews.items()),
        )
        st.success("Bulk upload committed.")
        st.rerun()


# ---------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------

def main():
    if not st.session_state.get("_setup_done"):
        with st.spinner("Setting up..."):
            ensure_setup()
        st.session_state["_setup_done"] = True
    if "user" not in st.session_state:
        login()
        return
    user = st.session_state.user
    sidebar_user(user)
    role = user["role"]
    st.title("🥤 Campa Beat & Sales")
    st.caption("G.R. Traders · Distributor Management")
    if role == "CSO":
        menu = st.sidebar.radio(
            "Navigation",
            [
                "Daily Sale",
                "Beat Plan",
                "Sale History",
                "My Reports",
                "My Profile",
            ],
        )
        if menu == "Daily Sale":
            daily_sale(user)
        elif menu == "Beat Plan":
            beat_plan(user)
        elif menu == "Sale History":
            sale_history(user)
        elif menu == "My Reports":
            reports(user)
        else:
            cso_profile(user)
    elif role == "ASE/ASM":
        st.sidebar.radio("Navigation", ["Reports"])
        reports(user, admin=True)
    elif role == "Admin":
        menu = st.sidebar.radio(
            "Navigation",
            [
                "Reports",
                "Account Management",
                "Product Management",
                "Bulk Upload",
            ],
        )
        if menu == "Reports":
            reports(user, admin=True)
        elif menu == "Account Management":
            admin_accounts()
        elif menu == "Product Management":
            admin_products()
        else:
            admin_bulk_upload()
    else:
        st.error(
            "Your account role is not recognized. Contact Admin."
        )


if __name__ == "__main__":
    main()
