"""Admission Tracker - consolidated admission report from the Orchids ERP.

Run with:  streamlit run app.py
"""

from __future__ import annotations

import json
import os
from datetime import date, datetime

import pandas as pd
import streamlit as st

from erp_client import (
    COLUMNS,
    DEFAULT_PASSWORD,
    DEFAULT_USER,
    YEAR_PRESETS,
    ErpClient,
    ErpError,
    excel_bytes,
    grade_sort_key,
)

DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
os.makedirs(DATA_DIR, exist_ok=True)

st.set_page_config(page_title="Admission Tracker", page_icon="🎓", layout="wide")


# --------------------------------------------------------------- storage
def files_for(year_label: str) -> tuple[str, str, str]:
    base = os.path.join(DATA_DIR, f"admissions_{year_label}")
    return f"{base}.csv", f"{base}_summary.csv", f"{base}_meta.json"


def saved_report(year_label: str, start: str, end: str) -> tuple[pd.DataFrame, pd.DataFrame] | None:
    data_path, summary_path, meta_path = files_for(year_label)
    if not (os.path.exists(data_path) and os.path.exists(meta_path)):
        return None
    try:
        with open(meta_path, encoding="utf-8") as handle:
            meta = json.load(handle)
    except Exception:  # noqa: BLE001 - corrupt meta means "no cache"
        return None
    if meta.get("start") != start or meta.get("end") != end:
        return None
    df = pd.read_csv(data_path, dtype=str, keep_default_na=False)
    summary = pd.read_csv(summary_path) if os.path.exists(summary_path) else pd.DataFrame()
    return df, summary


def save_report(year_label: str, start: str, end: str, df: pd.DataFrame, summary: pd.DataFrame) -> None:
    data_path, summary_path, meta_path = files_for(year_label)
    df.to_csv(data_path, index=False, encoding="utf-8-sig")
    summary.to_csv(summary_path, index=False)
    with open(meta_path, "w", encoding="utf-8") as handle:
        json.dump(
            {
                "year": year_label,
                "session": YEAR_PRESETS[year_label][0],
                "start": start,
                "end": end,
                "rows": int(len(df)),
                "branches": int(len(summary)),
                "fetched_at": datetime.now().isoformat(timespec="seconds"),
            },
            handle,
            indent=2,
        )


def cache_info(year_label: str) -> str | None:
    _, _, meta_path = files_for(year_label)
    if not os.path.exists(meta_path):
        return None
    try:
        with open(meta_path, encoding="utf-8") as handle:
            meta = json.load(handle)
        return f"{meta['rows']:,} rows from {meta['branches']} branches, saved {meta['fetched_at'].replace('T', ' ')}"
    except Exception:  # noqa: BLE001
        return None


# ------------------------------------------------------------------ state
if "df" not in st.session_state:
    st.session_state.df = None
    st.session_state.summary = pd.DataFrame()
    st.session_state.loaded_year = None


def setting(name: str, fallback: str = "") -> str:
    """Read a value from Streamlit secrets, else from the environment."""
    try:
        value = st.secrets.get(name, "")
    except Exception:  # noqa: BLE001 - no secrets file is fine
        value = ""
    return str(value) if value else fallback


DEFAULT_ID = setting("ERP_USERNAME", DEFAULT_USER)
DEFAULT_PASS = setting("ERP_PASSWORD", DEFAULT_PASSWORD)


# -------------------------------------------------------------------- UI
st.title("Admission Tracker")
st.caption("Consolidated admission report for every branch. Same columns as the ERP "
           "'Download excel file' report.")

with st.sidebar:
    st.subheader("ERP login")
    username = st.text_input("ERP ID", value=st.session_state.get("username", DEFAULT_ID))
    password = st.text_input("Password", value=st.session_state.get("password", DEFAULT_PASS), type="password")
    if st.button("Connect", use_container_width=True):
        try:
            client = ErpClient(username, password)
            client.login()
            client.session_years()
            st.session_state.client = client
            st.session_state.username = username
            st.session_state.password = password
            st.success("Connected to the ERP.")
        except Exception as exc:  # noqa: BLE001 - shown to the user
            st.session_state.pop("client", None)
            st.error(f"Could not connect: {exc}")

    if "client" in st.session_state:
        session_label = st.session_state.client.session_years()
        if session_label:
            st.caption(f"Connected · {len(session_label)} session years available")

    st.divider()
    st.subheader("Report")
    year_label = st.selectbox("Year", list(YEAR_PRESETS), index=2)
    preset_session, preset_start, preset_end = YEAR_PRESETS[year_label]
    st.caption(f"Session {preset_session}")

    col_a, col_b = st.columns(2)
    start_date = col_a.date_input("Start date", value=date.fromisoformat(preset_start), key=f"start_{year_label}")
    end_date = col_b.date_input("End date", value=date.fromisoformat(preset_end), key=f"end_{year_label}")
    start = start_date.isoformat()
    end = end_date.isoformat()

    reuse = st.checkbox("Use saved data when the dates match", value=True)
    fetch = st.button("Fetch consolidated data", type="primary", use_container_width=True,
                      disabled="client" not in st.session_state)
    if "client" not in st.session_state:
        st.info("Connect to the ERP first.")

    info = cache_info(year_label)
    if info:
        st.caption(f"Saved for {year_label}: {info}")


def load_saved() -> bool:
    if not reuse:
        return False
    found = saved_report(year_label, start, end)
    if not found:
        return False
    st.session_state.df, st.session_state.summary = found
    st.session_state.loaded_year = year_label
    return True


if fetch:
    client: ErpClient = st.session_state.client
    bar = st.progress(0.0, text="Contacting the ERP…")

    def report_progress(done: int, total: int, branch: str) -> None:
        bar.progress(done / total, text=f"{done}/{total} branches · {branch}")

    try:
        df, summary, errors = client.collect(
            year_label, start, end, workers=6, progress=report_progress
        )
        bar.progress(1.0, text=f"Done · {len(df):,} admission rows")
        save_report(year_label, start, end, df, summary)
        st.session_state.df = df
        st.session_state.summary = summary
        st.session_state.loaded_year = year_label
        if errors:
            st.warning(f"{len(errors)} branch(es) failed. First ones: " + "; ".join(errors[:5]))
    except ErpError as exc:
        st.error(f"Fetch failed: {exc}")
    except Exception as exc:  # noqa: BLE001 - shown to the user
        st.error(f"Fetch failed: {exc}")

if st.session_state.df is None:
    load_saved()

if st.session_state.df is None:
    st.info(
        "Connect with your ERP ID, pick a year and press **Fetch consolidated data**. "
        "The app reads every branch of that session year and builds one table."
    )
    st.stop()

df: pd.DataFrame = st.session_state.df
summary: pd.DataFrame = st.session_state.summary

if len(df) == 0:
    st.warning("No admission rows found for this year and date range.")
    st.stop()

# ---------------------------------------------------------------- metrics
total_apps = int(summary["Total Applications"].sum()) if len(summary) else 0
total_regs = int(summary["Total Registrations"].sum()) if len(summary) else 0
total_adm = int(summary["Total Admissions"].sum()) if len(summary) else len(df)

m1, m2, m3, m4 = st.columns(4)
m1.metric("Total Applications", f"{total_apps:,}")
m2.metric("Total Registrations", f"{total_regs:,}")
m3.metric("Total Admissions", f"{total_adm:,}")
m4.metric("Branches with data", f"{int((summary['Total Admissions'] > 0).sum()) if len(summary) else df['Branch Name'].nunique():,}")

st.caption(f"Year {st.session_state.loaded_year or year_label} · {start} to {end} · "
           f"{len(df):,} admission rows")

# ---------------------------------------------------------------- filters
grades = sorted(df["Class Name"].unique(), key=grade_sort_key)
branches = sorted(df["Branch Name"].unique())

f1, f2, f3 = st.columns([1.2, 1.2, 1.6])
chosen_grades = f1.multiselect("Filter by Grade (empty = all)", grades, default=[])
chosen_branches = f2.multiselect("Filter by Branch (empty = all)", branches, default=[])
search = f3.text_input("Search student / application no / enrollment code", "")

view = df[df["Class Name"].isin(chosen_grades or grades) & df["Branch Name"].isin(chosen_branches or branches)]
if search.strip():
    needle = search.strip().lower()
    mask = (
        view["Student Name"].str.lower().str.contains(needle, na=False)
        | view["Application No"].str.lower().str.contains(needle, na=False)
        | view["Admission No"].str.lower().str.contains(needle, na=False)
        | view["Enrollment Code"].str.lower().str.contains(needle, na=False)
    )
    view = view[mask]

st.subheader(f"Admission records ({len(view):,} of {len(df):,})")
st.dataframe(view, use_container_width=True, height=520)

st.download_button(
    "Download Excel (filtered)",
    data=excel_bytes(view),
    file_name=f"admissions_{year_label}_{start}_to_{end}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
)

with st.expander("Branch summary (Applications / Registrations / Admissions)"):
    st.dataframe(summary, use_container_width=True, height=400)
    st.download_button(
        "Download branch summary (CSV)",
        data=summary.to_csv(index=False).encode("utf-8-sig"),
        file_name=f"branch_summary_{year_label}.csv",
        mime="text/csv",
    )
