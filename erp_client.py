"""Client for the Orchids Eduvate ERP admission report APIs.

The ERP screen (Total Form Report) builds its numbers from these endpoints:
  * GET totalform-report/      -> per-branch totals (Applications / Registrations / Admissions)
  * GET admission-report/      -> the raw rows behind the "Download excel file" button

We call the endpoints directly so the export does not need the browser or the
10 second "Generate Excel" wait.
"""

from __future__ import annotations

import json
import os
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from typing import Callable, Iterable

import pandas as pd
import requests

LOGIN_URL = "https://orchids.letseduvate.com/qbox/erp_user/user-mgmt/staff-login/"
YEARS_URL = "https://orchids.finance.letseduvate.com/qbox/apiV2/finance-session-year-list/"
REPORT_URL = "https://orchids.finance.letseduvate.com/qbox/apiV1/report"

# Credentials come from the environment so they never live in the repo.
DEFAULT_USER = os.environ.get("ERP_USERNAME", "")
DEFAULT_PASSWORD = os.environ.get("ERP_PASSWORD", "")

# Year tab -> (session year label, default start date, default end date)
YEAR_PRESETS: dict[str, tuple[str, str, str]] = {
    "2024": ("2024-25", "2023-06-01", "2024-12-31"),
    "2025": ("2025-26", "2024-06-01", "2025-12-31"),
    "2026": ("2026-27", "2025-06-01", "2026-12-31"),
    "2027": ("2027-28", "2026-06-01", datetime.now().strftime("%Y-%m-%d")),
}

# Same column names and order as the ERP "Download excel file" output.
COLUMNS = [
    "Class Name", "Branch Name", "Application No", "Application Date", "Application Amount",
    "Registration No", "Registration Date", "Registration Amount", "Admission No",
    "Admission Date", "ERP Generated At", "Admission Date Time", "Enquiry Code",
    "Enrollment Code", "Student Name", "Gender", "Class Section", "Father Name",
    "Latest Status", "Student Status", "System Entered Date", "Student Address",
    "Principal Interview Status", "Special Child Interview Status", "Created At",
    "Staff Admission", "Staff ERP", "IS RTE Student",
]

GRADE_ORDER = {name: i for i, name in enumerate(
    ["Pre-Nursery", "Nursery", "K1", "K2"] + [f"Grade {n}" for n in range(1, 13)]
)}

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/126.0 Safari/537.36",
    "Accept": "application/json, text/plain, */*",
    "Origin": "https://orchids.letseduvate.com",
    "Referer": "https://orchids.letseduvate.com/",
}


class ErpError(RuntimeError):
    pass


def grade_sort_key(name: str) -> tuple[int, str]:
    return (GRADE_ORDER.get(name, 99), name)


def _fmt_date(value) -> str:
    """'2026-06-19T09:23:08.612572' -> '19-06-2026'."""
    if not value:
        return ""
    text = str(value)
    try:
        return datetime.fromisoformat(text).strftime("%d-%m-%Y")
    except ValueError:
        return text[:10]


def _fmt_datetime(value) -> str:
    """'2026-06-19T09:23:08.612572' -> '19-06-2026 09:23'."""
    if not value:
        return ""
    text = str(value)
    try:
        return datetime.fromisoformat(text).strftime("%d-%m-%Y %H:%M")
    except ValueError:
        return text


def _amount(value) -> str:
    """'1000', 500.0 -> '1000', '500'."""
    if value is None or value == "":
        return ""
    try:
        number = float(value)
    except (TypeError, ValueError):
        return str(value)
    return str(int(number)) if number == int(number) else f"{number:g}"


def _yes_no(value) -> str:
    if value is None or value == "":
        return ""
    return "Yes" if bool(value) else "No"


def row_to_record(row: dict) -> dict:
    """Map one API row to the ERP Excel columns."""
    return {
        "Class Name": row.get("grade_name") or "",
        "Branch Name": row.get("branch_name") or "",
        "Application No": row.get("application_no") or "",
        "Application Date": row.get("application_date") or "",
        "Application Amount": _amount(row.get("application_amount")),
        "Registration No": row.get("registration_no") or "",
        "Registration Date": row.get("registration_date") or "",
        "Registration Amount": _amount(row.get("registration_amount")),
        "Admission No": row.get("admission_number") or "",
        "Admission Date": row.get("admission_date") or "",
        "ERP Generated At": row.get("erp_generated_at") or "",
        "Admission Date Time": row.get("admission_datetime") or "",
        "Enquiry Code": row.get("registration__application__enquiry_code") or "",
        "Enrollment Code": row.get("erp_id") or "",
        "Student Name": row.get("student_name") or "",
        "Gender": row.get("gender") or "",
        "Class Section": row.get("section_name") or "",
        "Father Name": row.get("father_name") or "",
        "Latest Status": row.get("latest_status") or "",
        "Student Status": "Active" if row.get("is_active") else "Inactive",
        "System Entered Date": _fmt_date(row.get("system_entry_date")),
        "Student Address": row.get("current_address") or "",
        "Principal Interview Status": row.get("principle_interview_status") or "",
        "Special Child Interview Status": row.get("special_child_interview_status") or "",
        "Created At": _fmt_datetime(row.get("system_entry_date")),
        "Staff Admission": _yes_no(row.get("is_staff")),
        "Staff ERP": row.get("staff_erp") or "",
        "IS RTE Student": (row.get("RTE_STUDENT") or "").upper(),
    }


class ErpClient:
    def __init__(self, username: str = DEFAULT_USER, password: str = DEFAULT_PASSWORD):
        self.username = username
        self.password = password
        self.session = requests.Session()
        self.session.headers.update(HEADERS)
        self.token: str | None = None
        self._years: list[dict] | None = None
        self._lock = threading.Lock()

    # ---------------------------------------------------------------- auth
    def login(self) -> None:
        resp = self.session.post(
            LOGIN_URL,
            json={"username": self.username, "password": self.password, "unified_login": True},
            timeout=60,
        )
        if resp.status_code != 200:
            raise ErpError(f"Login failed ({resp.status_code}): {resp.text[:200]}")
        payload = resp.json()
        token = (payload.get("result") or {}).get("access")
        if not token:
            raise ErpError(f"Login gave no access token: {payload.get('message')}")
        self.token = token
        self.session.headers["Authorization"] = f"Bearer {token}"

    def _headers(self) -> dict:
        with self._lock:
            if not self.token:
                self.login()
            return dict(self.session.headers)

    def _get(self, url: str, params: dict | None = None, timeout: int = 180, retries: int = 2):
        last: Exception | None = None
        for attempt in range(retries + 1):
            try:
                headers = self._headers()
                resp = self.session.get(url, params=params, headers=headers, timeout=timeout)
                if resp.status_code == 401 and attempt == 0:
                    with self._lock:
                        self.token = None
                        self.login()
                    continue
                if resp.status_code >= 400:
                    raise ErpError(f"HTTP {resp.status_code}: {resp.text[:150]}")
                return resp.json()
            except Exception as exc:  # noqa: BLE001 - retried
                last = exc
                time.sleep(1.5 * (attempt + 1))
        raise ErpError(str(last))

    # --------------------------------------------------------------- years
    def session_years(self) -> list[dict]:
        if self._years is None:
            self._years = self._get(YEARS_URL, timeout=90)
        return self._years

    def year_entry(self, session_label: str) -> dict:
        for year in self.session_years():
            if year.get("session_year") == session_label:
                return year
        raise ErpError(f"Session year {session_label} is not in the ERP year list")

    def branches(self, session_label: str) -> list[tuple[int, str]]:
        """[(branch_id, branch_name)] for one session year."""
        entry = self.year_entry(session_label)
        seen: dict[int, str] = {}
        for branch in entry.get("branches") or []:
            bid, name = branch.get("branch_id"), branch.get("branch_name")
            if bid and name:
                seen[int(bid)] = name
        return sorted(seen.items(), key=lambda item: item[1])

    # -------------------------------------------------------------- report
    def branch_summary(self, year_id: int, branch_id: int, start: str, end: str) -> dict:
        data = self._get(
            f"{REPORT_URL}/totalform-report/",
            params={
                "finance_session_year_id": year_id,
                "start_date": start,
                "end_date": end,
                "branch_id": branch_id,
            },
        )
        rows = data.get("data") if isinstance(data, dict) else data
        return rows[0] if rows else {}

    def branch_admissions(self, year_id: int, branch_id: int, start: str, end: str) -> list[dict]:
        data = self._get(
            f"{REPORT_URL}/admission-report/",
            params={
                "finance_session_year_id": year_id,
                "start_date": start,
                "end_date": end,
                "branch_id": branch_id,
            },
        )
        rows = data.get("data") if isinstance(data, dict) else data
        return rows or []

    # -------------------------------------------------------------- collect
    def collect(
        self,
        year_label: str,
        start: str,
        end: str,
        workers: int = 6,
        progress: Callable[[int, int, str], None] | None = None,
        should_stop: Callable[[], bool] | None = None,
    ) -> tuple[pd.DataFrame, pd.DataFrame, list[str]]:
        """Fetch every branch of one year.

        Returns (admissions df, per-branch summary df, list of error strings).
        """
        session_label = YEAR_PRESETS[year_label][0] if year_label in YEAR_PRESETS else year_label
        entry = self.year_entry(session_label)
        year_id = int(entry["id"])
        branches = self.branches(session_label)
        if not branches:
            raise ErpError(f"No branches found for {session_label}")

        records: list[dict] = []
        summaries: list[dict] = []
        errors: list[str] = []
        done = 0
        total = len(branches)

        def work(branch_id: int, branch_name: str):
            rows = self.branch_admissions(year_id, branch_id, start, end)
            try:
                summary = self.branch_summary(year_id, branch_id, start, end)
            except ErpError:
                summary = {}
            return branch_name, rows, summary

        with ThreadPoolExecutor(max_workers=workers) as pool:
            futures = {pool.submit(work, bid, name): name for bid, name in branches}
            for future in as_completed(futures):
                name = futures[future]
                done += 1
                try:
                    _, rows, summary = future.result()
                    for row in rows:
                        records.append(row_to_record(row))
                    if summary or rows:
                        summaries.append({
                            "Branch Name": name,
                            "Total Applications": int(summary.get("total_applications") or 0),
                            "Total Registrations": int(summary.get("total_registrations") or 0),
                            "Total Admissions": int(summary.get("total_admissions") or len(rows)),
                        })
                except Exception as exc:  # noqa: BLE001 - reported to caller
                    errors.append(f"{name}: {exc}")
                if progress:
                    progress(done, total, name)
                if should_stop and should_stop():
                    for pending in futures:
                        pending.cancel()
                    break

        df = pd.DataFrame(records, columns=COLUMNS)
        if not df.empty:
            df["_grade_key"] = df["Class Name"].map(lambda g: grade_sort_key(g)[0])
            df = df.sort_values(["_grade_key", "Branch Name", "Class Name", "Student Name"],
                                kind="stable").drop(columns="_grade_key").reset_index(drop=True)
        summary_df = pd.DataFrame(
            summaries,
            columns=["Branch Name", "Total Applications", "Total Registrations", "Total Admissions"],
        ).sort_values("Branch Name").reset_index(drop=True)
        return df, summary_df, errors


def write_excel(df: pd.DataFrame, path: str) -> None:
    """Write a DataFrame to an .xlsx file with a readable layout."""
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Admissions")
        sheet = writer.sheets["Admissions"]
        sheet.freeze_panes = "A2"
        for idx, column in enumerate(df.columns, start=1):
            width = max(len(str(column)), *(len(str(v)) for v in df[column].head(500))) if len(df) else len(str(column))
            sheet.column_dimensions[sheet.cell(row=1, column=idx).column_letter].width = min(max(width + 2, 10), 55)


def excel_bytes(df: pd.DataFrame) -> bytes:
    from io import BytesIO

    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Admissions")
        sheet = writer.sheets["Admissions"]
        sheet.freeze_panes = "A2"
    return buffer.getvalue()
