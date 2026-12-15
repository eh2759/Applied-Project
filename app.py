#!/usr/bin/env python3
"""Local workforce analytics. Run: python app.py (opens http://127.0.0.1:8000).

Dependencies: fastapi, uvicorn, openpyxl. All workforce processing stays local.
The HTML interface is embedded below so this is a single application script.
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import io
import json
import math
import os
import re
import sqlite3
import statistics
import unicodedata
import uuid
from collections import Counter, defaultdict, deque
from datetime import date, datetime, timezone
from pathlib import Path
from typing import Any
from zipfile import BadZipFile, ZipFile

from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import HTMLResponse, Response
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

BASE = Path(__file__).resolve().parent
DATA_HOME = Path(os.environ.get("WORKFORCE_DATA_DIR", str(BASE / "local_data")))
SAMPLE = BASE / "data" / "workday_employee_census_50_inefficient.xlsx"
MAX_BYTES = 25 * 1024 * 1024
MAX_RECORDS = 120_000
FIELDS = {
    "employee_id": ("Employee ID", True, ["employee id", "worker id", "employee number", "person id"]),
    "name": ("Employee name", False, ["employee name", "full name", "name"]),
    "first_name": ("First name", False, ["first name", "given name"]),
    "last_name": ("Last name", False, ["last name", "surname", "family name"]),
    "manager_id": ("Manager ID", True, ["manager employee id", "manager id", "supervisor id", "reports to"]),
    "job_title": ("Job title", False, ["job title", "position title", "title"]),
    "role_category": ("Functional role category", False, ["role category", "job family", "functional role"]),
    "business_unit": ("Business unit", False, ["business unit", "company", "division"]),
    "department": ("Department", False, ["department", "function", "department name"]),
    "grade": ("Grade / management label", False, ["management level", "job grade", "grade", "organizational level"]),
    "location": ("Location", False, ["work city", "location", "city", "geographic location"]),
    "country": ("Country", False, ["work country", "country"]),
    "employment_type": ("Employment type", False, ["employee type", "employment type", "worker type"]),
    "status": ("Employment status", True, ["employment status", "status", "worker status"]),
    "fte": ("FTE", False, ["fte", "full time equivalent", "full-time equivalent"]),
    "reporting_date": ("Reporting date", True, ["file date", "reporting date", "census effective date", "effective date", "snapshot date"]),
}
DIMENSIONS = ["business_unit", "department", "location", "country", "grade", "employment_type", "role_category"]
NULLS = {"", "n/a", "na", "null", "none", "blank", "nan", "(blank)", "-"}
STATUS = {"active": "Active", "a": "Active", "employed": "Active", "on leave": "On Leave", "leave": "On Leave", "loa": "On Leave", "terminated": "Terminated", "inactive": "Inactive", "t": "Terminated"}
TYPES = {"regular": "Regular", "employee": "Regular", "permanent": "Regular", "contract": "Contract", "contractor": "Contract", "contingent worker": "Contract", "temporary": "Temporary", "temp": "Temporary"}
DEFAULT_RULES = {
    "statuses": ["Active"], "include_contractors": True, "basis": "Headcount",
    "group_by": ["department"], "filters": {}, "min_span": 4, "max_management_layers": 5,
    "ratio_min": 5.0, "ratio_max": 10.0, "min_group_size": 5,
    "exempt_manager_ids": [], "department_overrides": {}, "severity_weight": 0.6,
    "high_priority": 65, "medium_priority": 35, "custom_numerator": [], "custom_denominator": [],
}
SOURCES = {
    "span": {
        "range": "Player/coach 3–5; coach 6–7; supervisor 8–10; facilitator 11–15; coordinator 15+ direct reports",
        "source": "FCMAT, Lynwood Unified School District review (16 Aug 2024), Table 2, printed p. 4 / PDF p. 17",
        "url": "https://www.fcmat.org/PublicationsReports/Lynwood%20Unified%20Final%20Report.pdf#page=17",
        "primary_source": "McKinsey, How to identify the right spans of control (21 Dec 2017)",
        "primary_url": "https://www.mckinsey.com/capabilities/people-and-organization/our-insights/how-to-identify-the-right-spans-of-control-for-your-organization",
        "caveat": "FCMAT is a secondary summary of McKinsey's archetypes, applied in a school-district review. The census does not establish archetypes. The default <4 screen comes from the supplied requirements; it is not a universal minimum. Published spans use headcount, not FTE.",
    },
    "layers": {
        "range": "Published comparison: ≤7 total organizational layers; reported database average 8–9",
        "source": "Bain & Company, Streamlining spans and layers, p. 1 (historical, circa 2010)",
        "url": "https://media.bain.com/Images/Capability_Brief_Streamlining_spans_and_layers.pdf#page=1",
        "primary_source": "Bain's summarized database of 125+ global companies; individual observations are not supplied",
        "primary_url": "https://media.bain.com/Images/Capability_Brief_Streamlining_spans_and_layers.pdf",
        "caveat": "Published consulting synthesis, not a size-matched benchmark for 50 employees. Total organizational layers differ from this app's count of people managers on a reporting path. The ≤5 management-layer screen is an illustrative requirement, not a conversion of Bain's benchmark.",
    },
    "ratio": {
        "range": "7–10 individual contributors per manager (expert opinion)",
        "source": "Texas Christian University, Horned Frogs in the News, 17 Jan 2025; summary of 16 Dec 2024 coverage quoting Joe Roh",
        "url": "https://www.tcu.edu/news/2025/horned-frogs-in-the-news-dec-16-31-2024.php",
        "primary_source": "Context check: Gusto, The Manager Mass Exodus (30 Jun 2025), 2024 industry differences",
        "primary_url": "https://gusto.com/resources/gusto-insights/managerial-flattening-2025",
        "caveat": "A secondary expert-opinion reference, not a validated target for this employer. Gusto reports industry variation (4.3 to 11.9 ICs per manager), reinforcing the need to match context. The app's 5–10 screen is a configurable planning assumption. External references are headcount-based.",
    },
}


def now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def encode(obj: Any) -> str:
    return json.dumps(obj, ensure_ascii=False, allow_nan=False, separators=(",", ":"))


def db() -> sqlite3.Connection:
    DATA_HOME.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(DATA_HOME / "workforce.sqlite3", timeout=30)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys=ON")
    con.executescript("""
        CREATE TABLE IF NOT EXISTS datasets (
            id TEXT PRIMARY KEY, parent_id TEXT, version INTEGER, name TEXT, size INTEGER,
            sheet TEXT, created TEXT, approved INTEGER, original BLOB, body TEXT);
        CREATE TABLE IF NOT EXISTS runs (
            id TEXT PRIMARY KEY, dataset_id TEXT REFERENCES datasets(id) ON DELETE CASCADE,
            created TEXT, config TEXT, result TEXT);
        CREATE TABLE IF NOT EXISTS reviews (
            run_id TEXT REFERENCES runs(id) ON DELETE CASCADE, finding_id TEXT,
            body TEXT, PRIMARY KEY(run_id, finding_id));
        CREATE TABLE IF NOT EXISTS profiles (name TEXT PRIMARY KEY, body TEXT);
    """)
    return con


def tidy(value: Any) -> str:
    if value is None:
        return ""
    text = " ".join(unicodedata.normalize("NFKC", str(value)).split())
    return "" if text.casefold() in NULLS else text


def identifier(value: Any) -> str:
    # Preserve case and literal text: '0001', '1.0', and 'e001' are distinct IDs.
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return tidy(value)


def key(value: str) -> str:
    return re.sub(r"[^a-z0-9]", "", value.casefold())


def auto_mapping(headers: list[str]) -> dict:
    mapping = {}
    for field, (label, mandatory, aliases) in FIELDS.items():
        candidates = [h for h in headers if key(h) in {key(a) for a in aliases + [field]}]
        # Ambiguity is deliberately left for the user to resolve.
        mapping[field] = candidates[0] if len(candidates) == 1 else ""
    # Workday distinguishes the broad Worker Type (Employee) from Employee Type
    # (Regular / Contract). Use the latter for the supplied census template.
    if "Employee Type" in headers and "Worker Type" in headers:
        mapping["employment_type"] = "Employee Type"
    return mapping


def scalar(value: Any) -> Any:
    return value.isoformat() if isinstance(value, (date, datetime)) else value


def read_upload(content: bytes, name: str, sheet: str = "") -> tuple[list, list, list, str, int]:
    if not content or len(content) > MAX_BYTES:
        raise ValueError("Choose a nonempty file smaller than 25 MB.")
    suffix = Path(name).suffix.lower()
    blank_rows = 0
    sheets = []
    if suffix == ".csv":
        try:
            text = content.decode("utf-8-sig")
        except UnicodeDecodeError as exc:
            raise ValueError("Save this CSV with UTF-8 encoding, then upload it again.") from exc
        try:
            dialect = csv.Sniffer().sniff(text[:8192], delimiters=",;\t|")
        except csv.Error:
            dialect = csv.excel
        rows = list(csv.reader(io.StringIO(text), dialect))
        selected = "CSV"
    elif suffix == ".xlsx":
        try:
            with ZipFile(io.BytesIO(content)) as archive:
                if sum(x.file_size for x in archive.infolist()) > 250 * 1024 * 1024:
                    raise ValueError("This workbook expands beyond the 250 MB limit. Export the census sheet as CSV.")
            wb = load_workbook(io.BytesIO(content), read_only=True, data_only=False)
            sheets = wb.sheetnames
            selected = sheet or sheets[0]
            if selected not in sheets:
                raise ValueError("Select a worksheet listed in this workbook.")
            rows = []
            for cells in wb[selected].iter_rows():
                values = []
                for cell in cells:
                    v = cell.value
                    if cell.data_type == "f":
                        raise ValueError("The census contains Excel formulas. Paste values into a copy before uploading.")
                    # Excel's 000000 formats are significant for numeric identifiers.
                    if isinstance(v, (int, float)) and not isinstance(v, bool) and re.fullmatch(r"0+", cell.number_format or "") and float(v).is_integer():
                        v = str(int(v)).zfill(len(cell.number_format))
                    values.append(scalar(v))
                rows.append(values)
                if len(rows) > MAX_RECORDS + 10_000:
                    raise ValueError("Too many worksheet rows. Keep at most 120,000 records and remove trailing formatted rows.")
            wb.close()
        except (BadZipFile, KeyError, OSError) as exc:
            raise ValueError("This workbook is unreadable. Save a fresh .xlsx or UTF-8 CSV copy.") from exc
    else:
        raise ValueError("Unsupported file. Upload an .xlsx or .csv census.")
    while rows and not any(tidy(v) for v in rows[0]):
        rows.pop(0)
        blank_rows += 1
    if not rows:
        raise ValueError("This worksheet is empty. Select a worksheet with a header and employee records.")
    headers = [tidy(v) for v in rows.pop(0)]
    while headers and not headers[-1]:
        headers.pop()
    if not headers or any(not h for h in headers) or len({key(h) for h in headers}) != len(headers):
        raise ValueError("Use one nonblank, unique column name per column in the first nonempty row.")
    records = []
    for row in rows:
        if not any(tidy(v) for v in row):
            blank_rows += 1
            continue
        if any(tidy(v) for v in row[len(headers):]):
            raise ValueError("Some data extends beyond the header. Add the missing column names.")
        records.append(dict(zip(headers, row[:len(headers)] + [None] * max(0, len(headers) - len(row)))))
    if not records:
        raise ValueError("No employee records were found below the header.")
    if len(records) > MAX_RECORDS:
        raise ValueError("The local app accepts at most 120,000 employee records per snapshot.")
    return headers, records, sheets, selected, blank_rows


def parse_date(value: Any) -> str:
    text = tidy(value)
    if not text:
        return ""
    try:
        return datetime.fromisoformat(text.replace("Z", "+00:00")).date().isoformat()
    except ValueError:
        pass
    for pattern in ("%m/%d/%Y", "%m/%d/%y", "%Y/%m/%d"):
        try:
            return datetime.strptime(text, pattern).date().isoformat()
        except ValueError:
            pass
    return "!invalid:" + text


def standardize(raw: list[dict], mapping: dict, config: dict, overrides: dict, exclusions: list[int]) -> dict:
    issues, changes, records = [], [], []
    seen_exact = set()
    duplicates = excluded = 0
    aliases = config.get("classifications", {})
    excluded_rows = set(exclusions)

    def issue(r, field, kind, severity, resolution):
        issues.append({"row": r.get("source_row"), "employee_id": r.get("employee_id", ""),
                       "department": r.get("department", "Unassigned"), "field": field,
                       "issue_type": kind, "severity": severity, "resolution": resolution})

    for n, source in enumerate(raw, 1):
        if n in excluded_rows:
            excluded += 1
            continue
        fingerprint = encode(source)
        if fingerprint in seen_exact:
            duplicates += 1
            changes.append({"row": n, "field": "record", "original": "Exact duplicate", "updated": "Removed", "type": "deduplication", "timestamp": now()})
            continue
        seen_exact.add(fingerprint)
        r = {f: tidy(source.get(mapping.get(f, ""), "")) for f in FIELDS}
        r["source_row"] = n
        for f in ("employee_id", "manager_id"):
            raw_value = source.get(mapping.get(f, ""), "")
            r[f] = identifier(raw_value)
            if isinstance(raw_value, (float, int)):
                issue(r, f, "Numeric source identifier", "Warning", "Confirm the identifier text. Leading zeros absent from the source cannot be recovered.")
        r.update({f: value for f, value in overrides.get(str(n), {}).items() if f in FIELDS})
        r["employee_id"] = identifier(r["employee_id"])
        r["manager_id"] = identifier(r["manager_id"])
        r["name"] = tidy(r["name"]) or tidy(f"{r['first_name']} {r['last_name']}") or r["employee_id"]
        r["status"] = STATUS.get(tidy(r["status"]).casefold(), tidy(r["status"]))
        r["employment_type"] = TYPES.get(tidy(r["employment_type"]).casefold(), tidy(r["employment_type"])) or "Unassigned"
        for f in DIMENSIONS + ["job_title"]:
            v = tidy(r[f])
            lookup = {str(a).casefold(): str(b) for a, b in aliases.get(f, {}).items()}
            r[f] = lookup.get(v.casefold(), v) or ("Unclassified" if f == "role_category" else "Unassigned")
        role_by_dept = aliases.get("role_category_by_department", {})
        if r["role_category"] == "Unclassified" and r["department"] in role_by_dept:
            r["role_category"] = role_by_dept[r["department"]]
        r["reporting_date"] = parse_date(r["reporting_date"])
        v = tidy(r["fte"])
        try:
            r["fte"] = float(v) if v else None
            if r["fte"] is not None and (not math.isfinite(r["fte"]) or r["fte"] < 0):
                raise ValueError
        except (TypeError, ValueError):
            r["fte"] = None
            issue(r, "fte", "Invalid FTE", "Blocking", "Enter a finite nonnegative FTE, or exclude this source row.")
        if r["fte"] is None and not any(i["row"] == n and i["field"] == "fte" for i in issues[-2:]):
            issue(r, "fte", "Missing FTE", "Warning", "Supply FTE to enable complete FTE totals and FTE-based ratios. No default of 1 is applied.")
        if r["fte"] is not None and r["fte"] > config.get("max_fte", 1):
            issue(r, "fte", "FTE exceeds configured range", "Warning", "Confirm this FTE or correct it; the default expected maximum is 1.")
        for f in ("employee_id", "status", "reporting_date"):
            if not r[f]:
                issue(r, f, "Missing mandatory value", "Blocking", "Enter the missing value or exclude this row.")
        if r["reporting_date"].startswith("!invalid:"):
            issue(r, "reporting_date", "Invalid date", "Blocking", "Use YYYY-MM-DD, MM/DD/YYYY, or an Excel date.")
        if r["status"] and r["status"] not in set(STATUS.values()):
            issue(r, "status", "Unrecognized employment status", "Warning", "Correct the status or deliberately include this value in the population settings.")
        for f in ("department", "grade", "job_title", "role_category", "employment_type"):
            if r[f] in ("Unassigned", "Unclassified"):
                issue(r, f, "Missing optional classification", "Warning", "Review the mapping or enter a classification; structural manager metrics remain available.")
        for f in FIELDS:
            old = scalar(source.get(mapping.get(f, ""), ""))
            if str(old if old is not None else "") != str(r[f] if r[f] is not None else ""):
                changes.append({"row": n, "field": f, "original": old, "updated": r[f], "type": "override" if f in overrides.get(str(n), {}) else "standardization", "timestamp": now()})
        records.append(r)
    ids = Counter(r["employee_id"] for r in records if r["employee_id"])
    parents = {r["employee_id"]: r["manager_id"] for r in records if r["employee_id"]}
    root_ids = set(config.get("root_ids", []))
    external_ids = set(config.get("external_manager_ids", []))
    dates = {r["reporting_date"] for r in records if r["reporting_date"]}
    for r in records:
        i, m = r["employee_id"], r["manager_id"]
        if ids[i] > 1:
            issue(r, "employee_id", "Duplicate or conflicting employee ID", "Blocking", "Keep one complete record per employee and census date; resolve conflicting managers explicitly.")
        if m == i and i:
            issue(r, "manager_id", "Self-reporting", "Blocking", "Correct the manager ID from the source system.")
        elif m and m not in parents:
            if m in external_ids:
                issue(r, "manager_id", "External reporting boundary", "Warning", "External manager approved. Enterprise layers for this chain are unavailable; no internal root is invented.")
            else:
                issue(r, "manager_id", "Manager not found", "Blocking", "Add the manager, correct the ID, or explicitly designate the external manager ID.")
        elif not m and i not in root_ids:
            issue(r, "manager_id", "Unconfirmed top-level employee", "Blocking", "Confirm this employee in the top-level IDs field, or enter the missing manager.")
        if len(dates) > 1:
            issue(r, "reporting_date", "Mixed reporting periods", "Blocking", "Upload a single snapshot; all retained records must use the same reporting date.")
    # Iterative, linear-time graph traversal, including hierarchies deeper than Python's recursion limit.
    done, cycles = set(), set()
    for start in parents:
        path, positions, current = [], {}, start
        while current in parents and current not in done:
            if current in positions:
                cycles.update(path[positions[current]:])
                break
            positions[current] = len(path)
            path.append(current)
            current = parents[current]
        done.update(path)
    for r in records:
        if r["employee_id"] in cycles:
            issue(r, "manager_id", "Circular reporting chain", "Blocking", "Correct a manager link in this cycle; reporting relationships are never changed automatically.")
    if not records:
        issues.append({"row": None, "employee_id": "", "department": "", "field": "record", "issue_type": "Empty retained population", "severity": "Blocking", "resolution": "Retain at least one employee record."})
    completeness = [{"field": FIELDS[f][0], "complete": sum(r[f] not in (None, "", "Unassigned", "Unclassified") for r in records), "total": len(records)} for f in ("employee_id", "manager_id", "department", "grade", "fte", "role_category", "reporting_date")]
    affected = len({i["row"] for i in issues if i["row"] is not None})
    return {"records": records, "issues": issues, "transformations": changes, "completeness": completeness,
            "reconciliation": {"uploaded": len(raw), "retained": len(records), "excluded": excluded, "exact_duplicates_removed": duplicates},
            "quality": {"blocking": sum(i["severity"] == "Blocking" for i in issues), "warnings": sum(i["severity"] == "Warning" for i in issues), "affected_records": affected, "passing_records": len(records) - affected}}


def get_dataset(dataset_id: str) -> dict:
    with db() as con:
        row = con.execute("SELECT * FROM datasets WHERE id=?", (dataset_id,)).fetchone()
    if row is None:
        raise HTTPException(404, "Dataset not found. Select a saved dataset or upload a census.")
    return {**dict(row), "body": json.loads(row["body"])}


def dataset_view(d: dict) -> dict:
    body = d["body"]
    return {k: v for k, v in d.items() if k not in ("original", "body")} | {"body": {k: v for k, v in body.items() if k not in ("raw_rows",)}}


def new_dataset(content: bytes, filename: str, sheet: str = "") -> dict:
    headers, rows, sheets, selected, blanks = read_upload(content, filename, sheet)
    mapping = auto_mapping(headers)
    # Candidate roots are displayed for explicit confirmation at approval.
    root_candidates = [identifier(r.get(mapping.get("employee_id", ""))) for r in rows if not identifier(r.get(mapping.get("manager_id", "")))]
    config = {"root_ids": [i for i in root_candidates if i], "external_manager_ids": [], "max_fte": 1.0, "classifications": {}}
    body = {"headers": headers, "raw_rows": rows, "sheets": sheets, "blank_rows_ignored": blanks,
            "mapping": mapping, "config": config, "overrides": {}, "exclusions": [], "audit": []}
    body.update(standardize(rows, mapping, config, {}, []))
    item = {"id": uuid.uuid4().hex, "parent_id": None, "version": 1, "name": Path(filename).name, "size": len(content),
            "sheet": selected, "created": now(), "approved": 0, "original": content, "body": body}
    save_dataset(item)
    return item


def save_dataset(d: dict):
    with db() as con:
        con.execute("""INSERT INTO datasets VALUES (?,?,?,?,?,?,?,?,?,?)
            ON CONFLICT(id) DO UPDATE SET approved=excluded.approved, body=excluded.body""",
            (d["id"], d["parent_id"], d["version"], d["name"], d["size"], d["sheet"], d["created"], d["approved"], d["original"], encode(d["body"])))


def safe_ratio(a, b):
    return a / b if a is not None and b not in (None, 0) else None


def total_fte(rows):
    return sum(r["fte"] for r in rows) if rows and all(r["fte"] is not None for r in rows) else (0.0 if not rows else None)


def display(value, digits=2):
    if value is None:
        return "N/A"
    return f"{value:,.{digits}f}".rstrip("0").rstrip(".") if digits else f"{value:,}"


def validate_rules(incoming: dict) -> dict:
    cfg = json.loads(encode(DEFAULT_RULES)) | incoming
    for f, low, high in [("min_span", 1, 5000), ("max_management_layers", 1, 10000), ("min_group_size", 1, MAX_RECORDS), ("severity_weight", 0, 1), ("ratio_min", 0, 10000), ("ratio_max", 0, 10000), ("high_priority", 1, 100), ("medium_priority", 0, 99)]:
        v = cfg.get(f)
        if not isinstance(v, (int, float)) or isinstance(v, bool) or not math.isfinite(v) or not low <= v <= high:
            raise ValueError(f"{f} must be a finite number between {low} and {high}.")
    for f in ("min_span", "max_management_layers", "min_group_size"):
        if int(cfg[f]) != cfg[f]:
            raise ValueError(f"{f} must be a whole number.")
    if cfg["ratio_min"] > cfg["ratio_max"] or cfg["medium_priority"] >= cfg["high_priority"]:
        raise ValueError("Use an ascending ratio range and medium priority below high priority.")
    if cfg["basis"] not in ("Headcount", "FTE") or not set(cfg["group_by"]).issubset(DIMENSIONS):
        raise ValueError("Choose Headcount or FTE and supported organizational dimensions.")
    if not set(cfg.get("filters", {})).issubset(DIMENSIONS):
        raise ValueError("Choose supported display filters.")
    if not isinstance(cfg["statuses"], list) or not cfg["statuses"]:
        raise ValueError("Select at least one employment status.")
    if set(cfg["custom_numerator"]) & set(cfg["custom_denominator"]):
        raise ValueError("Custom ratio categories must be mutually exclusive. Remove overlapping categories.")
    for dept, override in cfg["department_overrides"].items():
        if set(override) - {"min_span", "max_management_layers", "ratio_min", "ratio_max", "exempt"}:
            raise ValueError(f"Unsupported department rule for {dept}.")
        test = {**cfg, **{k: v for k, v in override.items() if k != "exempt"}, "department_overrides": {}}
        validate_rules(test)
    return cfg


def compute(records: list[dict], incoming: dict) -> dict:
    cfg = validate_rules(incoming)
    by_id = {r["employee_id"]: r for r in records}
    children = defaultdict(list)
    for r in records:
        children[r["manager_id"]].append(r["employee_id"])
    # Enterprise positions are constructed before population or display filters.
    layers, root, order = {}, {}, []
    queue = deque((i, 1, i) for i, r in by_id.items() if not r["manager_id"])
    queue.extend((i, None, "External: " + r["manager_id"]) for i, r in by_id.items() if r["manager_id"] and r["manager_id"] not in by_id)
    while queue:
        i, layer, top = queue.popleft()
        if i in layers:
            raise ValueError("Invalid hierarchy: revisit data preparation.")
        layers[i], root[i] = layer, top
        order.append(i)
        queue.extend((c, layer + 1 if layer is not None else None, top) for c in children[i])
    included = [r for r in records if r["status"] in cfg["statuses"] and (cfg["include_contractors"] or r["employment_type"] != "Contract")]
    population = {r["employee_id"] for r in included}
    counts, weighted = Counter(), defaultdict(list)
    for r in included:
        if r["manager_id"] in population:
            counts[r["manager_id"]] += 1
            weighted[r["manager_id"]].append(r["fte"])
    managers = set(counts)
    depth, subcount = {}, {i: int(i in population) for i in by_id}
    for i in order:
        m = by_id[i]["manager_id"]
        depth[i] = depth.get(m, 0) + int(i in managers) if layers[i] is not None else None
    for i in reversed(order):
        m = by_id[i]["manager_id"]
        if m in subcount:
            subcount[m] += subcount[i]
    annotated = []
    gaps = []
    for r in included:
        i, m = r["employee_id"], r["manager_id"]
        gap = bool(m and m not in population)
        if gap:
            gaps.append({"employee_id": i, "manager_id": m, "reason": "Manager excluded from population" if m in by_id else "External manager"})
        vals = weighted.get(i, [])
        annotated.append(r | {"structural_role": "Manager" if i in managers else "Individual contributor", "direct_reports": counts[i],
                              "direct_report_fte": (sum(vals) if all(v is not None for v in vals) else None),
                              "layer": layers.get(i), "management_depth": depth.get(i), "root_id": root.get(i, "External / unresolved"),
                              "subtree_headcount": subcount[i], "population_manager_gap": gap,
                              "cross_department": bool(m in by_id and r["department"] != by_id[m]["department"])})
    shown = [r for r in annotated if all(not values or r[field] in values for field, values in cfg["filters"].items())]
    mgr = [r for r in shown if r["structural_role"] == "Manager"]
    ics = [r for r in shown if r["structural_role"] != "Manager"]
    spans = [r["direct_reports"] for r in mgr]
    known_layers = [r["layer"] for r in shown if r["layer"] is not None]
    known_depths = [r["management_depth"] for r in shown if r["management_depth"] is not None]
    n, nm, ni = len(shown), len(mgr), len(ics)
    manager_units = nm if cfg["basis"] == "Headcount" else total_fte(mgr)
    ic_units = ni if cfg["basis"] == "Headcount" else total_fte(ics)
    units = n if cfg["basis"] == "Headcount" else total_fte(shown)
    metrics = []

    def add(name, definition, methodology, value, output=None, numerator=None, denominator=None, unit=""):
        metrics.append({"metric_name": name, "definition": definition, "calculation_methodology": methodology, "calculation_output": output if output is not None else display(value), "value": value, "numerator": numerator, "denominator": denominator, "unit": unit})

    add("Headcount", "Distinct included employees in the displayed scope.", f"Count unique employee IDs after population and display filters: {n}.", n, str(n), unit="employees")
    fte = total_fte(shown)
    add("Total FTE", "Sum of employee full-time equivalent values.", "Sum FTE in displayed scope. Return N/A if any included FTE is missing.", fte, unit="FTE")
    add("People managers", "Included employees with at least one direct report in the analysis population.", "Count structural managers; job titles and management labels do not determine status.", nm, str(nm), unit="managers")
    add("Individual contributors", "Included employees with no direct reports in the analysis population.", f"Displayed headcount − displayed structural managers = {n} − {nm}.", ni, str(ni), unit="employees")
    add("Average span of control", "Mean direct-report headcount of displayed structural managers.", f"Sum full-population direct reports of displayed managers / displayed managers = {sum(spans)} / {nm}.", safe_ratio(sum(spans), nm), numerator=sum(spans), denominator=nm, unit="reports per manager")
    add("Median span of control", "Middle direct-report count of displayed structural managers.", f"Median of {nm} manager-level spans, excluding zero-report employees.", statistics.median(spans) if spans else None, unit="reports")
    add("Minimum span of control", "Smallest direct-report count among displayed structural managers.", "Minimum of positive manager-level direct-report counts.", min(spans) if spans else None, unit="reports")
    add("Maximum span of control", "Largest direct-report count among displayed structural managers.", "Maximum of manager-level direct-report counts.", max(spans) if spans else None, unit="reports")
    wf = [r["direct_report_fte"] for r in mgr]
    sum_wf = sum(wf) if all(v is not None for v in wf) else None
    add("Average FTE-weighted span", "Average sum of direct-report FTE per displayed structural manager.", f"Sum direct-report FTE / number of displayed managers ({nm}); complete direct-report FTE required.", safe_ratio(sum_wf, nm), numerator=sum_wf, denominator=nm, unit="report FTE per manager")
    complete_hierarchy = len(known_layers) == n
    add("Maximum organizational layer", "Deepest displayed employee's enterprise reporting position; root is layer 1.", "Build layers on the complete approved census before filters; maximum of displayed employee layers. N/A if any chain has an external boundary.", max(known_layers) if known_layers and complete_hierarchy else None, unit="layers")
    add("Median organizational layer", "Median enterprise layer of displayed employees.", "Median employee-level enterprise layer, preserving original numbering after filters.", statistics.median(known_layers) if known_layers and complete_hierarchy else None, unit="layers")
    add("Maximum management-layer depth", "Most population structural managers on a displayed employee's full reporting path, including that employee if a manager.", "Count population structural managers along complete enterprise paths, then take the maximum. Excluded-manager gaps are reported separately.", max(known_depths) if known_depths and complete_hierarchy else None, unit="management layers")
    basis = cfg["basis"]
    add("IC-to-manager ratio", f"Individual-contributor {basis.lower()} per manager {basis.lower()}.", f"IC {basis} / manager {basis} = {display(ic_units)} / {display(manager_units)}. Zero denominator returns N/A.", safe_ratio(ic_units, manager_units), numerator=ic_units, denominator=manager_units, unit=f"IC / manager ({basis})")
    add("Manager-to-IC ratio", f"Manager {basis.lower()} per individual-contributor {basis.lower()}.", f"Manager {basis} / IC {basis} = {display(manager_units)} / {display(ic_units)}. Zero denominator returns N/A.", safe_ratio(manager_units, ic_units), numerator=manager_units, denominator=ic_units, unit=f"manager / IC ({basis})")
    pct = safe_ratio(manager_units, units)
    add("Manager percentage", f"Manager share of displayed {basis.lower()}.", f"Manager {basis} / total {basis} × 100 = {display(manager_units)} / {display(units)} × 100.", pct, display(100 * pct) + "%" if pct is not None else "N/A", manager_units, units, "%")
    pct_ic = safe_ratio(ic_units, units)
    add("IC percentage", f"Individual-contributor share of displayed {basis.lower()}.", f"IC {basis} / total {basis} × 100 = {display(ic_units)} / {display(units)} × 100.", pct_ic, display(100 * pct_ic) + "%" if pct_ic is not None else "N/A", ic_units, units, "%")
    add("Cross-department reporting links", "Displayed employees whose internal manager belongs to another department.", "Compare employee and manager departments in the approved structure, including managers outside the display filter.", sum(r["cross_department"] for r in shown), unit="links")
    add("Population manager gaps", "Displayed employees whose manager is absent from the analysis population.", "Count nonblank manager IDs missing from the population; retain enterprise chains without reconnecting reports.", sum(r["population_manager_gap"] for r in shown), unit="employees")
    groups = defaultdict(list)
    dims = cfg["group_by"]
    for r in shown:
        groups[tuple(r[d] for d in dims)].append(r)
    group_metrics = []
    group_inputs = [("Enterprise / current view", shown, {})]
    for values, members in sorted(groups.items()):
        labels = dict(zip(dims, values))
        if dims:
            group_inputs.append((" / ".join(values), members, labels))
            gm = [r for r in members if r["structural_role"] == "Manager"]
            gi = [r for r in members if r["structural_role"] != "Manager"]
            a = len(gi) if basis == "Headcount" else total_fte(gi)
            b = len(gm) if basis == "Headcount" else total_fte(gm)
            group_metrics.append(labels | {"headcount": len(members), "fte": total_fte(members), "managers": len(gm), "ics": len(gi), "span_numerator": sum(r["direct_reports"] for r in gm), "span_denominator": len(gm), "average_span": safe_ratio(sum(r["direct_reports"] for r in gm), len(gm)), "median_span": statistics.median([r["direct_reports"] for r in gm]) if gm else None, "maximum_layer": max((r["layer"] for r in members), default=None) if all(r["layer"] is not None for r in members) else None, "ic_numerator": a, "manager_denominator": b, "ic_manager_ratio": safe_ratio(a, b), "unclassified_roles": sum(r["role_category"] == "Unclassified" for r in members)})
    custom = None
    if cfg["custom_numerator"] or cfg["custom_denominator"]:
        if not cfg["custom_numerator"] or not cfg["custom_denominator"]:
            raise ValueError("Choose at least one numerator and denominator functional role category.")
        available = {r["role_category"] for r in included} - {"Unclassified"}
        if (set(cfg["custom_numerator"]) | set(cfg["custom_denominator"])) - available:
            raise ValueError("Custom role ratio contains unknown or Unclassified categories. Correct the role mapping first.")
        nr = [r for r in shown if r["role_category"] in cfg["custom_numerator"]]
        dr = [r for r in shown if r["role_category"] in cfg["custom_denominator"]]
        a = len(nr) if basis == "Headcount" else total_fte(nr)
        b = len(dr) if basis == "Headcount" else total_fte(dr)
        value = safe_ratio(a, b)
        custom = {"numerator": a, "denominator": b, "value": value, "unclassified": sum(r["role_category"] == "Unclassified" for r in shown)}
        add("Custom functional role ratio", "Selected functional role categories in numerator divided by disjoint denominator categories.", f"{', '.join(cfg['custom_numerator'])} / {', '.join(cfg['custom_denominator'])} = {display(a)} / {display(b)} on {basis} basis.", value, numerator=a, denominator=b, unit=basis)
    findings = build_findings(shown, annotated, by_id, cfg, group_inputs, subcount, children)
    distributions = {"spans": [{"label": label, "count": sum(lo <= v <= hi for v in spans), "percentage": safe_ratio(sum(lo <= v <= hi for v in spans), nm)} for label, lo, hi in [("1–3", 1, 3), ("4–6", 4, 6), ("7–9", 7, 9), ("10+", 10, 10**9)]],
                     "layers": [{"label": str(layer), "count": sum(r["layer"] == layer for r in shown), "managers": sum(r["layer"] == layer and r["structural_role"] == "Manager" for r in shown)} for layer in sorted(set(known_layers))],
                     "roles": [{"label": "People managers", "count": nm}, {"label": "Individual contributors", "count": ni}]}
    root_summary = []
    for rid in sorted({r["root_id"] for r in shown}):
        rr = [r for r in shown if r["root_id"] == rid]
        root_summary.append({"root_id": rid, "headcount": len(rr), "max_layer": max((r["layer"] for r in rr if r["layer"] is not None), default=None), "max_management_depth": max((r["management_depth"] for r in rr if r["management_depth"] is not None), default=None)})
    return {"config": cfg, "metrics": metrics, "groups": group_metrics, "employees": shown, "managers": mgr, "findings": findings, "distributions": distributions,
            "hierarchies": root_summary, "custom_ratio": custom, "gaps": gaps,
            "population": {"approved_records": len(records), "included": len(included), "excluded_by_population": len(records)-len(included), "displayed": n, "excluded_by_display": len(included)-n},
            "available_values": {f: sorted({r[f] for r in records}) for f in DIMENSIONS + ["status"]},
            "notes": ["Enterprise layers use the complete approved hierarchy. Structural manager status and direct spans use the selected population. Display filters retain each manager's full population span.", "A manager with no selected direct reports is a structural IC in this run, even if the source label says Manager. No functional role is inferred from a management label.", "FTE-based ratio screens use local assumptions; published headcount benchmarks are shown as context only."]}


def recommendation_options(category: str, context: str) -> list[dict]:
    # Ordered decision partition: headcount changes > role mix changes > reporting changes > none.
    # This makes the options mutually exclusive and collectively exhaustive at decision level.
    text = {
        "Narrow span": [
            ("Retain structure", "Keep headcount, manager/IC role counts, and reporting lines. Validate specialist workload, document any justified exception, and clarify decision rights.", "Preserves coaching and specialist expertise; low disruption.", "Leaves the measured narrow span unchanged.", 2, "Use when workload, risk, or a player/coach role justifies a small team."),
            ("Change reporting only", "Keep total headcount and manager/IC role counts. Rebalance appropriate direct reports among existing managers without leaving a manager with zero reports.", "Can improve span balance without changing staffing levels.", "Requires compatible work; another manager's span or team continuity may worsen.", 1, "Review first because the measured issue is reporting allocation; pilot only after checking work compatibility and capacity."),
            ("Change role mix at fixed headcount", "Keep total headcount but redesign a management role as a specialist IC role and reassign its reports where capacity supports it.", "Adds delivery capacity and may remove duplicated supervision.", "Changes responsibilities and careers; remaining managers need sufficient coaching capacity.", 3, "Assess after allocation and workload review establish that a separate supervisory role is unnecessary."),
            ("Change total headcount", "Evaluate demand-supported hiring, planned attrition, or another staffing change through a separate workforce plan.", "Can address verified capacity gaps or sustained surplus.", "Highest cost or disruption; demand, cost, and service evidence are absent from this census.", 4, "Last to assess because the census cannot establish demand, feasibility, or savings."),
        ],
        "Management layers": [
            ("Retain structure", "Keep headcount, role counts, and reporting lines. Delegate decision rights and reduce approval steps while preserving justified accountability.", "Low disruption; may shorten decisions without a redesign.", "Management-layer count remains unchanged.", 1, "Start with decision mapping because a long reporting path alone does not prove slow or duplicated decisions."),
            ("Change reporting only", "Keep headcount and manager/IC counts, but redesign reporting paths to reduce depth; retain at least one report per existing structural manager.", "May shorten the longest paths without changing staffing.", "Can widen spans or create inconsistent ownership across teams.", 2, "Pilot a shorter path after checking the spans and accountability of receiving managers."),
            ("Change role mix at fixed headcount", "Keep headcount but convert a demonstrably redundant intermediate management responsibility into an expert delivery role.", "Can reduce managerial depth while preserving expertise.", "Requires role redesign, suitable IC work, and reassignment of decision authority.", 3, "Use when a distinct management contribution cannot be demonstrated after decision-rights review."),
            ("Change total headcount", "Evaluate a demand-based staffing plan that changes the total number of positions, with separate service and cost analysis.", "May simplify a verified excess staffing structure.", "Service, transition, and people risks; no confirmed savings can be calculated here.", 4, "Requires evidence outside the census and follows lower-disruption options."),
        ],
        "Role ratio": [
            ("Retain structure", "Keep headcount, manager/IC counts, and reporting lines. Validate workload, management duties, and whether the reference population is comparable; record any exception.", "Preserves capability and avoids acting on a mismatched reference.", "Does not change the measured IC-to-manager ratio.", 1, "Validate first because the ratio is context-sensitive and structural roles differ from job-title classifications."),
            ("Change reporting only", "Keep headcount and structural manager/IC counts while redistributing work and direct reports across existing managers.", "May improve workload balance without staffing changes.", "The IC-to-manager ratio is mathematically unchanged; this only addresses workload allocation.", 3, "Use only if workload imbalance is confirmed; it cannot close the ratio gap by itself."),
            ("Change role mix at fixed headcount", "Keep total headcount but redeploy suitable management capacity into IC work for a low ratio, or IC capacity into management for a high ratio.", "Directly changes the role ratio without expanding or reducing total staffing.", "Requires proven work demand, skills fit, and sufficient capacity in the receiving roles.", 2, "Most direct structural lever after contextual validation because it changes the numerator and denominator."),
            ("Change total headcount", "Evaluate a staffing plan that changes IC and/or manager headcount through demand-supported hiring or planned attrition.", "Can address a verified staffing shortfall or surplus.", "Needs demand, budget, and service information; the census alone cannot justify it.", 4, "Assess after workload and redeployment options because implementation evidence is missing."),
        ],
    }
    return [{"option": a, "description": b + " Context: " + context, "pros": c, "cons": d, "priority_rank": rank, "prioritization_rationale": why} for a, b, c, d, rank, why in text[category]]


def build_findings(shown, annotated, by_id, cfg, group_inputs, subcount, children):
    findings = []
    n = len(annotated)
    rows_by_id = {r["employee_id"]: r for r in annotated}
    def applicable(dept):
        return cfg | cfg["department_overrides"].get(dept, {})

    def add(category, subject, observed, screen, deviation, relative, affected, evidence, context, source_key, rules):
        severity = min(1.0, max(0.0, relative))
        coverage = min(1.0, affected / n) if n else 0
        w = cfg["severity_weight"]
        score = round(100 * (w * severity + (1-w) * coverage), 1)
        priority = "High" if score >= cfg["high_priority"] else "Medium" if score >= cfg["medium_priority"] else "Low"
        finding_id = hashlib.sha256(encode([category, subject, cfg["filters"], cfg["group_by"]]).encode()).hexdigest()[:12]
        findings.append({"finding_id": finding_id, "category": category, "subject": subject,
                         "observed_metric": observed, "configured_benchmark_range": screen,
                         "referenced_benchmark_range": SOURCES[source_key]["range"], "benchmark_secondary_source": SOURCES[source_key]["source"],
                         "benchmark_url": SOURCES[source_key]["url"], "benchmark_caveat": SOURCES[source_key]["caveat"],
                         "deviation": deviation, "relative_deviation": relative, "affected_headcount": affected, "evidence": evidence,
                         "insight": context, "interpretation": "Potential design opportunity. Confirm workload, work complexity, risk, and team maturity before selecting an intervention.",
                         "score": score, "priority": priority,
                         "priority_rationale": f"100 × ({w:.2f} × capped relative deviation {severity:.3f} + {1-w:.2f} × affected population share {coverage:.3f}) = {score}. High ≥{cfg['high_priority']}; Medium ≥{cfg['medium_priority']}. Coverage uses {n} population employees before display filters. Feasibility is assessed separately.",
                         "options": recommendation_options(category, context), "applicable_rules": rules})

    for r in shown:
        if r["structural_role"] != "Manager":
            continue
        rules = applicable(r["department"])
        if r["employee_id"] in cfg["exempt_manager_ids"] or rules.get("exempt"):
            continue
        actual = r["direct_reports"]
        if actual < rules["min_span"]:
            gap = rules["min_span"] - actual
            context = f"{r['name']} ({r['employee_id']}), {r['job_title']}, has {actual} direct report(s), {gap} below the configured minimum {rules['min_span']}. The population subtree including this manager contains {r['subtree_headcount']} employees."
            add("Narrow span", r["employee_id"], actual, f"≥{rules['min_span']} direct reports (local screen)", gap, gap / rules["min_span"], r["subtree_headcount"], [r["employee_id"]], context, "span", {"min_span": rules["min_span"]})
    # One layer finding per root, with each employee endpoint represented once.
    per_root = defaultdict(list)
    for r in shown:
        rules = applicable(r["department"])
        if rules.get("exempt") or r["management_depth"] is None:
            continue
        if r["management_depth"] > rules["max_management_layers"]:
            per_root[r["root_id"]].append(r)
    for rid, members in sorted(per_root.items()):
        worst = max(members, key=lambda r: r["management_depth"]-applicable(r["department"])["max_management_layers"])
        limit = applicable(worst["department"])["max_management_layers"]
        actual = worst["management_depth"]
        # The evidence is the deepest path, built only when needed, never a new/reconnected hierarchy.
        path, current = [], worst["employee_id"]
        while current in by_id:
            path.append(current)
            current = by_id[current]["manager_id"]
        context = f"Hierarchy {rid} reaches {actual} population management layers on the path to {worst['employee_id']}, {actual-limit} above the local limit {limit}; {len(members)} displayed employees exceed their applicable limits."
        add("Management layers", rid, actual, f"1–{limit} management layers (local screen)", actual-limit, (actual-limit)/limit, len(members), list(reversed(path)), context, "layers", {"max_management_layers": limit})
    for label, members, dims in group_inputs:
        if len(members) < cfg["min_group_size"]:
            continue
        dept = dims.get("department", "")
        rules = applicable(dept)
        if rules.get("exempt"):
            continue
        gm = [r for r in members if r["structural_role"] == "Manager"]
        gi = [r for r in members if r["structural_role"] != "Manager"]
        a = len(gi) if cfg["basis"] == "Headcount" else total_fte(gi)
        b = len(gm) if cfg["basis"] == "Headcount" else total_fte(gm)
        ratio = safe_ratio(a, b)
        if ratio is None:
            continue
        low, high = rules["ratio_min"], rules["ratio_max"]
        if not low <= ratio <= high:
            target = low if ratio < low else high
            gap = abs(ratio - target)
            relative = safe_ratio(gap, target) if target else 1.0
            context = f"{label} has {len(gi)} structural ICs and {len(gm)} structural managers. The {cfg['basis']} ratio is {display(a)} / {display(b)} = {display(ratio)} ICs per manager, outside the configured {low:g}–{high:g} range."
            add("Role ratio", label, ratio, f"{low:g}–{high:g} ICs / manager ({cfg['basis']}; local screen)", gap, relative, len(members), [r["employee_id"] for r in members], context, "ratio", {"ratio_min": low, "ratio_max": high, "numerator": a, "denominator": b, "basis": cfg["basis"]})
    return sorted(findings, key=lambda r: (-r["score"], r["category"], r["subject"]))


def get_run(run_id):
    with db() as con:
        row = con.execute("SELECT * FROM runs WHERE id=?", (run_id,)).fetchone()
        reviews = con.execute("SELECT finding_id,body FROM reviews WHERE run_id=?", (run_id,)).fetchall()
    if row is None:
        raise HTTPException(404, "Analysis not found. Run the metrics calculation first.")
    result = json.loads(row["result"])
    review_map = {r["finding_id"]: json.loads(r["body"]) for r in reviews}
    for f in result["findings"]:
        f["review"] = review_map.get(f["finding_id"], {"status": "Not reviewed", "owner": "", "review_date": "", "comment": "", "priority_override": "", "selected_option": ""})
    return {"id": row["id"], "dataset_id": row["dataset_id"], "created": row["created"], "result": result}


def csv_bytes(rows):
    out = io.StringIO(newline="")
    if rows:
        fields = list(dict.fromkeys(k for r in rows for k in r))
        writer = csv.DictWriter(out, fieldnames=fields)
        writer.writeheader()
        for r in rows:
            values = {}
            for k in fields:
                value = r.get(k, "")
                if isinstance(value, (list, dict)):
                    value = encode(value)
                # Spreadsheet-safe CSV export. Exact raw values remain in the audit JSON.
                if isinstance(value, str) and value.startswith(("=", "+", "-", "@", "\t", "\r")):
                    value = "'" + value
                values[k] = value
            writer.writerow(values)
    return ("\ufeff" + out.getvalue()).encode("utf-8")


def xlsx_bytes(sheets):
    """Runtime report export for this Python app; strings are never Excel formulas."""
    wb = Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name[:31])
        ws.sheet_view.showGridLines = False
        if not rows:
            rows = [{"Result": "No rows in this scope"}]
        fields = list(dict.fromkeys(k for r in rows for k in r))
        ws.append(fields)
        for r in rows:
            ws.append([encode(r[k]) if isinstance(r.get(k), (dict, list)) else r.get(k) for k in fields])
        for row in ws:
            for cell in row:
                if isinstance(cell.value, str):
                    cell.data_type = "s"
                cell.font = Font(name="Calibri", size=10)
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        for cell in ws[1]:
            cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="233B50")
        for idx, field in enumerate(fields, 1):
            from openpyxl.utils import get_column_letter
            ws.column_dimensions[get_column_letter(idx)].width = min(62, max(18, len(field) + 2))
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


app = FastAPI(title="Workforce Census", docs_url=None, redoc_url=None)


@app.middleware("http")
async def local_access(request: Request, call_next):
    # Loopback binding plus host/origin validation prevent accidental LAN access and DNS rebinding.
    host = request.headers.get("host", "").split(":")[0].lower()
    if host not in ("127.0.0.1", "localhost", "testserver"):
        return Response("Open this app using http://127.0.0.1:8000", status_code=403)
    if request.method not in ("GET", "HEAD", "OPTIONS"):
        origin = request.headers.get("origin")
        if origin and origin not in (f"http://{request.headers.get('host')}", f"https://{request.headers.get('host')}"):
            return Response("Open the app locally before changing data.", status_code=403)
    try:
        response = await call_next(request)
    except ValueError as exc:
        from fastapi.responses import JSONResponse
        response = JSONResponse({"detail": str(exc)}, status_code=400)
    response.headers["Cache-Control"] = "no-store"
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["Referrer-Policy"] = "no-referrer"
    response.headers["Content-Security-Policy"] = "default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; connect-src 'self'; img-src 'self' data:; frame-ancestors 'none'; base-uri 'none'"
    return response


@app.get("/", response_class=HTMLResponse)
def index():
    return HTML


@app.get("/api/state")
def state():
    with db() as con:
        datasets = [dict(r) for r in con.execute("SELECT id,parent_id,version,name,size,sheet,created,approved FROM datasets ORDER BY created DESC,rowid DESC")]
        runs = [dict(r) for r in con.execute("SELECT id,dataset_id,created,config FROM runs ORDER BY created DESC,rowid DESC")]
        profiles = [dict(r) for r in con.execute("SELECT * FROM profiles ORDER BY name")]
    return {"datasets": datasets, "runs": runs, "profiles": profiles, "fields": {k: {"label": v[0], "required": v[1]} for k, v in FIELDS.items()}, "default_rules": DEFAULT_RULES, "sources": SOURCES, "sample_available": SAMPLE.is_file()}


@app.post("/api/upload")
async def upload(request: Request, name: str, sheet: str = ""):
    chunks, size = [], 0
    async for chunk in request.stream():
        size += len(chunk)
        if size > MAX_BYTES:
            raise HTTPException(413, "File exceeds 25 MB. Upload a smaller census.")
        chunks.append(chunk)
    try:
        return dataset_view(new_dataset(b"".join(chunks), name, sheet))
    except ValueError:
        raise
    except Exception as exc:
        raise HTTPException(400, "Unable to read the census. Check the format and save a fresh .xlsx or UTF-8 CSV.") from exc


@app.post("/api/sample")
def sample():
    if not SAMPLE.is_file():
        raise HTTPException(404, "Place the attached census in the data folder, or upload it using Choose file.")
    return dataset_view(new_dataset(SAMPLE.read_bytes(), SAMPLE.name))


@app.get("/api/dataset/{dataset_id}")
def dataset(dataset_id: str):
    return dataset_view(get_dataset(dataset_id))


@app.post("/api/dataset/{dataset_id}/validate")
def revalidate(dataset_id: str, payload: dict):
    d = get_dataset(dataset_id)
    if d["approved"]:
        d["parent_id"] = d["id"]
        d["id"] = uuid.uuid4().hex
        d["version"] += 1
        d["created"], d["approved"] = now(), 0
    b = d["body"]
    mapping = payload.get("mapping", b["mapping"])
    for f, (_, required, _) in FIELDS.items():
        if required and not mapping.get(f):
            raise ValueError(f"Map the mandatory {FIELDS[f][0]} column before processing.")
        if mapping.get(f) and mapping[f] not in b["headers"]:
            raise ValueError(f"Select a source column listed in this file for {FIELDS[f][0]}.")
    config = payload.get("config", b["config"])
    if not isinstance(config, dict) or not isinstance(config.get("classifications", {}), dict):
        raise ValueError("Classification rules must be a JSON object keyed by field name.")
    classifications = config.get("classifications", {})
    if set(classifications) - set(DIMENSIONS + ["job_title", "role_category_by_department"]):
        raise ValueError("Use supported organizational field names in classification rules.")
    if any(not isinstance(v, dict) or any(not isinstance(a, str) or not isinstance(z, str) for a, z in v.items()) for v in classifications.values()):
        raise ValueError('Use text-to-text classification mappings, for example {"department":{"HR":"Human Resources"}}.')
    if not isinstance(config.get("max_fte"), (float, int)) or not 0 < config["max_fte"] <= 10:
        raise ValueError("Maximum acceptable FTE must be greater than 0 and at most 10.")
    overrides = payload.get("overrides", b["overrides"])
    exclusions = payload.get("exclusions", b["exclusions"])
    if any(not isinstance(i, int) or i < 1 or i > len(b["raw_rows"]) for i in exclusions):
        raise ValueError("Excluded row numbers must refer to uploaded data rows, starting at 1.")
    for label, old, new in [("mapping", b["mapping"], mapping), ("config", b["config"], config), ("overrides", b["overrides"], overrides), ("exclusions", b["exclusions"], exclusions)]:
        if old != new:
            b["audit"].append({"timestamp": now(), "type": label, "original": old, "updated": new})
    b.update({"mapping": mapping, "config": config, "overrides": overrides, "exclusions": exclusions})
    b.update(standardize(b["raw_rows"], mapping, config, overrides, exclusions))
    save_dataset(d)
    return dataset_view(d)


@app.post("/api/dataset/{dataset_id}/approve")
def approve(dataset_id: str, payload: dict):
    d = get_dataset(dataset_id)
    b = d["body"]
    if b["quality"]["blocking"]:
        raise ValueError("Resolve or explicitly exclude all blocking errors, then validate again.")
    if any(required and not b["mapping"].get(f) for f, (_, required, _) in FIELDS.items()):
        raise ValueError("Complete all mandatory field mappings before approval.")
    if b["quality"]["warnings"] and not payload.get("acknowledge_warnings"):
        raise ValueError("Acknowledge the remaining warnings before approving this dataset.")
    if not payload.get("confirm_roots"):
        raise ValueError("Confirm the listed top-level and external reporting relationships before approval.")
    d["approved"] = 1
    b["approval"] = {"timestamp": now(), "warnings_acknowledged": bool(payload.get("acknowledge_warnings")), "roots_confirmed": True}
    save_dataset(d)
    return dataset_view(d)


@app.delete("/api/dataset/{dataset_id}")
def delete_dataset(dataset_id: str):
    get_dataset(dataset_id)
    with db() as con:
        con.execute("DELETE FROM datasets WHERE id=?", (dataset_id,))
    return {"deleted": dataset_id}


@app.post("/api/analyze/{dataset_id}")
def analyze(dataset_id: str, payload: dict):
    d = get_dataset(dataset_id)
    if not d["approved"]:
        raise ValueError("Approve the validated dataset in Prepare data before calculating metrics.")
    result = compute(d["body"]["records"], payload)
    rid = uuid.uuid4().hex
    result["dataset"] = {"id": d["id"], "version": d["version"], "name": d["name"], "reporting_date": d["body"]["records"][0]["reporting_date"]}
    with db() as con:
        con.execute("INSERT INTO runs VALUES (?,?,?,?,?)", (rid, dataset_id, now(), encode(result["config"]), encode(result)))
    return get_run(rid)


@app.get("/api/run/{run_id}")
def run(run_id: str):
    return get_run(run_id)


@app.post("/api/run/{run_id}/review/{finding_id}")
def review(run_id: str, finding_id: str, payload: dict):
    r = get_run(run_id)
    finding = next((f for f in r["result"]["findings"] if f["finding_id"] == finding_id), None)
    if not finding:
        raise HTTPException(404, "Finding not present in this analysis run.")
    if payload.get("status") not in ("Not reviewed", "Under review", "Accepted", "Rejected"):
        raise ValueError("Choose a supported review status.")
    if payload.get("priority_override", "") not in ("", "High", "Medium", "Low"):
        raise ValueError("Choose High, Medium, Low, or calculated priority.")
    if payload.get("selected_option", "") not in ("", *[x["option"] for x in finding["options"]]):
        raise ValueError("Choose one of the four decision options.")
    if payload.get("review_date"):
        try:
            date.fromisoformat(payload["review_date"])
        except ValueError as exc:
            raise ValueError("Use a valid YYYY-MM-DD review date.") from exc
    clean = {k: str(payload.get(k, ""))[:5000] for k in ("status", "owner", "review_date", "comment", "priority_override", "selected_option")}
    clean["updated"] = now()
    with db() as con:
        con.execute("INSERT OR REPLACE INTO reviews VALUES (?,?,?)", (run_id, finding_id, encode(clean)))
    return clean


@app.post("/api/profile")
def save_profile(payload: dict):
    name = tidy(payload.get("name"))
    if not name or len(name) > 100:
        raise ValueError("Give this profile a name of 1–100 characters.")
    with db() as con:
        con.execute("INSERT OR REPLACE INTO profiles VALUES (?,?)", (name, encode(payload.get("body", {}))))
    return {"saved": name}


def download(content, filename, mime):
    return Response(content, media_type=mime, headers={"Content-Disposition": f'attachment; filename="{filename}"'})


@app.get("/api/export/dataset/{dataset_id}/{kind}")
def export_dataset(dataset_id: str, kind: str):
    d = get_dataset(dataset_id)
    b = d["body"]
    if kind == "raw":
        return download(d["original"], "original_census" + Path(d["name"]).suffix.lower(), "application/octet-stream")
    if kind == "exceptions":
        return download(csv_bytes(b["issues"]), "data_quality_exceptions.csv", "text/csv")
    if kind == "audit":
        return download(encode({"dataset_id": d["id"], "version": d["version"], "raw_rows": b["raw_rows"], "mapping": b["mapping"], "configuration": b["config"], "overrides": b["overrides"], "excluded_rows": b["exclusions"], "transformations": b["transformations"], "change_history": b["audit"], "reconciliation": b["reconciliation"]}).encode(), "data_preparation_audit.json", "application/json")
    if not d["approved"]:
        raise ValueError("Approve the dataset before downloading the analysis-ready output.")
    if kind == "csv":
        return download(csv_bytes(b["records"]), "standardized_census.csv", "text/csv")
    if kind == "xlsx":
        return download(xlsx_bytes({"Standardized census": b["records"], "Data quality": b["issues"], "Reconciliation": [b["reconciliation"]], "Transformations": b["transformations"]}), "standardized_census.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    raise HTTPException(404, "Unknown export format.")


@app.get("/api/export/run/{run_id}/{kind}")
def export_run(run_id: str, kind: str, finding_ids: str = ""):
    r = get_run(run_id)
    a = r["result"]
    selected = set(filter(None, finding_ids.split(",")))
    findings = [f for f in a["findings"] if not selected or f["finding_id"] in selected]
    if selected - {f["finding_id"] for f in a["findings"]}:
        raise ValueError("One or more selected findings do not belong to this analysis.")
    metadata = {"run_id": r["id"], "analysis_date_utc": r["created"], "dataset_id": r["dataset_id"], "dataset_version": a["dataset"]["version"], "reporting_date": a["dataset"]["reporting_date"], "population_definition": encode(a["config"]), **a["population"]}
    if kind == "json":
        return download(encode(r).encode(), "workforce_analysis.json", "application/json")
    if kind == "metrics":
        return download(csv_bytes(a["metrics"]), "workforce_metrics.csv", "text/csv")
    if kind == "xlsx":
        options = [{"finding_id": f["finding_id"], **option} for f in findings for option in f["options"]]
        actions = [{"finding_id": f["finding_id"], "category": f["category"], "subject": f["subject"], "calculated_priority": f["priority"], **f["review"]} for f in findings]
        flat = [{k: v for k, v in f.items() if k not in ("options", "review")} for f in findings]
        sheets = {"Summary": [metadata] + [{"metric_name": m["metric_name"], "output": m["calculation_output"], "unit": m["unit"]} for m in a["metrics"]], "Dimension summary": a["groups"], "Manager spans": a["managers"], "Employee layers": a["employees"], "Hierarchies": a["hierarchies"], "Metric definitions": a["metrics"], "Findings": flat, "MECE options": options, "Action tracker": actions, "Benchmarks": [{"category": k, **v} for k, v in SOURCES.items()], "Configuration": [{"setting": k, "value": v} for k, v in a["config"].items()]}
        return download(xlsx_bytes(sheets), "workforce_analysis.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    raise HTTPException(404, "Unknown export format.")


HTML = r'''<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Workforce Census</title>
<style>
:root{--ink:#193449;--muted:#526879;--line:#dce4e9;--teal:#007d7a;--pale:#edf7f6;--bg:#f4f7f9;--amber:#966514}*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.55 system-ui,-apple-system,Segoe UI,sans-serif}header{background:white;border-bottom:1px solid var(--line);padding:22px max(24px,calc((100vw - 1280px)/2));display:flex;align-items:center;justify-content:space-between;gap:20px}h1{font-size:23px;margin:0;font-weight:650;letter-spacing:-.5px}h2{font-size:22px;margin:0 0 8px}h3{font-size:17px;margin:0 0 10px}p{margin:8px 0 14px}.eyebrow{font-size:11px;font-weight:700;letter-spacing:1.6px;color:var(--teal);text-transform:uppercase}.muted,small{color:var(--muted)}main{max-width:1328px;margin:auto;padding:24px}.nav{display:flex;gap:6px;padding:5px;background:#e6edf1;border-radius:10px;margin:0 0 24px;width:max-content;max-width:100%}.nav button{border:0;background:transparent;color:var(--muted);padding:11px 22px}.nav button.active{background:white;color:var(--ink);box-shadow:0 1px 5px #1232}.panel{background:white;border:1px solid var(--line);border-radius:12px;padding:23px;margin-bottom:18px}button,.button{border-radius:7px;border:1px solid var(--line);background:white;padding:9px 14px;color:var(--ink);cursor:pointer;font:inherit;text-decoration:none;display:inline-block}button:hover,.button:hover{border-color:var(--teal)}button.primary{background:var(--teal);color:white;border-color:var(--teal)}button:disabled{opacity:.5;cursor:default}.row{display:flex;align-items:center;gap:12px;flex-wrap:wrap}.between{justify-content:space-between}.grid{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:14px}.grid.two{grid-template-columns:repeat(2,minmax(0,1fr))}.card{background:white;border:1px solid var(--line);border-radius:10px;padding:17px}.card .value{font-size:28px;font-weight:650;letter-spacing:-.7px}.card .label{font-size:12px;color:var(--muted);margin-bottom:8px}.tag{font-size:11px;padding:4px 8px;background:var(--pale);border-radius:5px;color:#006d69;font-weight:650}.tag.warn{background:#fff3db;color:#845608}.tag.high{background:#fbe9e8;color:#a03933}.alert{background:#fff7e7;border-left:3px solid #d3a44a;padding:12px 16px;border-radius:5px;margin:14px 0}.success{background:var(--pale);border-left:3px solid var(--teal)}.error{background:#fff0ee;border-color:#c26050;color:#8b3029}label{display:block;font-size:12px;font-weight:600;margin-bottom:5px}input,select,textarea{font:inherit;color:var(--ink);border:1px solid #c7d4dd;border-radius:6px;padding:8px 10px;background:white;max-width:100%}input[type=checkbox]{accent-color:var(--teal);margin:0 7px 0 0}input[type=number]{width:110px}input[type=search]{width:280px}textarea{width:100%;min-height:85px}select[multiple]{min-height:95px}details{border-top:1px solid var(--line);padding:13px 0}summary{cursor:pointer;font-weight:600}.table-wrap{overflow:auto;max-height:520px;border:1px solid var(--line);border-radius:7px;margin-top:12px}table{width:100%;border-collapse:collapse;font-size:12px}th,td{text-align:left;padding:12px 13px;vertical-align:top;border-bottom:1px solid #e7edf1;min-width:100px}th{background:#f1f5f7;position:sticky;top:0;font-weight:650;z-index:1}td.num{font-variant-numeric:tabular-nums}.metrics td:nth-child(2){min-width:220px}.metrics td:nth-child(3){min-width:300px}.metrics td:nth-child(4){font-weight:700;font-size:15px;min-width:140px}.mapping{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px;margin:15px 0}.mapping select{width:100%}.field{margin:10px 0}.bar-row{display:grid;grid-template-columns:50px 1fr 65px;gap:10px;align-items:center;margin:11px 0}.bar{height:13px;background:#eaf0f4;border-radius:4px;overflow:hidden}.bar span{display:block;background:var(--teal);height:100%;border-radius:4px}.split{display:grid;grid-template-columns:1fr 1fr 1fr;gap:15px}.finding{border:1px solid var(--line);border-radius:9px;margin-top:12px;padding:15px}.finding summary{display:flex;align-items:flex-start;gap:12px;justify-content:space-between}.finding h4{margin:12px 0 6px;font-size:13px}.bench{background:#f5f8fa;padding:13px;border-radius:6px;margin:12px 0}.option-table td{min-width:165px}.option-table td:nth-child(2){min-width:290px}.option-table td:last-child{min-width:230px}.link{color:var(--teal)}.checks{display:flex;gap:14px;flex-wrap:wrap}.checks label{font-size:13px;font-weight:400}.empty{padding:42px;text-align:center;color:var(--muted)}#message{position:sticky;top:10px;z-index:8}#message:empty{display:none}footer{padding:20px;color:var(--muted);font-size:12px;text-align:center}.subtle{font-size:12px}.hidden{display:none!important}.stale{background:#fff7e7;color:#845608;padding:7px 12px;border-radius:6px}.scope{font-size:12px;margin:8px 0 16px}.result-header{margin:24px 0 15px}.checklist label{margin:10px 0}a{color:#087a79}.compact input{width:100%}.nowrap{white-space:nowrap}.source-link{font-weight:500}.pager{padding:10px 0;display:flex;gap:10px;align-items:center}
@media(max-width:850px){.grid,.split{grid-template-columns:repeat(2,minmax(0,1fr))}.mapping{grid-template-columns:repeat(2,minmax(0,1fr))}.grid.two{grid-template-columns:1fr}.nav button{padding:10px}.panel{padding:17px}main{padding:15px}header{padding:16px}}@media(max-width:520px){.grid,.split,.mapping{grid-template-columns:1fr}.nav{width:100%;justify-content:space-between}.nav button{font-size:12px;padding:9px}header .muted{display:none}}
</style></head><body>
<header><div><div class="eyebrow">Workforce analytics</div><h1>Workforce Census</h1></div><div class="muted subtle">Local analysis · Transparent calculations</div></header>
<main><div id="message" role="status" aria-live="polite"></div><nav class="nav" aria-label="Workflow"><button id="nav-prepare" onclick="tab('prepare')" class="active">1. Prepare data</button><button id="nav-metrics" onclick="tab('metrics')">2. Metrics</button><button id="nav-insights" onclick="tab('insights')">3. Insights & recommendations</button></nav>
<section id="prepare"><div class="panel"><div class="row between"><div><h2>Prepare your census</h2><p class="muted">Upload, review the mappings, resolve exceptions, and approve one snapshot.</p></div><button id="sample" class="primary" onclick="loadSample()">Use attached census</button></div>
<div class="row"><input id="file" type="file" accept=".xlsx,.csv" aria-label="Upload census" onchange="uploadFile()"><select id="datasets" aria-label="Saved datasets" onchange="openDataset(this.value)"><option value="">Open a saved dataset</option></select><select id="sheets" class="hidden" aria-label="Worksheet" onchange="uploadFile(this.value)"></select></div><div id="datasetInfo" class="scope muted"></div></div><div id="prepContent"></div></section>
<section id="metrics" class="hidden"><div class="panel"><div class="row between"><div><h2>Workforce metrics</h2><p class="muted">Choose the population and compare organizational groups.</p></div><select id="runs" aria-label="Saved analyses" onchange="openRun(this.value)"><option value="">Open a saved analysis</option></select></div><div id="analysisControls"></div></div><div id="metricsContent"><div class="empty">Approve a dataset in Prepare data to begin.</div></div></section>
<section id="insights" class="hidden"><div class="panel"><h2>Insights & recommendations</h2><p class="muted">Review observed results, reference benchmarks, and four distinct decision options for each finding.</p><div id="ruleControls"></div></div><div id="insightsContent"><div class="empty">Calculate metrics to generate insights.</div></div></section>
<footer>Manager status comes from reporting relationships. Benchmarks are screening context; recommendations require workload and feasibility review.</footer></main>
<script>
'use strict';
let S={}, D=null, R=null, dirty=false, rules={}, selectedFindings=new Set(), currentFile=null;
const $=id=>document.getElementById(id), esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const fmt=v=>v===null||v===undefined?'N/A':typeof v==='number'?new Intl.NumberFormat('en-US',{maximumFractionDigits:2}).format(v):String(v);
function msg(text,error=false){$('message').innerHTML=text?`<div class="alert ${error?'error':'success'}">${esc(text)}</div>`:'';}
async function api(url,data,method='POST'){let options=data===undefined?{}:{method,headers:{'Content-Type':'application/json'},body:JSON.stringify(data)};let response=await fetch(url,options);let body=await response.json().catch(()=>({detail:'The operation failed. Restart the app and retry.'}));if(!response.ok)throw Error(body.detail||'Operation failed.');return body;}
async function action(fn){let buttons=[...document.querySelectorAll('button')];let disabled=buttons.map(b=>b.disabled);buttons.forEach(b=>b.disabled=true);msg('Processing…');try{await fn();}catch(e){msg(e.message,true);}finally{buttons.forEach((b,i)=>b.disabled=disabled[i]);}}
function tab(name){for(let n of ['prepare','metrics','insights']){$(n).classList.toggle('hidden',n!==name);$('nav-'+n).classList.toggle('active',n===name);}}
function link(url,text){return `<a href="${esc(url)}" target="_blank" rel="noopener noreferrer">${esc(text)}</a>`;}
function selectOptions(values,current,blank=true){return (blank?'<option value="">Not mapped</option>':'')+values.map(v=>`<option value="${esc(v)}" ${v===current?'selected':''}>${esc(v)}</option>`).join('');}
function table(rows,columns,cls=''){if(!rows.length)return '<p class="muted">No records in this scope.</p>';return `<div class="table-wrap"><table class="${cls}"><thead><tr>${columns.map(([k,l])=>`<th>${esc(l)}</th>`).join('')}</tr></thead><tbody>${rows.map(r=>`<tr>${columns.map(([k,l])=>`<td class="${typeof r[k]==='number'?'num':''}">${esc(Array.isArray(r[k])?r[k].join(' → '):fmt(r[k]))}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;}
function markDirty(){dirty=true; if(R){$('stale')?.classList.remove('hidden');$('insightsStale')?.classList.remove('hidden');} }
async function refreshState(){S=await api('/api/state');$('sample').classList.toggle('hidden',!S.sample_available);$('datasets').innerHTML='<option value="">Open a saved dataset</option>'+S.datasets.map(d=>`<option value="${d.id}" ${D?.id===d.id?'selected':''}>${esc(d.name)} · v${d.version} · ${d.approved?'Approved':'Draft'} · ${d.id.slice(0,6)}</option>`).join('');$('runs').innerHTML='<option value="">Open a saved analysis</option>'+S.runs.map(r=>`<option value="${r.id}" ${R?.id===r.id?'selected':''}>${esc(r.created.slice(0,19))} UTC · ${r.id.slice(0,6)}</option>`).join('');}
async function loadSample(){await action(async()=>{D=await api('/api/sample',{});currentFile=null;R=null;await refreshState();renderPrep();renderControls();renderEmptyResults();msg('Attached census loaded. Review the mappings and top-level employee before approval.');});}
async function uploadFile(sheet=''){const f=$('file').files[0]||currentFile;if(!f){msg('Choose the original workbook again to select a different worksheet.',true);return;}currentFile=f;await action(async()=>{let response=await fetch('/api/upload?name='+encodeURIComponent(f.name)+'&sheet='+encodeURIComponent(sheet),{method:'POST',headers:{'Content-Type':'application/octet-stream'},body:f});let body=await response.json();if(!response.ok)throw Error(body.detail);D=body;R=null;await refreshState();renderPrep();renderControls();renderEmptyResults();msg('Upload completed. Review and approve the census before analysis.');});}
async function openDataset(id){if(!id)return;await action(async()=>{D=await api('/api/dataset/'+id);R=null;renderPrep();renderControls();renderEmptyResults();msg('Saved dataset opened.');});}
function renderEmptyResults(){$('metricsContent').innerHTML='<div class="empty">'+(D?.approved?'Confirm the population and calculate metrics.':'Approve a dataset in Prepare data to begin.')+'</div>';$('insightsContent').innerHTML='<div class="empty">Calculate metrics to generate insights.</div>';}
function card(label,value,caption=''){return `<div class="card"><div class="label">${esc(label)}</div><div class="value">${esc(value)}</div><small>${esc(caption)}</small></div>`;}
function renderPrep(){if(!D)return;let b=D.body,q=b.quality,rec=b.reconciliation;$('datasetInfo').innerHTML=`${esc(D.name)} · ${(D.size/1024).toFixed(1)} KB · ${rec.uploaded} records · ${b.headers.length} columns · ${esc(D.sheet)} · v${D.version} · <span class="tag ${D.approved?'':'warn'}">${D.approved?'Approved':'Draft'}</span> · ID ${D.id.slice(0,8)}`;$('datasets').value=D.id;$('sheets').classList.toggle('hidden',b.sheets.length<2);$('sheets').innerHTML=selectOptions(b.sheets,D.sheet,false);
$('prepContent').innerHTML=`<div class="grid">${card('Uploaded records',rec.uploaded)}${card('Retained records',rec.retained,`${rec.excluded} excluded; ${rec.exact_duplicates_removed} exact duplicates removed`)}${card('Blocking errors',q.blocking)}${card('Warnings',q.warnings,`${q.affected_records} retained records affected`)}</div>
<div class="panel result-header"><h3>Field mapping & cleansing</h3><p class="muted subtle">Required columns are marked *. IDs remain text. Job grades and management labels are kept separate from functional role categories.</p><details><summary>Review ${Object.keys(S.fields).length} field mappings</summary><div class="mapping">${Object.entries(S.fields).map(([f,v])=>`<div><label for="map-${f}">${esc(v.label)}${v.required?' *':''}</label><select id="map-${f}">${selectOptions(b.headers,b.mapping[f])}</select></div>`).join('')}</div></details>
<div class="mapping"><div><label for="rootIds">Confirmed top-level employee IDs</label><input id="rootIds" value="${esc(b.config.root_ids.join(', '))}"></div><div><label for="externalIds">Approved external manager IDs</label><input id="externalIds" value="${esc(b.config.external_manager_ids.join(', '))}"></div><div><label for="maxFte">Expected maximum FTE</label><input id="maxFte" type="number" step="0.1" min="0.1" max="10" value="${b.config.max_fte}"></div></div>
<details><summary>Bulk classification rules & saved profiles</summary><p class="subtle muted">Equivalent-label mappings use field names. Assign functional categories explicitly with role_category_by_department. Example: {"department":{"HR":"Human Resources"},"role_category_by_department":{"Human Resources":"Support"}}.</p><textarea id="classificationRules" aria-label="Classification mappings">${esc(JSON.stringify(b.config.classifications,null,2))}</textarea><div class="row"><input id="profileName" placeholder="Profile name" aria-label="Profile name"><button onclick="saveProfile()">Save mappings & settings</button><select id="profiles" aria-label="Saved profiles"><option value="">Choose profile</option>${S.profiles.map(p=>`<option value="${esc(p.name)}">${esc(p.name)}</option>`).join('')}</select><button onclick="loadProfile()">Apply profile</button></div></details>
<button class="primary" onclick="validateData()">Apply mappings & validate</button> <small>${b.blank_rows_ignored} empty worksheet rows ignored.</small></div>
<div class="panel"><h3>Data quality & record corrections</h3><p class="muted subtle">${q.passing_records} retained records have no exceptions. ${q.affected_records} / ${rec.retained} retained records have exceptions (${rec.retained?(100*q.affected_records/rec.retained).toFixed(1):0}%). Excluding a manager can create a new blocking gap for their retained reports.</p>
<div class="row"><select id="issueSeverity" aria-label="Exception severity" onchange="renderIssues()"><option value="">All severities</option><option>Blocking</option><option>Warning</option></select><select id="issueType" aria-label="Exception type" onchange="renderIssues()"><option value="">All exception types</option>${[...new Set(b.issues.map(i=>i.issue_type))].map(x=>`<option>${esc(x)}</option>`).join('')}</select><select id="issueDept" aria-label="Exception department" onchange="renderIssues()"><option value="">All departments</option>${[...new Set(b.issues.map(i=>i.department))].sort().map(x=>`<option>${esc(x)}</option>`).join('')}</select><a class="button" href="/api/export/dataset/${D.id}/exceptions">Download exceptions</a></div><div id="issues"></div>
<details><summary>Completeness & exception summary</summary>${table(b.completeness.map(x=>({...x,percentage:x.total?(100*x.complete/x.total).toFixed(1)+'%':'N/A'})),[['field','Field'],['complete','Complete'],['total','Retained'],['percentage','Completeness']])}<div id="issueSummary"></div><p class="muted subtle">A blank manager is legitimate only for a confirmed root; manager completeness is therefore not a quality target.</p></details>
<details><summary>Correct a record or exclude source rows</summary><div class="mapping"><div><label for="editRow">Source data row (starts at 1)</label><input id="editRow" type="number" min="1" max="${rec.uploaded}"></div><div><label for="editField">Field</label><select id="editField">${Object.entries(S.fields).map(([f,v])=>`<option value="${f}">${esc(v.label)}</option>`).join('')}</select></div><div><label for="editValue">Corrected value (blank clears)</label><input id="editValue"></div></div><button onclick="editRecord()">Apply correction & validate</button><div class="field"><label for="excludedRows">Excluded source row numbers, comma-separated</label><input id="excludedRows" value="${esc(b.exclusions.join(', '))}"></div><button onclick="validateData()">Apply exclusions & validate</button></details>
<details><summary>Inspect retained records</summary><div class="row"><input id="recordSearch" type="search" placeholder="Search name, ID, department…" aria-label="Search records" oninput="renderRecords(0)"><select id="recordSort" aria-label="Sort records" onchange="renderRecords(0)"><option value="employee_id">Sort by employee ID</option><option value="department">Sort by department</option><option value="name">Sort by name</option></select></div><div id="records"></div></details></div>
<div class="panel"><h3>Approve the analysis-ready census</h3><div class="checklist"><label><input id="ackWarnings" type="checkbox">I have reviewed and acknowledge the unresolved warnings.</label><label><input id="confirmRoots" type="checkbox">I confirm the listed top-level employees and any external reporting relationships.</label></div><div class="row"><button class="primary" onclick="approveDataset()" ${q.blocking||D.approved?'disabled':''}>${D.approved?'Dataset approved':'Approve dataset'}</button>${D.approved?`<a class="button" href="/api/export/dataset/${D.id}/csv">Standardized CSV</a><a class="button" href="/api/export/dataset/${D.id}/xlsx">Standardized Excel</a><button onclick="tab('metrics')">Continue to metrics</button>`:''}<a class="button" href="/api/export/dataset/${D.id}/audit">Audit JSON</a><a class="button" href="/api/export/dataset/${D.id}/raw">Original file</a><button onclick="removeDataset()">Delete dataset</button></div><p class="muted subtle">Edits to approved data create a new draft version. Prior approved data and analyses remain available.</p></div>`;
renderIssues();renderRecords(0);let cats={};b.issues.forEach(i=>{let k=i.severity+'|'+i.issue_type;cats[k]??={severity:i.severity,issue_type:i.issue_type,rows:new Set()};cats[k].rows.add(i.row);});$('issueSummary').innerHTML=table(Object.values(cats).map(x=>({severity:x.severity,issue_type:x.issue_type,affected:x.rows.size,percentage:rec.retained?(100*x.rows.size/rec.retained).toFixed(1)+'%':'N/A'})),[['severity','Severity'],['issue_type','Exception'],['affected','Affected records'],['percentage','% retained']]);}
function renderIssues(){let rows=D.body.issues.filter(i=>(!$('issueSeverity').value||i.severity===$('issueSeverity').value)&&(!$('issueType').value||i.issue_type===$('issueType').value)&&(!$('issueDept').value||i.department===$('issueDept').value));$('issues').innerHTML=table(rows.slice(0,300),[['row','Source row'],['employee_id','Employee ID'],['department','Department'],['severity','Severity'],['issue_type','Issue'],['field','Field'],['resolution','Resolution']])+(rows.length>300?'<p class="muted subtle">Showing first 300 exceptions. Download the full exception log.</p>':'');}
function renderRecords(page=0){const query=$('recordSearch')?.value.toLowerCase()||'',sort=$('recordSort')?.value||'employee_id';let rows=D.body.records.filter(r=>JSON.stringify(r).toLowerCase().includes(query)).sort((a,b)=>String(a[sort]).localeCompare(String(b[sort]))),start=page*50;$('records').innerHTML=table(rows.slice(start,start+50),[['source_row','Source row'],['employee_id','Employee ID'],['name','Name'],['manager_id','Manager ID'],['department','Department'],['job_title','Job title'],['status','Status'],['employment_type','Employment type'],['fte','FTE'],['role_category','Functional role']])+`<div class="pager"><button onclick="renderRecords(${page-1})" ${page===0?'disabled':''}>Previous</button><small>${rows.length?start+1:0}–${Math.min(start+50,rows.length)} of ${rows.length}</small><button onclick="renderRecords(${page+1})" ${start+50>=rows.length?'disabled':''}>Next</button></div>`;}
const list=text=>text.split(',').map(x=>x.trim()).filter(Boolean);
function prepPayload(){let b=D.body;return {mapping:Object.fromEntries(Object.keys(S.fields).map(f=>[f,$('map-'+f).value])),config:{root_ids:list($('rootIds').value),external_manager_ids:list($('externalIds').value),max_fte:Number($('maxFte').value),classifications:JSON.parse($('classificationRules').value||'{}')},overrides:structuredClone(b.overrides),exclusions:list($('excludedRows')?.value||'').map(Number)};}
function assertPrepSaved(){let p=prepPayload(),b=D.body;for(let k of ['mapping','config','overrides','exclusions'])if(JSON.stringify(p[k])!==JSON.stringify(b[k]))throw Error('Preparation settings have changed. Click Apply mappings & validate, then approve the resulting dataset before continuing.');}
async function validateData(){await action(async()=>{D=await api('/api/dataset/'+D.id+'/validate',prepPayload());R=null;await refreshState();renderPrep();renderControls();renderEmptyResults();msg('Validation complete. Review the exception counts and approve when ready.');});}
async function editRecord(){await action(async()=>{let p=prepPayload(),row=$('editRow').value,field=$('editField').value;if(!row||Number(row)<1||Number(row)>D.body.reconciliation.uploaded)throw Error('Enter a valid source data row number.');p.overrides[row]??={};p.overrides[row][field]=$('editValue').value;D=await api('/api/dataset/'+D.id+'/validate',p);R=null;await refreshState();renderPrep();renderControls();renderEmptyResults();msg('Correction saved and validation rerun.');});}
async function approveDataset(){await action(async()=>{assertPrepSaved();D=await api('/api/dataset/'+D.id+'/approve',{acknowledge_warnings:$('ackWarnings').checked,confirm_roots:$('confirmRoots').checked});await refreshState();renderPrep();renderControls();msg('Dataset approved. Continue to Metrics to confirm the analysis population.');});}
async function removeDataset(){if(!D||!confirm('Delete this dataset version and its saved analyses? This cannot be undone.'))return;await action(async()=>{await api('/api/dataset/'+D.id,{},'DELETE');D=null;R=null;await refreshState();$('prepContent').innerHTML='';$('datasetInfo').innerHTML='';renderControls();renderEmptyResults();msg('Dataset version deleted.');});}
function getRules(){let cfg=structuredClone(rules);if($('statuses')){cfg.statuses=[...document.querySelectorAll('[name=status]:checked')].map(x=>x.value);cfg.include_contractors=$('includeContractors').checked;cfg.basis=$('basis').value;cfg.group_by=[...$('groupBy').selectedOptions].map(x=>x.value);cfg.filters={};for(let d of ['department','location','business_unit','grade']){let v=$('filter-'+d)?.value;if(v)cfg.filters[d]=[v];}}
if($('minSpan')){cfg.min_span=Number($('minSpan').value);cfg.max_management_layers=Number($('maxLayers').value);cfg.ratio_min=Number($('ratioMin').value);cfg.ratio_max=Number($('ratioMax').value);cfg.min_group_size=Number($('minGroup').value);cfg.severity_weight=Number($('severityWeight').value);cfg.high_priority=Number($('highPriority').value);cfg.medium_priority=Number($('mediumPriority').value);cfg.exempt_manager_ids=list($('exemptIds').value);cfg.department_overrides=JSON.parse($('deptOverrides').value||'{}');cfg.custom_numerator=list($('customNumerator').value);cfg.custom_denominator=list($('customDenominator').value);}return cfg;}
function renderControls(){if(!S.default_rules)return;if(!Object.keys(rules).length)rules=structuredClone(S.default_rules);let vals={};for(let f of ['status',...Object.keys(S.fields)])vals[f]=[...new Set(D?.body.records.map(r=>r[f]).filter(Boolean)||[])].sort();
$('analysisControls').innerHTML=`${!D?.approved?'<div class="alert">Approve a dataset in Prepare data to enable calculations.</div>':''}<div class="field" id="statuses"><label>Employment status</label><div class="checks">${(vals.status.length?vals.status:['Active']).map(s=>`<label><input type="checkbox" name="status" value="${esc(s)}" ${rules.statuses.includes(s)?'checked':''} onchange="markDirty()">${esc(s)}</label>`).join('')}</div></div><div class="row"><label><input id="includeContractors" type="checkbox" ${rules.include_contractors?'checked':''} onchange="markDirty()">Include contractors (Employee Type = Contract)</label><div><label for="basis">Role-ratio basis</label><select id="basis" onchange="markDirty()">${selectOptions(['Headcount','FTE'],rules.basis,false)}</select></div><div><label for="groupBy">Group by (Ctrl/Cmd for multiple)</label><select id="groupBy" multiple onchange="markDirty()">${['department','business_unit','location','country','grade','employment_type','role_category'].map(f=>`<option value="${f}" ${rules.group_by.includes(f)?'selected':''}>${esc(S.fields[f].label)}</option>`).join('')}</select></div></div><details><summary>Organizational display filters</summary><p class="muted subtle">These select displayed employees and managers. Manager spans retain all their direct reports in the selected population.</p><div class="mapping">${['department','location','business_unit','grade'].map(f=>`<div><label for="filter-${f}">${esc(S.fields[f].label)}</label><select id="filter-${f}" onchange="markDirty()"><option value="">All</option>${selectOptions(vals[f],rules.filters[f]?.[0],false)}</select></div>`).join('')}</div></details><div class="row"><button id="calculate" class="primary" onclick="calculate()" ${!D?.approved?'disabled':''}>Confirm population & calculate</button><button onclick="tab('insights')">Configure benchmark screens</button></div><p class="muted subtle">Default population: active employees, including contractors. The calculation button confirms this selection. Spans use headcount; FTE-weighted spans are also reported.</p>`;
let fields=[['minSpan','Minimum span',rules.min_span],['maxLayers','Maximum management layers',rules.max_management_layers],['ratioMin','Minimum IC / manager',rules.ratio_min],['ratioMax','Maximum IC / manager',rules.ratio_max],['minGroup','Minimum group headcount',rules.min_group_size]];
$('ruleControls').innerHTML=`<div class="alert">Defaults are illustrative screening assumptions from the requirements. Published reference ranges and their limitations appear below and beside every finding.</div><div class="row">${fields.map(([id,l,v])=>`<div><label for="${id}">${l}</label><input id="${id}" type="number" step="${id.includes('ratio')?'.1':'1'}" min="${id.includes('ratio')?'0':'1'}" value="${v}" onchange="markDirty()"></div>`).join('')}</div><details><summary>Rule exceptions, custom ratios & prioritization</summary><div class="mapping"><div><label for="exemptIds">Exempt manager IDs (span rule)</label><input id="exemptIds" value="${esc(rules.exempt_manager_ids.join(', '))}" oninput="markDirty()"></div><div><label for="severityWeight">Deviation weight (0–1)</label><input id="severityWeight" type="number" min="0" max="1" step="0.1" value="${rules.severity_weight}" onchange="markDirty()"></div><div><label for="highPriority">High priority score ≥</label><input id="highPriority" type="number" value="${rules.high_priority}" onchange="markDirty()"></div><div><label for="mediumPriority">Medium priority score ≥</label><input id="mediumPriority" type="number" value="${rules.medium_priority}" onchange="markDirty()"></div></div><label for="deptOverrides">Department rule overrides (exact standardized department names)</label><p class="muted subtle">Example: {"Software Engineering":{"min_span":3},"Legal, Risk & Compliance":{"exempt":true}}. Ratio overrides apply when Department is included in Group by.</p><textarea id="deptOverrides" oninput="markDirty()">${esc(JSON.stringify(rules.department_overrides,null,2))}</textarea><div class="grid two"><div><label for="customNumerator">Custom ratio numerator role categories, comma-separated</label><input id="customNumerator" value="${esc(rules.custom_numerator.join(', '))}" oninput="markDirty()"></div><div><label for="customDenominator">Custom ratio denominator role categories, comma-separated</label><input id="customDenominator" value="${esc(rules.custom_denominator.join(', '))}" oninput="markDirty()"></div></div><p class="muted subtle">Functional categories must be explicitly mapped in Prepare data and mutually exclusive. Leave both blank for core structural ratios.</p></details><div class="row"><button class="primary" onclick="calculate()" ${!D?.approved?'disabled':''}>Apply screens & recalculate</button><button onclick="resetRules()">Restore defaults</button></div><details><summary>Referenced benchmark ranges & sources</summary>${Object.entries(S.sources).map(([k,v])=>`<div class="bench"><strong>${esc(k==='span'?'Span of control':k==='layers'?'Organizational layers':'IC-to-manager ratio')}</strong><p>${esc(v.range)}</p><p>Secondary / published synthesis source: ${link(v.url,v.source)}</p><p class="muted subtle">${esc(v.caveat)}</p><p class="subtle">Underlying / context source: ${link(v.primary_url,v.primary_source)}</p></div>`).join('')}</details>`;
}
async function calculate(){await action(async()=>{if(!D?.approved)throw Error('Approve a dataset first.');assertPrepSaved();rules=getRules();R=await api('/api/analyze/'+D.id,rules);dirty=false;selectedFindings.clear();await refreshState();renderResults();msg(`Analysis complete: ${R.result.population.displayed} displayed employees and ${R.result.findings.length} findings. Results and configuration saved.`);});}
function resetRules(){rules=structuredClone(S.default_rules);renderControls();markDirty();msg('Defaults restored. Recalculate to create a new analysis.');}
async function openRun(id){if(!id)return;await action(async()=>{R=await api('/api/run/'+id);D=await api('/api/dataset/'+R.dataset_id);rules=structuredClone(R.result.config);dirty=false;selectedFindings.clear();await refreshState();renderPrep();renderControls();renderResults();msg('Saved analysis opened with its original dataset version and settings.');});}
function scope(){let a=R.result,p=a.population;return `${esc(a.dataset.name)} · census ${a.dataset.reporting_date} · v${a.dataset.version} · run ${R.id.slice(0,8)} · statuses: ${esc(a.config.statuses.join(', '))} · contractors ${a.config.include_contractors?'included':'excluded'} · ${p.included} population, ${p.excluded_by_population} excluded, ${p.displayed} displayed · role ratios: ${esc(a.config.basis)}`;}
function bars(rows){let max=Math.max(1,...rows.map(x=>x.count));return rows.map(r=>`<div class="bar-row"><small>${esc(r.label)}</small><div class="bar"><span style="width:${100*r.count/max}%"></span></div><small>${r.count}${r.percentage!==undefined&&r.percentage!==null?' ('+(100*r.percentage).toFixed(0)+'%)':''}</small></div>`).join('');}
function renderResults(){if(!R)return;let a=R.result,m=Object.fromEntries(a.metrics.map(x=>[x.metric_name,x.calculation_output]));$('metricsContent').innerHTML=`<div class="row between result-header"><div><h3>Calculation results</h3><div class="scope muted">${scope()}</div></div><div class="row"><a class="button" href="/api/export/run/${R.id}/metrics">Metrics CSV</a><a class="button" href="/api/export/run/${R.id}/xlsx">Excel report</a><a class="button" href="/api/export/run/${R.id}/json">Full analysis JSON</a></div></div><div id="stale" class="stale hidden">Settings changed. These are saved results from the prior configuration. Recalculate to update them.</div><div class="grid">${card('Headcount',m.Headcount)}${card('Total FTE',m['Total FTE'])}${card('Average span',m['Average span of control'],'Direct reports per structural manager')}${card('Maximum organizational layer',m['Maximum organizational layer'],'Enterprise layer numbering')}</div><div class="panel result-header"><h3>Metric definitions & calculations</h3><p class="muted subtle">${esc(a.notes[0])}</p>${table(a.metrics,[['metric_name','Metric name'],['definition','Definition'],['calculation_methodology','Calculation methodology'],['calculation_output','Calculation output'],['unit','Unit']],'metrics')}</div><div class="split"><div class="panel"><h3>Manager span distribution</h3>${bars(a.distributions.spans)}</div><div class="panel"><h3>Employees by enterprise layer</h3>${bars(a.distributions.layers)}</div><div class="panel"><h3>Structural role composition</h3>${bars(a.distributions.roles)}</div></div><div class="panel"><h3>Organizational comparisons</h3><p class="muted subtle">Each average and ratio uses its own numerator and denominator. Each manager's span includes direct reports outside their department or display filter.</p>${table(a.groups, [...a.config.group_by.map(d=>[d,S.fields[d].label]),['headcount','Headcount'],['fte','FTE'],['managers','Managers'],['ics','ICs'],['average_span','Average span'],['median_span','Median span'],['maximum_layer','Maximum enterprise layer'],['ic_manager_ratio','IC / manager'],['unclassified_roles','Unclassified functional roles']])}</div><div class="panel"><h3>Employee & manager detail</h3><div class="row"><input id="employeeSearch" type="search" placeholder="Search name, ID, department…" aria-label="Search analysis employees" oninput="renderEmployeeDetail(0)"><select id="employeeView" aria-label="Employee detail view" onchange="renderEmployeeDetail(0)"><option value="all">All displayed employees</option><option value="managers">Structural managers only</option></select><select id="employeeSort" aria-label="Sort analysis employees" onchange="renderEmployeeDetail(0)"><option value="employee_id">Employee ID</option><option value="direct_reports">Largest span first</option><option value="layer">Deepest layer first</option></select></div><div id="employeeDetail"></div><details><summary>Inspect a reporting chain / subtree</summary><p class="subtle muted">Choose any displayed employee. Reporting chains retain excluded ancestors and mark them. Subtree counts refer to the selected population before display filters.</p><select id="chainId" aria-label="Reporting chain employee" onchange="renderChain()"><option value="">Choose employee</option>${a.employees.map(r=>`<option value="${esc(r.employee_id)}">${esc(r.employee_id+' '+r.name)}</option>`).join('')}</select><div id="chain"></div></details>${a.gaps.length?`<div class="alert">${a.gaps.length} population manager gap(s). No reports have been reconnected to another manager.</div>${table(a.gaps,[['employee_id','Employee'],['manager_id','Excluded / external manager'],['reason','Reason']])}`:''}<p class="muted subtle">${esc(a.notes[1])}</p></div>`;renderEmployeeDetail(0);renderInsights();}
function renderEmployeeDetail(page=0){let a=R.result,query=$('employeeSearch')?.value.toLowerCase()||'',managers=$('employeeView')?.value==='managers',sort=$('employeeSort')?.value||'employee_id';let rows=a.employees.filter(r=>(!managers||r.structural_role==='Manager')&&JSON.stringify(r).toLowerCase().includes(query)).sort((a,b)=>sort==='employee_id'?a.employee_id.localeCompare(b.employee_id):(b[sort]??-1)-(a[sort]??-1));let start=page*50;$('employeeDetail').innerHTML=table(rows.slice(start,start+50),[['employee_id','Employee ID'],['name','Name'],['manager_id','Manager ID'],['department','Department'],['job_title','Job title'],['structural_role','Structural role'],['direct_reports','Direct reports'],['direct_report_fte','Report FTE'],['layer','Enterprise layer'],['management_depth','Management depth'],['subtree_headcount','Population subtree HC']])+`<div class="pager"><button onclick="renderEmployeeDetail(${page-1})" ${page===0?'disabled':''}>Previous</button><small>${rows.length?start+1:0}–${Math.min(start+50,rows.length)} of ${rows.length}</small><button onclick="renderEmployeeDetail(${page+1})" ${start+50>=rows.length?'disabled':''}>Next</button></div>`;}
function renderChain(){let id=$('chainId').value;if(!id){$('chain').innerHTML='';return;}let map=Object.fromEntries(D.body.records.map(r=>[r.employee_id,r])),pop=new Set(R.result.employees.map(r=>r.employee_id)),chain=[],cur=id;while(map[cur]){chain.push({...map[cur],visibility:pop.has(cur)?'Displayed':'Outside displayed scope'});cur=map[cur].manager_id;}let r=R.result.employees.find(r=>r.employee_id===id);$('chain').innerHTML=`<p>Population subtree headcount, including selected employee: <strong>${r.subtree_headcount}</strong>. ${cur?'External reporting boundary: '+esc(cur):''}</p>`+table(chain.reverse(),[['employee_id','Employee ID'],['name','Name'],['job_title','Job title'],['department','Department'],['visibility','Scope']]);}
function renderInsights(){if(!R)return;let a=R.result,counts={};a.findings.forEach(f=>counts[f.category]=(counts[f.category]||0)+1);$('insightsContent').innerHTML=`<div class="scope muted">${scope()}</div><div id="insightsStale" class="stale ${dirty?'':'hidden'}">Settings changed. Recalculate to update these saved findings.</div><div class="grid">${card('Total findings',a.findings.length,'Findings may affect overlapping populations')}${card('Narrow spans',counts['Narrow span']||0)}${card('Excess management layers',counts['Management layers']||0)}${card('Role-ratio findings',counts['Role ratio']||0)}</div><div class="panel result-header"><div class="row between"><h3>Prioritized opportunity register</h3><a id="insightExport" class="button" href="/api/export/run/${R.id}/xlsx">Export all findings & actions</a></div><p class="muted subtle">Scores rank observed deviation and affected population. They do not estimate savings or implementation feasibility. Overlapping findings are not additive.</p><div class="row"><select id="findingCategory" aria-label="Finding category" onchange="renderFindingList()"><option value="">All categories</option><option>Narrow span</option><option>Management layers</option><option>Role ratio</option></select><select id="findingPriority" aria-label="Finding priority" onchange="renderFindingList()"><option value="">All priorities</option><option>High</option><option>Medium</option><option>Low</option></select><select id="findingStatus" aria-label="Review status" onchange="renderFindingList()"><option value="">All review statuses</option><option>Not reviewed</option><option>Under review</option><option>Accepted</option><option>Rejected</option></select><input id="findingSearch" type="search" placeholder="Search manager, group or owner…" aria-label="Search findings" oninput="renderFindingList()"></div><p class="subtle muted">Select checkboxes to export a subset. Open a finding for its evidence, benchmarks, MECE options, and review fields.</p><div id="findingList"></div></div>`;renderFindingList();}
function renderFindingList(){let cat=$('findingCategory').value,priority=$('findingPriority').value,status=$('findingStatus').value,search=$('findingSearch').value.toLowerCase();let rank={High:0,Medium:1,Low:2};let rows=R.result.findings.filter(f=>(!cat||f.category===cat)&&(!priority||(f.review.priority_override||f.priority)===priority)&&(!status||f.review.status===status)&&JSON.stringify(f).toLowerCase().includes(search)).sort((a,b)=>rank[a.review.priority_override||a.priority]-rank[b.review.priority_override||b.priority]||b.score-a.score);$('findingList').innerHTML=rows.length?rows.map(f=>{let id=f.finding_id;return `<details class="finding" id="finding-${id}"><summary><span><input type="checkbox" aria-label="Select finding ${esc(id)}" ${selectedFindings.has(id)?'checked':''} onclick="event.stopPropagation();toggleFinding('${id}',this.checked)"><span class="tag ${(f.review.priority_override||f.priority)==='High'?'high':'warn'}">${esc(f.review.priority_override||f.priority)}</span> ${esc(f.category)} — ${esc(f.subject)}<div class="muted subtle">Observed ${fmt(f.observed_metric)} · ${f.affected_headcount} affected employees · score ${f.score} · ${esc(f.review.status)}</div></span><small>${id}</small></summary><h4>Observed insight</h4><p>${esc(f.insight)}</p><p class="muted subtle">${esc(f.interpretation)}</p><div class="bench"><strong>Benchmark comparison</strong><p>Applied screening range: ${esc(f.configured_benchmark_range)}<br>Deviation from nearest breached bound: ${fmt(f.deviation)} (${(f.relative_deviation*100).toFixed(1)}%).</p><p>Referenced benchmark range: ${esc(f.referenced_benchmark_range)}</p><p>Benchmark secondary / synthesis source: ${link(f.benchmark_url,f.benchmark_secondary_source)}</p><p class="subtle muted">${esc(f.benchmark_caveat)}</p></div><h4>Priority with rationale</h4><p class="subtle">${esc(f.priority_rationale)}</p><h4>Evidence</h4><p class="subtle">Employee IDs: ${esc(f.evidence.join(' → '))}. Dataset ${esc(R.dataset_id.slice(0,8))}, version ${R.result.dataset.version}; configuration preserved with run ${R.id.slice(0,8)}.</p><h4>MECE decision options</h4><p class="muted subtle">Classify an intervention by its final outcome in this order: total headcount changes; otherwise manager/IC counts change; otherwise reporting lines change; otherwise retain the structure. This partitions the alternatives into four exclusive and exhaustive options for this decision. Choose one primary option per finding.</p>${table([...f.options].sort((a,b)=>a.priority_rank-b.priority_rank),[['priority_rank','Priority rank'],['option','Option'],['description','Description of option'],['pros','Pros'],['cons','Cons'],['prioritization_rationale','Prioritization rationale']],'option-table')}<h4>Review & action tracking</h4><div class="mapping"><div><label for="status-${id}">Status</label><select id="status-${id}">${selectOptions(['Not reviewed','Under review','Accepted','Rejected'],f.review.status,false)}</select></div><div><label for="owner-${id}">Action owner</label><input id="owner-${id}" value="${esc(f.review.owner)}"></div><div><label for="date-${id}">Target review date</label><input id="date-${id}" type="date" value="${esc(f.review.review_date)}"></div><div><label for="priority-${id}">Priority override</label><select id="priority-${id}"><option value="">Calculated: ${f.priority}</option>${selectOptions(['High','Medium','Low'],f.review.priority_override,false)}</select></div><div><label for="option-${id}">Selected primary option</label><select id="option-${id}"><option value="">Not selected</option>${selectOptions(f.options.map(o=>o.option),f.review.selected_option,false)}</select></div></div><label for="comment-${id}">Comments / rationale for decision</label><textarea id="comment-${id}">${esc(f.review.comment)}</textarea><button onclick="saveReview('${id}')">Save review</button></details>`;}).join(''):'<p class="muted">No findings match this selection. A rule that is not breached produces no finding.</p>';updateExport();}
function toggleFinding(id,checked){if(checked)selectedFindings.add(id);else selectedFindings.delete(id);updateExport();}
function updateExport(){let ids=[...selectedFindings];$('insightExport').href='/api/export/run/'+R.id+'/xlsx'+(ids.length?'?finding_ids='+ids.join(','):'');$('insightExport').textContent=ids.length?'Export '+ids.length+' selected findings & actions':'Export all findings & actions';}
async function saveReview(id){await action(async()=>{let payload={status:$('status-'+id).value,owner:$('owner-'+id).value,review_date:$('date-'+id).value,comment:$('comment-'+id).value,priority_override:$('priority-'+id).value,selected_option:$('option-'+id).value};let result=await api('/api/run/'+R.id+'/review/'+id,payload);R.result.findings.find(f=>f.finding_id===id).review=result;msg('Review saved with this analysis run.');});}
async function saveProfile(){await action(async()=>{let p=prepPayload();await api('/api/profile',{name:$('profileName').value,body:{mapping:p.mapping,prep_config:p.config,rules:getRules()}});await refreshState();renderPrep();msg('Profile saved. It includes mappings, cleansing rules, and analysis settings.');});}
async function loadProfile(){await action(async()=>{let name=$('profiles').value,p=S.profiles.find(p=>p.name===name);if(!p)throw Error('Select a saved profile.');let b=JSON.parse(p.body);rules=b.rules||structuredClone(S.default_rules);D=await api('/api/dataset/'+D.id+'/validate',{...prepPayload(),mapping:b.mapping,config:b.prep_config});R=null;await refreshState();renderPrep();renderControls();renderEmptyResults();msg('Profile applied and data revalidated. Review the roots, mappings, and exceptions before approval.');});}
async function init(){try{await refreshState();rules=structuredClone(S.default_rules);if(S.datasets.length){D=await api('/api/dataset/'+S.datasets[0].id);renderPrep();}renderControls();let previous=S.runs.find(r=>r.dataset_id===D?.id);if(previous){R=await api('/api/run/'+previous.id);rules=structuredClone(R.result.config);renderControls();renderResults();}else renderEmptyResults();}catch(e){msg(e.message,true);}}
init();
</script></body></html>'''


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Run the local workforce analytics app.")
    parser.add_argument("--port", type=int, default=8000)
    args = parser.parse_args()
    print(f"Workforce Census: http://127.0.0.1:{args.port}  (Ctrl+C to stop)")
    import uvicorn
    uvicorn.run(app, host="127.0.0.1", port=args.port, access_log=False, log_level="warning")
