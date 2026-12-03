#!/usr/bin/env python3
"""
run_utilization_monthly_tests.py

Runs all utilization QA test groups, parses the output files, and generates
Excel and HTML reports saved to tests/TeamworkDB/output/.

Usage (run from Code/ directory):
    py tests/TeamworkDB/run_utilization_monthly_tests.py
"""

import subprocess
import sys
import re
import calendar
from pathlib import Path
from datetime import date
from typing import Any

# ==========================================
# CONFIGURATION
# ==========================================

TEST_FILE  = "tests/TeamworkDB/test_utilization_monthly.py"
OUTPUT_DIR = Path("tests/TeamworkDB/output")

TEST_GROUPS = [
    {
    "name": "Format Validations",
    "filter": (
        "test_format_validations_by_location or "
        "test_totals_validation_by_location or "
        "test_format_validations_by_employee or "
        "test_cross_sheet_consistency_monthly or "
        "test_cross_sheet_consistency_ytd or "
        "test_cornerstone_research_equals_us_plus_europe_monthly or "
        "test_cornerstone_research_equals_us_plus_europe_ytd or "
        "test_associate_analyst_rollup_by_location or "
        "test_no_employee_in_multiple_office_sheets_monthly or "
        "test_no_employee_in_multiple_office_sheets_ytd or "
        "test_ytd_hours_greater_than_or_equal_to_monthly"
    ),
    "output_file": OUTPUT_DIR / "format-validations.txt"
    },
    {
        "name": "DB Location",
        "filter": (
            "test_db_comparison_us_monthly or "
            "test_db_comparison_europe_monthly or "
            "test_db_comparison_us_ytd or "
            "test_db_comparison_europe_ytd"
        ),
        "output_file": OUTPUT_DIR / "db-location.txt"
    },
    {
        "name": "DB Employee Monthly",
        "filter": "test_db_comparison_employee_monthly",
        "output_file": OUTPUT_DIR / "db-employee-monthly.txt"
    },
    {
        "name": "DB Employee YTD",
        "filter": "test_db_comparison_employee_ytd",
        "output_file": OUTPUT_DIR / "db-employee-ytd.txt"
    },
    {
        "name": "Employee Validations",
        "filter": (
            "test_terminated_employees_with_hours_appear_in_ytd_report or "
            "test_roster_completeness_monthly or "
            "test_roster_completeness_ytd"
        ),
        "output_file": OUTPUT_DIR / "employee-validations.txt"
    },
    {
        "name": "Office Transfer Detection",
        "filter": (
            "test_office_transfers_flagged_in_ytd or "
            "test_transferred_employees_appear_in_current_office_ytd"
        ),
        "output_file": OUTPUT_DIR / "office-transfer-detection.txt"
    }
]


# Column definitions for bucketed report sections
MISSING_COLS      = ["Type", "EmpNo", "Name", "Detail"]
FORMAT_ERROR_COLS = ["Type", "Detail"]


# ==========================================
# STEP 1 — RUN TESTS
# ==========================================

def run_tests() -> None:
    """Run all test groups and write output to individual .txt files."""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    for group in TEST_GROUPS:
        print(f"  Running: {group['name']}...")
        cmd = [
            sys.executable, "-m", "pytest", TEST_FILE,
            "-k", group["filter"],
            "-v", "-p", "no:cov", "-s", "--tb=short",
            "--override-ini=addopts="
        ]
        with open(group["output_file"], "w", encoding="utf-8") as f:
            result = subprocess.run(cmd, stdout=f, stderr=subprocess.STDOUT, text=True)
        status = "PASS" if result.returncode == 0 else "FAILURES FOUND"
        print(f"    → {status}")


# ==========================================
# STEP 2 — PARSE OUTPUT FILES
# ==========================================

def parse_output_file(filepath: Path | str) -> dict[str, Any]:
    """
    Parse a pytest output .txt file and return structured results:
    {
        "passed":       [test_name, ...],
        "failed":       [test_name, ...],
        "mismatches":   [{"sheet": str, "columns": [...], "rows": [{col: val}]}, ...],
        "missing":      [{"sheet": str, "rows": [{"Type": str, "EmpNo": str, "Name": str}]}, ...],
        "other_errors": [{"sheet": str, "rows": [{"Type": str, "Detail": str}]}, ...]
    }
    """
    content = Path(filepath).read_text(encoding="utf-8", errors="replace")
    lines   = content.splitlines()

    passed         = []
    failed         = []
    mismatches     = []
    missing_tables = []   # [{"sheet": str, "rows": [{"Type", "EmpNo", "Name"}]}]
    other_errors   = []   # [{"sheet": str, "rows": [{"Type", "Detail"}]}]
    pass_summaries = []

    # Canonical sheet name map — collapse duplicate labels into one
    SHEET_CANONICAL = {
        "Boston":   "Month - CRB  (Monthly)",
        "Chicago":  "Month - CRCH (Monthly)",
        "DC":       "Month - CRDC (Monthly)",
        "LA":       "Month - CRLA (Monthly)",
        "NY":       "Month - CRNY (Monthly)",
        "SF":       "Month - CRSF (Monthly)",
        "SV":       "Month - CRSV (Monthly)",
        "Brussels": "Month - CRBE (Monthly)",
        "London":   "Month - CRUK (Monthly)",
    }

    def _missing_sheet_bucket(sheet):
        """Return existing bucket for sheet or create a new one."""
        canonical = SHEET_CANONICAL.get(sheet, sheet)
        for b in missing_tables:
            if b["sheet"] == canonical:
                return b
        bucket = {"sheet": canonical, "rows": []}
        missing_tables.append(bucket)
        return bucket

    def _parse_missing_line(line, sheet):
        """Parse '[MISSING IN DB] EmpNo=X | Name=Y' into a structured row."""
        m_type = re.match(r'\[(MISSING IN [^\]]+)\]', line)
        row_type = m_type.group(1) if m_type else "MISSING"
        empno = re.search(r'EmpNo=(\S+)', line)
        name  = re.search(r'Name=(.+?)(\s*\|.*)?$', line)
        _missing_sheet_bucket(sheet)["rows"].append({
            "Type":  row_type,
            "EmpNo": empno.group(1) if empno else "",
            "Name":  name.group(1).strip() if name else "",
        })

    # Extract pass/fail per test (test name and PASSED/FAILED are on separate lines)
    last_test = None
    for line in lines:
        m = re.search(r'::(test_\S+)', line)
        if m:
            last_test = m.group(1)
        elif line.strip() in ("PASSED", "FAILED") and last_test:
            (passed if line.strip() == "PASSED" else failed).append(last_test)
            last_test = None

    # Extract mismatch tables, missing rows, format errors
    i = 0
    current_sheet = ""
    while i < len(lines):
        line = lines[i].strip()

        # Track current test/sheet name from parametrized test lines e.g. [EU_Utilization_Monthly]
        m_sheet = re.search(r'\[([A-Za-z0-9_]+)\]\s*$', lines[i])
        if m_sheet and '::test_' in lines[i]:
            current_sheet = m_sheet.group(1)

        # VALUE MISMATCH table block
        if "UTILIZATION QA" in line and "VALUE MISMATCHES" in line:
            sheet = ""
            if i + 1 < len(lines):
                m = re.search(r'Sheet:\s*(.+?)\s*\|', lines[i + 1])
                if m:
                    sheet = m.group(1).strip()

            # Find header row; also collect missing rows that appear before the table
            header_idx = None
            for j in range(i + 1, len(lines)):
                jline = lines[j].strip()
                if jline in ("PASSED", "FAILED") or "::test_" in lines[j]:
                    break  # reached next test, no table found
                if jline.startswith("[MISSING IN DB]") or jline.startswith("[MISSING IN XLS]"):
                    _parse_missing_line(jline, sheet)
                if "Column" in lines[j] and "DB" in lines[j] and "Diff" in lines[j]:
                    header_idx = j
                    break
            if header_idx is None:
                i += 1
                continue

            col_names  = [c.strip() for c in lines[header_idx].split("|")]
            data_start = header_idx + 2  # skip separator line
            table_rows = []

            for j in range(data_start, len(lines)):
                data_line = lines[j].strip()
                if not data_line or "|" not in data_line:
                    break
                values = [v.strip() for v in data_line.split("|")]
                if len(values) == len(col_names):
                    table_rows.append(dict(zip(col_names, values)))

            if table_rows:
                mismatches.append({
                    "sheet":   sheet,
                    "columns": col_names,
                    "rows":    table_rows
                })

            i = data_start + len(table_rows)
            continue

        # Missing rows (outside UTILIZATION QA block — use current_sheet context)
        if line.startswith("[MISSING IN DB]") or line.startswith("[MISSING IN XLS]"):
            _parse_missing_line(line, current_sheet)

        # Capture pass summary lines
        if line.startswith("[PASS]"):
            pass_summaries.append(line)

        # Format validation errors
        if any(line.startswith(tag) for tag in [
            "[MISSING OFFICE]", "[MISSING TITLE]", "[BLANK VALUE]", "[MISSING TERMINATED EMPLOYEE]",
            "[DUPLICATE", "[WRONG ORDER]", "[ZERO VALUE]", "[MISSING SUBTOTAL",
            "[MISSING GRAND TOTAL", "[MISSING FROM", "[WRONG OFFICE]", "[WRONG TITLE]",
            "[CROSS-SHEET", "[CR MISMATCH]",
            "[ASSOCIATE ROLLUP MISMATCH]", "[ANALYST ROLLUP MISMATCH]",
            "[EMPLOYEE IN MULTIPLE OFFICES]", "[YTD LESS THAN MONTHLY]", "[TRANSFERRED EMPLOYEE MISSING]",
            "[TRANSFERRED EMPLOYEE WRONG OFFICE]", "[ZERO TARGET REV]"
        ]):
            m_type = re.match(r'\[([^\]]+)\]\s*(.*)', line)
            err_type   = m_type.group(1) if m_type else ""
            err_detail = m_type.group(2).strip() if m_type else line
            sheet_key  = current_sheet or ""
            bucket = next((b for b in other_errors if b["sheet"] == sheet_key), None)
            if bucket is None:
                bucket = {"sheet": sheet_key, "rows": []}
                other_errors.append(bucket)
            bucket["rows"].append({"Type": err_type, "Detail": err_detail})

        i += 1

    return {
        "passed":       passed,
        "failed":       failed,
        "mismatches":   mismatches,
        "missing":      missing_tables,
        "other_errors": other_errors,
        "pass_summaries": pass_summaries
    }


def detect_wrong_office(parsed: dict[str, Any]) -> dict[str, Any]:
    """
    Post-processes missing rows to detect wrong office cases.

    If the same EmpNo appears as:
      MISSING IN DB  in sheet A  → employee is in Excel under A but DB says wrong office
      MISSING IN XLS in sheet B  → DB has them under B but Excel doesn't show them there

    → Replace both entries with one clear [WRONG OFFICE] row.

    Employees that only appear in one category (no cross-match) are kept
    as genuine MISSING IN DB or MISSING IN XLS rows.
    """
    missing = parsed.get("missing", [])

    # Build lookup: EmpNo → list of {type, sheet, name}
    emp_seen = {}
    for bucket in missing:
        for row in bucket["rows"]:
            emp = row.get("EmpNo", "").strip()
            if not emp:
                continue
            if emp not in emp_seen:
                emp_seen[emp] = []
            emp_seen[emp].append({
                "type":  row.get("Type", ""),
                "sheet": bucket["sheet"],
                "name":  row.get("Name", "")
            })

    # Find employees with both MISSING IN DB and MISSING IN XLS
    wrong_office_rows = []
    matched_empnos    = set()

    for emp, entries in emp_seen.items():
        db_entries  = [e for e in entries if "MISSING IN DB"  in e["type"]]
        xls_entries = [e for e in entries if "MISSING IN XLS" in e["type"]]

        if db_entries and xls_entries:
            matched_empnos.add(emp)
            for db_e in db_entries:
                for xls_e in xls_entries:
                    wrong_office_rows.append({
                        "Type":   "WRONG OFFICE",
                        "EmpNo":  emp,
                        "Name":   db_e["name"] or xls_e["name"],
                        "Detail": (
                            f"Found in Excel: {db_e['sheet']} | "
                            f"Should be in: {xls_e['sheet']} | "
                            f"Action: Move employee to correct office sheet"
                        )
                    })

    # Rebuild missing — remove matched empnos and deduplicate by EmpNo per bucket
    seen_buckets = {}  # sheet_key → set of EmpNos already added
    new_missing  = []
    for bucket in missing:
        sheet_key   = bucket["sheet"]
        seen_empnos = seen_buckets.setdefault(sheet_key, set())
        new_rows    = []
        for row in bucket["rows"]:
            emp = row.get("EmpNo", "").strip()
            if emp in matched_empnos:
                continue  # already shown as WRONG OFFICE
            if emp in seen_empnos:
                continue  # duplicate from second parse pass
            seen_empnos.add(emp)
            new_rows.append(row)
        if new_rows:
            new_missing.append({"sheet": sheet_key, "rows": new_rows})

    # Deduplicate wrong office rows — keep unique EmpNo + Detail combos
    seen_combos  = set()
    deduped_rows = []
    for row in wrong_office_rows:
        key = (row["EmpNo"], row["Detail"])
        if key not in seen_combos:
            seen_combos.add(key)
            deduped_rows.append(row)

    if deduped_rows:
        new_missing.insert(0, {
            "sheet": "Wrong Office Employees",
            "rows":  deduped_rows
        })

    parsed["missing"] = new_missing
    return parsed


def parse_all_groups() -> list[dict[str, Any]]:
    """Parse all output files and attach group name to each result."""
    results = []
    for group in TEST_GROUPS:
        if not Path(group["output_file"]).exists():
            results.append({"name": group["name"], "passed": [], "failed": [],
                             "mismatches": [], "missing": [], "other_errors": [],
                             "error": "Output file not found"})
            continue
        parsed         = parse_output_file(group["output_file"])
        parsed         = detect_wrong_office(parsed)
        parsed["name"] = group["name"]
        results.append(parsed)
    return results


def get_report_name() -> str:
    """Read FIXTURE_FILE from the test file and derive the report name."""
    try:
        with open(TEST_FILE, encoding="utf-8") as f:
            for line in f:
                m = re.search(r'FIXTURE_FILE\s*=\s*["\'].*?([^/\\]+\.xlsx)["\']', line)
                if m:
                    month = m.group(1).replace("Utilization_", "").replace(".xlsx", "")
                    return f"utilization_failures_report_{month}"
    except Exception:
        pass
    return f"utilization_failures_report_{date.today().strftime('%Y%m')}"


# ==========================================
# STEP 3A — EXCEL REPORT
# ==========================================

def generate_excel_report(results: list[dict[str, Any]], report_name: str) -> None:
    """Generate an Excel report with one sheet per test group."""
    try:
        from openpyxl import Workbook
        from openpyxl.styles import PatternFill, Font, Border, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        print("  [SKIP] openpyxl not installed. Run: pip install openpyxl")
        return

    wb = Workbook()
    wb.remove(wb.active)

    # Styles
    red_fill    = PatternFill("solid", fgColor="FFC7CE")
    diag_fill   = PatternFill("solid", fgColor="FFF9C4")  # light yellow for diagnostic rows
    header_fill = PatternFill("solid", fgColor="2F5496")
    header_font = Font(color="FFFFFF", bold=True)
    bold_font   = Font(bold=True)
    title_font  = Font(bold=True, size=13)
    thin        = Side(style="thin")
    border      = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Diagnostic query setup — derive date range from report name (e.g. utilization_failures_report_202603)
    diag_conn    = None
    start_date   = None
    end_date     = None
    period_yyyymm = None
    m_date = re.search(r'(\d{4})(\d{2})$', report_name)
    if m_date:
        year, month   = int(m_date.group(1)), int(m_date.group(2))
        last_day      = calendar.monthrange(year, month)[1]
        start_date    = f"{year}-{month:02d}-01"
        end_date      = f"{year}-{month:02d}-{last_day}"
        period_yyyymm = int(f"{year}{month:02d}")
    try:
        from cornerstone_automation.utils.db_utils import get_db_connection_from_env, select_query as db_select
        from cornerstone_automation.sqls.loader import load_query
        diag_conn = get_db_connection_from_env("SQLT1COFIN", "ReportDevl", trusted_connection=True)
    except Exception as e:
        print(f"  [WARN] Diagnostic DB connection unavailable: {e}")

    def set_header_row(ws, values):
        ws.append(values)
        row = ws.max_row
        for col_idx in range(1, len(values) + 1):
            cell = ws.cell(row, col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.border = border

    def auto_width(ws):
        for col in ws.columns:
            max_len = max((len(str(cell.value or "")) for cell in col), default=10)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 3, 55)

    def _write_inline_diagnostic(ws, df, row_num, start_col, header_row_num):
        """Append diagnostic results inline as 'ColumnName: value' cells on the same row."""
        if df is None or df.empty:
            return
        for col_offset, (col_name, value) in enumerate(zip(df.columns, df.iloc[0])):
            cell = ws.cell(row_num, start_col + 1 + col_offset)
            cell.value = f"{col_name}: {value}"
            cell.fill  = diag_fill

    def write_diagnostic(ws, row_data, row_num, num_cols, header_row_num):
        """Run a diagnostic query and append results inline on the same row."""
        if not diag_conn:
            return
        empno = row_data.get("EmpNo", "").strip()
        if not empno:
            return
        row_type = row_data.get("Type", "")
        try:
            # Resolve Empl_uno from employee code first
            sql_uno = load_query("employee_details", "get_empl_uno_by_employee_code")
            sql_uno = sql_uno.replace(":employee_code", "?")
            rows    = db_select(diag_conn, sql_uno, params=(empno,))
            if not rows:
                print(f"  [WARN] No Empl_uno found for EmpNo={empno}, skipping diagnostic")
                return
            empl_uno = rows[0][0]

            if row_type == "MISSING IN DB" and start_date:
                sql = load_query("ardent_queries", "employee_billable_hours_by_office")
                sql = sql.replace(":start_date", "?").replace(":end_date", "?").replace(":empno", "?")
                df  = db_select(diag_conn, sql, params=(start_date, end_date, empl_uno), as_dataframe=True)
                _write_inline_diagnostic(ws, df, row_num, num_cols, header_row_num)

            elif row_type == "MISSING IN XLS" and period_yyyymm:
                sql = load_query("target_daily_queries", "employee_target_vs_actual_hours")
                sql = sql.replace(":empno", "?").replace(":period_start", "?").replace(":period_end", "?")
                df  = db_select(diag_conn, sql, params=(empl_uno, period_yyyymm, period_yyyymm), as_dataframe=True)
                _write_inline_diagnostic(ws, df, row_num, num_cols, header_row_num)

        except Exception as e:
            print(f"  [WARN] Diagnostic failed for EmpNo={empno}: {e}")

    def write_bucket_section(ws, title, buckets, cols, row_callback=None):
        """Write a titled section of bucketed rows as red-highlighted tables, one per sheet."""
        ws.append([title])
        ws.cell(ws.max_row, 1).font = bold_font
        ws.append([])
        for bucket in buckets:
            ws.append([f"Sheet: {bucket['sheet']}"])
            ws.cell(ws.max_row, 1).font = bold_font
            set_header_row(ws, cols)
            header_row_num = ws.max_row
            for row_data in bucket["rows"]:
                ws.append([row_data.get(c, "") for c in cols])
                row_num = ws.max_row
                for col_idx in range(1, len(cols) + 1):
                    ws.cell(row_num, col_idx).fill   = red_fill
                    ws.cell(row_num, col_idx).border = border
                if row_callback:
                    row_callback(ws, row_data, row_num, len(cols), header_row_num)
            ws.append([])

    # ---- One sheet per group ----
    for r in results:
        sheet_name = r["name"][:31]
        ws = wb.create_sheet(sheet_name)
        passed = len(r.get("passed", []))
        failed = len(r.get("failed", []))

        ws.append([r["name"]])
        ws["A1"].font = title_font
        ws.append([])

        # Value mismatch tables
        for block in r.get("mismatches", []):
            ws.append([f"Sheet: {block['sheet']}"])
            ws.cell(ws.max_row, 1).font = bold_font
            set_header_row(ws, block["columns"])
            for row_data in block["rows"]:
                ws.append([row_data.get(c, "") for c in block["columns"]])
                row_num = ws.max_row
                for col_idx in range(1, len(block["columns"]) + 1):
                    ws.cell(row_num, col_idx).fill   = red_fill
                    ws.cell(row_num, col_idx).border = border
            ws.append([])

        if r.get("missing"):
            write_bucket_section(ws, "MISSING ROWS", r["missing"], MISSING_COLS, row_callback=write_diagnostic)

        if r.get("other_errors"):
            write_bucket_section(ws, "FORMAT ERRORS", r["other_errors"], FORMAT_ERROR_COLS)

        # Write pass summaries
        if r.get("pass_summaries"):
            ws.append([])
            ws.append(["PASSED CHECKS"])
            ws.cell(ws.max_row, 1).font = bold_font
            ws.append([])
            for summary in r["pass_summaries"]:
                ws.append([summary])
                row_num = ws.max_row
                green_fill = PatternFill("solid", fgColor="C6EFCE")
                ws.cell(row_num, 1).fill   = green_fill
                ws.cell(row_num, 1).border = border
            ws.append([])

        auto_width(ws)

    if diag_conn:
        diag_conn.close()

    out_path = OUTPUT_DIR / f"{report_name}.xlsx"
    wb.save(out_path)
    print(f"  Excel report: {out_path}")


# ==========================================
# STEP 3B — HTML REPORT
# ==========================================

def generate_html_report(results: list[dict[str, Any]], report_name: str) -> None:
    """Generate a self-contained, collapsible HTML report."""
    run_date      = date.today().strftime("%Y-%m-%d")
    total_passed  = sum(len(r.get("passed", [])) for r in results)
    total_failed  = sum(len(r.get("failed", [])) for r in results)
    overall       = "PASS" if total_failed == 0 else "FAIL"
    overall_color = "#27ae60" if overall == "PASS" else "#e74c3c"

    def badge(status):
        color = "#27ae60" if status == "PASS" else "#e74c3c"
        return (f'<span style="background:{color};color:white;padding:2px 10px;'
                f'border-radius:4px;font-weight:bold;font-size:0.85em">{status}</span>')

    def bucket_section_html(title, buckets, cols, count_label):
        html = f'<p class="sheet-label"><strong>{title}</strong></p>'
        for bucket in buckets:
            headers = "".join(f"<th>{c}</th>" for c in cols)
            body    = "".join(
                "<tr>" + "".join(f"<td>{row.get(c, '')}</td>" for c in cols) + "</tr>"
                for row in bucket["rows"]
            )
            html += (
                f'<p class="sheet-label">Sheet: <strong>{bucket["sheet"]}</strong>'
                f'&nbsp;({len(bucket["rows"])} {count_label})</p>'
                f"<table><thead><tr>{headers}</tr></thead><tbody>{body}</tbody></table>"
            )
        return html

    def mismatch_table_html(block):
        cols    = block["columns"]
        headers = "".join(f"<th>{c}</th>" for c in cols)
        body    = "".join(
            "<tr>" + "".join(f"<td>{row.get(c, '')}</td>" for c in cols) + "</tr>"
            for row in block["rows"]
        )
        return f"""
            <p class="sheet-label">Sheet: <strong>{block['sheet']}</strong>
            &nbsp;({len(block['rows'])} mismatch(es))</p>
            <table><thead><tr>{headers}</tr></thead><tbody>{body}</tbody></table>"""

    group_sections = ""
    for r in results:
        passed   = len(r.get("passed", []))
        failed   = len(r.get("failed", []))
        status   = "PASS" if failed == 0 else "FAIL"
        bg_color = "#eafaf1" if status == "PASS" else "#fdedec"
        border_c = "#27ae60" if status == "PASS" else "#e74c3c"

        body_html = ""

        for block in r.get("mismatches", []):
            body_html += mismatch_table_html(block)

        if r.get("missing"):
            body_html += bucket_section_html("Missing Rows", r["missing"], MISSING_COLS, "missing")

        if r.get("other_errors"):
            body_html += bucket_section_html("Format Errors", r["other_errors"], FORMAT_ERROR_COLS, "error(s)")

        # Add pass summaries if any
        pass_summaries = r.get("pass_summaries", [])
        if pass_summaries:
            pass_rows = "".join(
                f"<tr><td>&#10003; {s}</td></tr>"
                for s in pass_summaries
            )
            body_html += f"""
                <p class="sheet-label"><strong>Passed Checks</strong></p>
                <table>
                    <thead><tr><th>Check</th></tr></thead>
                    <tbody style="background:#eafaf1">{pass_rows}</tbody>
                </table>"""

        if not body_html:
            body_html = "<p class='all-pass'>&#10003; All checks passed.</p>"

        group_sections += f"""
        <details open>
          <summary style="background:{bg_color};border-left:5px solid {border_c};
                          padding:10px 16px;cursor:pointer;font-size:1.05em;font-weight:bold">
            {r['name']} &nbsp;&mdash;&nbsp; Passed: {passed} &nbsp;|&nbsp; Failed: {failed}
            &nbsp;&nbsp;{badge(status)}
          </summary>
          <div class="group-body" style="border:1px solid {border_c};border-top:none">
            {body_html}
          </div>
        </details>"""

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <title>Utilization QA — {report_name}</title>
  <style>
    body        {{ font-family: Arial, sans-serif; margin: 30px; color: #333; background: #f9f9f9; }}
    h1          {{ color: #2c3e50; margin-bottom: 5px; }}
    .summary    {{ background: white; border: 1px solid #ddd; border-radius: 6px;
                   padding: 15px 20px; margin-bottom: 25px; font-size: 0.95em; }}
    .summary span {{ margin-right: 20px; }}
    details      {{ margin-bottom: 10px; border-radius: 4px; overflow: hidden; }}
    summary      {{ list-style: none; user-select: none; }}
    summary::-webkit-details-marker {{ display: none; }}
    .group-body  {{ padding: 15px 20px; background: white; }}
    table        {{ border-collapse: collapse; width: 100%; margin-bottom: 15px;
                   font-size: 0.88em; }}
    th           {{ background: #2f5496; color: white; padding: 7px 12px; text-align: left; }}
    td           {{ padding: 6px 12px; border: 1px solid #ddd; }}
    tr:nth-child(even) td {{ background: #fef9f9; }}
    tr:nth-child(odd)  td {{ background: #fff; }}
    .sheet-label {{ margin: 12px 0 4px; color: #555; }}
    .all-pass    {{ color: #27ae60; font-weight: bold; }}
  </style>
</head>
<body>
  <h1>Utilization QA Report</h1>
  <div class="summary">
    <span><strong>Report:</strong> {report_name}</span>
    <span><strong>Run Date:</strong> {run_date}</span>
    <span><strong>Total Passed:</strong> {total_passed}</span>
    <span><strong>Total Failed:</strong> {total_failed}</span>
    <span><strong>Overall:</strong>
      <span style="color:{overall_color};font-weight:bold">{overall}</span>
    </span>
  </div>
  {group_sections}
</body>
</html>"""

    out_path = OUTPUT_DIR / f"{report_name}.html"
    out_path.write_text(html, encoding="utf-8")
    print(f"  HTML  report: {out_path}")


# ==========================================
# MAIN
# ==========================================

if __name__ == "__main__":
    print("=" * 55)
    print("  UTILIZATION QA TEST RUNNER")
    print("=" * 55)

    print("\n[1/3] Running tests...")
    run_tests()

    print("\n[2/3] Parsing output files...")
    results = parse_all_groups()

    # DEBUG — check pass_summaries
    for r in results:
        print(f"  {r['name']}: {len(r.get('pass_summaries', []))} pass summaries")

    report_name = get_report_name()
    print(f"\n[3/3] Generating reports ({report_name})...")
    generate_excel_report(results, report_name)
    generate_html_report(results, report_name)

    total_failed = sum(len(r.get("failed", [])) for r in results)
    print("\n" + "=" * 55)
    if total_failed == 0:
        print("  ALL TESTS PASSED")
    else:
        print(f"  {total_failed} TEST(S) FAILED — check reports in {OUTPUT_DIR}")
    print("=" * 55)
