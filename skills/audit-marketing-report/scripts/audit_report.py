#!/usr/bin/env python3
"""Read-only consistency audit for marketing performance reports."""

from __future__ import annotations

import argparse
import csv
import json
import math
import re
import sys
from pathlib import Path
from typing import Any


CORE_KEYS = ("impressions", "clicks", "cost", "purchases", "revenue")
DERIVED = {
    "ctr": ("clicks", "impressions"),
    "cpc": ("cost", "clicks"),
    "cart_cvr": ("carts", "clicks"),
    "cart_cpa": ("cost", "carts"),
    "purchase_cvr": ("purchases", "clicks"),
    "purchase_cpa": ("cost", "purchases"),
    "aov": ("revenue", "purchases"),
    "roas": ("revenue", "cost"),
}
RATE_KEYS = {"ctr", "cart_cvr", "purchase_cvr", "roas"}


def norm(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).lower().replace("％", "%").replace("–", "-").replace("−", "-")
    return re.sub(r"[\s_]+", "", text)


def number(value: Any) -> float | None:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value) if math.isfinite(float(value)) else None
    text = str(value).strip().replace(",", "").replace("원", "").replace("건", "")
    if text in {"", "-", "—", "n/a", "N/A"}:
        return None
    percent = text.endswith("%")
    if percent:
        text = text[:-1]
    try:
        parsed = float(text)
        return parsed / 100 if percent else parsed
    except ValueError:
        return None


def header_key(value: Any) -> str | None:
    n = norm(value)
    exact = {
        "구분": "label",
        "노출": "impressions",
        "클릭": "clicks",
        "ctr": "ctr",
        "cpc": "cpc",
        "장바구니": "carts",
        "장바구니cvr": "cart_cvr",
        "장바구니cpa": "cart_cpa",
        "구매": "purchases",
        "구매cvr": "purchase_cvr",
        "구매cpa": "purchase_cpa",
        "구매전환값": "revenue",
        "매출": "revenue",
        "객단가": "aov",
        "roas": "roas",
    }
    if n in exact:
        return exact[n]
    if "총비용" in n and ("vat-" in n or "vat별도" in n or "+" not in n):
        return "cost"
    if "총비용" in n and ("vat+" in n or "마크업+" in n):
        return "cost_gross"
    return None


def trim(rows: list[list[Any]]) -> list[list[Any]]:
    while rows and not any(v not in (None, "") for v in rows[-1]):
        rows.pop()
    width = max((max((i + 1 for i, v in enumerate(row) if v not in (None, "")), default=0) for row in rows), default=0)
    return [row[:width] + [None] * max(0, width - len(row)) for row in rows]


def audit_sheet_names(names: list[str]) -> list[str]:
    wanted = {
        "요약", "summary", "report", "dashboard",
        "코멘트", "comment", "comments",
    }
    selected = [name for name in names if norm(name) in wanted]
    return selected or names[:1]


def load_xlsx(path: Path) -> dict[str, list[list[Any]]]:
    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        selected = set(audit_sheet_names(wb.sheetnames))
        return {
            ws.title: trim([list(row) for row in ws.iter_rows(values_only=True)])
            for ws in wb.worksheets if ws.title in selected
        }
    finally:
        wb.close()


def load_xlsb(path: Path) -> dict[str, list[list[Any]]]:
    candidates = [path.parent / "analysis_output" / "pylibs", Path(__file__).parent / "vendor"]
    for candidate in candidates:
        if candidate.exists():
            sys.path.insert(0, str(candidate))
    try:
        from pyxlsb import open_workbook
    except ImportError as exc:
        raise RuntimeError(
            "XLSB reading requires pyxlsb. Install pyxlsb or convert a copy to XLSX without overwriting the source."
        ) from exc

    result: dict[str, list[list[Any]]] = {}
    with open_workbook(path) as wb:
        for sheet_name in audit_sheet_names(list(wb.sheets)):
            with wb.get_sheet(sheet_name) as sheet:
                result[sheet_name] = trim([[cell.v for cell in row] for row in sheet.rows()])
    return result


def load_delimited(path: Path) -> dict[str, list[list[Any]]]:
    delimiter = "\t" if path.suffix.lower() == ".tsv" else ","
    for encoding in ("utf-8-sig", "cp949", "utf-8"):
        try:
            with path.open("r", encoding=encoding, newline="") as handle:
                return {path.stem: trim([list(row) for row in csv.reader(handle, delimiter=delimiter)])}
        except UnicodeDecodeError:
            continue
    raise RuntimeError("Could not decode the delimited file.")


def load_report(path: Path) -> dict[str, list[list[Any]]]:
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        return load_xlsx(path)
    if suffix == ".xlsb":
        return load_xlsb(path)
    if suffix in {".csv", ".tsv"}:
        return load_delimited(path)
    raise RuntimeError(f"Unsupported report type: {suffix}")


def title_before(rows: list[list[Any]], header_index: int) -> str:
    for idx in range(header_index - 1, max(-1, header_index - 8), -1):
        texts = [str(v).strip() for v in rows[idx] if isinstance(v, str) and v.strip()]
        if texts:
            return " | ".join(texts)
    return f"Table at row {header_index + 1}"


def detect_tables(sheet: str, rows: list[list[Any]]) -> list[dict[str, Any]]:
    tables: list[dict[str, Any]] = []
    for idx, row in enumerate(rows):
        mapping: dict[str, int] = {}
        for col, value in enumerate(row):
            key = header_key(value)
            if key and key not in mapping:
                mapping[key] = col
        if "label" not in mapping or sum(k in mapping for k in CORE_KEYS) < 4:
            continue
        data: list[dict[str, Any]] = []
        blanks = 0
        for ridx in range(idx + 1, min(len(rows), idx + 250)):
            source = rows[ridx]
            label = source[mapping["label"]] if mapping["label"] < len(source) else None
            if header_key(label) == "label":
                break
            if label in (None, ""):
                blanks += 1
                if blanks >= 2:
                    break
                continue
            blanks = 0
            if isinstance(label, str) and label.strip().startswith("▶"):
                break
            metrics = {
                key: number(source[col]) if col < len(source) else None
                for key, col in mapping.items()
                if key != "label"
            }
            if any(v is not None for v in metrics.values()):
                data.append({"row": ridx + 1, "label": str(label).strip(), "metrics": metrics})
        if data:
            tables.append(
                {
                    "sheet": sheet,
                    "title": title_before(rows, idx),
                    "header_row": idx + 1,
                    "mapping": mapping,
                    "rows": data,
                }
            )
    return tables


def close_enough(actual: float, expected: float, relative: float = 0.005, absolute: float = 1e-9) -> bool:
    return abs(actual - expected) <= max(absolute, relative * max(abs(actual), abs(expected), 1.0))


def scaled_match(actual: float, expected: float) -> bool:
    return any(close_enough(actual, expected * scale) for scale in (1.0, 100.0, 0.01))


def add_finding(findings: list[dict[str, Any]], severity: str, code: str, location: str, message: str,
                observed: Any = None, expected: Any = None, action: str | None = None) -> None:
    finding = {"severity": severity, "code": code, "location": location, "message": message}
    if observed is not None:
        finding["observed"] = observed
    if expected is not None:
        finding["expected"] = expected
    if action:
        finding["action"] = action
    findings.append(finding)


def check_row_formulas(table: dict[str, Any], record: dict[str, Any], findings: list[dict[str, Any]]) -> None:
    metrics = record["metrics"]
    location = f"{table['sheet']}!row {record['row']} ({record['label']})"
    impressions = metrics.get("impressions")
    clicks = metrics.get("clicks")
    carts = metrics.get("carts")
    purchases = metrics.get("purchases")
    cost = metrics.get("cost")
    revenue = metrics.get("revenue")
    if impressions == 0 and clicks not in (None, 0):
        add_finding(findings, "error", "CLICKS_WITHOUT_IMPRESSIONS", location,
                    "Clicks are nonzero while impressions are zero.", observed=clicks, expected=0,
                    action="Check source joins, period filters, and attribution fields.")
    no_click_conversion = clicks == 0 and any(value not in (None, 0) for value in (carts, purchases))
    no_spend_revenue = cost == 0 and any(value not in (None, 0) for value in (purchases, revenue))
    if no_click_conversion or no_spend_revenue:
        add_finding(findings, "warning", "ATTRIBUTION_CARRYOVER", location,
                    "Conversions or revenue remain while current-period delivery/spend is zero; delayed attribution may exist.",
                    observed={"clicks": clicks, "cost": cost, "carts": carts, "purchases": purchases, "revenue": revenue},
                    expected="Confirm attribution window",
                    action="Treat zero-denominator efficiency as undefined and exclude this row from CVR/CPA/ROAS rankings.")
    for key, (numerator_key, denominator_key) in DERIVED.items():
        actual = metrics.get(key)
        numerator = metrics.get(numerator_key)
        denominator = metrics.get(denominator_key)
        if actual is None or numerator is None or denominator is None:
            continue
        if denominator == 0:
            continue
        expected = numerator / denominator
        if not scaled_match(actual, expected):
            add_finding(
                findings, "error", "KPI_FORMULA_MISMATCH", location,
                f"{key} does not reconcile to {numerator_key}/{denominator_key}.",
                observed=actual, expected=expected, action="Correct the formula or the underlying inputs before drafting final comments."
            )
    net = metrics.get("cost")
    gross = metrics.get("cost_gross")
    if net not in (None, 0) and gross is not None and not close_enough(gross, net * 1.1, relative=0.01, absolute=1):
        add_finding(
            findings, "warning", "VAT_MARKUP_VARIANCE", location,
            "VAT/markup-inclusive cost is not 1.1 times base cost.", observed=gross, expected=net * 1.1,
            action="Confirm the markup rule and the cost basis used by CPC, CPA, and ROAS."
        )


def weekly_context(tables: list[dict[str, Any]]) -> tuple[dict[str, Any] | None, dict[str, Any] | None, dict[str, Any] | None]:
    pattern = re.compile(r"\d{1,2}월\s*\d주차")
    candidates = []
    for table in tables:
        periods = [row for row in table["rows"] if pattern.search(norm(row["label"]))]
        if len(periods) >= 2:
            candidates.append((table, periods))
    if not candidates:
        return None, None, None
    table, periods = candidates[0]
    return table, periods[-2], periods[-1]


def find_wow(rows: list[list[Any]], current_row: int, label_col: int) -> dict[str, Any] | None:
    for ridx in range(current_row, min(len(rows), current_row + 10)):
        row = rows[ridx]
        label = row[label_col] if label_col < len(row) else None
        if norm(label) in {"wow", "전주대비"}:
            return {"row": ridx + 1, "values": row}
    return None


def check_wow(table: dict[str, Any], previous: dict[str, Any], current: dict[str, Any], sheet_rows: list[list[Any]], findings: list[dict[str, Any]]) -> None:
    wow = find_wow(sheet_rows, current["row"], table["mapping"]["label"])
    if not wow:
        add_finding(findings, "warning", "WOW_ROW_MISSING", f"{table['sheet']} near row {current['row']}",
                    "No WoW row was found near the current weekly row.", action="Add or refresh the WoW calculation row.")
        return
    for key, col in table["mapping"].items():
        if key == "label" or col >= len(wow["values"]):
            continue
        actual = number(wow["values"][col])
        prev = previous["metrics"].get(key)
        curr = current["metrics"].get(key)
        if actual is None or prev is None or curr is None:
            continue
        if key in RATE_KEYS:
            expected = curr - prev
        elif prev == 0:
            continue
        else:
            expected = curr / prev - 1
        if not scaled_match(actual, expected):
            add_finding(
                findings, "error", "WOW_MISMATCH", f"{table['sheet']}!row {wow['row']} ({key})",
                "WoW value does not match the workbook convention.", observed=actual, expected=expected,
                action="Refresh or correct the WoW formula and verify percent versus percentage-point wording."
            )


def compare_totals(current: dict[str, Any], weekly_table: dict[str, Any], tables: list[dict[str, Any]], findings: list[dict[str, Any]]) -> None:
    for table in tables:
        if table is weekly_table:
            continue
        table_title = norm(table["title"])
        if "일자별" in table_title or "daily" in table_title:
            # Daily tables in the reference workbook are month-to-date history,
            # so their grand totals do not claim the weekly headline's scope.
            continue
        totals = [row for row in table["rows"] if norm(row["label"]) in {"총합계", "합계", "total"}]
        for total in totals:
            mismatches = []
            for key in CORE_KEYS:
                left = current["metrics"].get(key)
                right = total["metrics"].get(key)
                if left is None or right is None:
                    continue
                if not close_enough(left, right, relative=0.005, absolute=0.5):
                    mismatches.append({"metric": key, "weekly": left, "section_total": right})
            if mismatches:
                add_finding(
                    findings, "critical", "CROSS_TOTAL_MISMATCH",
                    f"{table['sheet']}!row {total['row']} ({table['title']})",
                    "Section total does not match the current weekly headline for the same apparent scope.",
                    observed=mismatches, expected="Match current weekly headline",
                    action="Check the section date filter, pivot refresh, duplicate rows, and cumulative-period leakage."
                )


def check_comment(sheets: dict[str, list[list[Any]]], current_label: str, findings: list[dict[str, Any]]) -> None:
    comment_sheet = next((name for name in sheets if norm(name) in {"코멘트", "comment", "comments"}), None)
    if not comment_sheet:
        add_finding(findings, "info", "COMMENT_SHEET_MISSING", "workbook", "No comment/history sheet was found.")
        return
    target = norm(current_label)
    for ridx, row in enumerate(sheets[comment_sheet], start=1):
        for cidx, value in enumerate(row):
            if target and target in norm(value):
                following = [str(v).strip() for v in row[cidx + 1:] if v not in (None, "")]
                if not following or max(map(len, following), default=0) < 30:
                    add_finding(
                        findings, "warning", "CURRENT_COMMENT_MISSING", f"{comment_sheet}!row {ridx}",
                        f"The current period label '{current_label}' exists but its comment is blank.",
                        action="Draft the current-period comment after resolving blocking data issues."
                    )
                return
    add_finding(findings, "warning", "CURRENT_PERIOD_NOT_IN_COMMENT_SHEET", comment_sheet,
                f"The current period '{current_label}' was not found in the comment sheet.",
                action="Add the period label and draft only after the audit gate is resolved.")


def audit(path: Path) -> dict[str, Any]:
    sheets = load_report(path)
    findings: list[dict[str, Any]] = []
    summary_name = next((name for name in sheets if norm(name) in {"요약", "summary", "report", "dashboard"}), None)
    if not summary_name:
        summary_name = next(iter(sheets), None)
        add_finding(findings, "warning", "SUMMARY_SHEET_GUESSED", summary_name or "workbook",
                    "A canonical summary sheet was not found; the first sheet was used.")
    if not summary_name:
        raise RuntimeError("The workbook contains no readable sheets.")

    tables = detect_tables(summary_name, sheets[summary_name])
    if not tables:
        add_finding(findings, "critical", "NO_METRIC_TABLES", summary_name,
                    "No KPI tables with the expected marketing schema were detected.",
                    action="Confirm the report layout or provide the source-data schema.")
    for table in tables:
        for record in table["rows"]:
            if norm(record["label"]) not in {"wow", "mom", "전주대비", "전월대비"}:
                check_row_formulas(table, record, findings)

    weekly_table, previous, current = weekly_context(tables)
    if not current or not previous or not weekly_table:
        add_finding(findings, "critical", "WEEKLY_CONTEXT_MISSING", summary_name,
                    "Could not identify both previous and current weekly rows.",
                    action="Confirm the target period and weekly comparison table.")
        current_summary = None
        previous_summary = None
    else:
        compare_totals(current, weekly_table, tables, findings)
        check_wow(weekly_table, previous, current, sheets[summary_name], findings)
        check_comment(sheets, current["label"], findings)
        current_summary = {"label": current["label"], **current["metrics"]}
        previous_summary = {"label": previous["label"], **previous["metrics"]}

    severities = {f["severity"] for f in findings}
    status = "FAIL" if severities & {"critical", "error"} else "WARN" if "warning" in severities else "PASS"
    return {
        "file": str(path.resolve()),
        "status": status,
        "sheet_count": len(sheets),
        "summary_sheet": summary_name,
        "detected_tables": len(tables),
        "previous_period": previous_summary,
        "current_period": current_summary,
        "finding_counts": {level: sum(f["severity"] == level for f in findings) for level in ("critical", "error", "warning", "info")},
        "findings": findings,
    }


def fmt(value: Any) -> str:
    if isinstance(value, float):
        return f"{value:,.6g}"
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    return str(value)


def as_markdown(result: dict[str, Any]) -> str:
    lines = [f"# Report audit: {result['status']}", "", f"- File: `{result['file']}`",
             f"- Summary sheet: `{result['summary_sheet']}`", f"- Detected KPI tables: {result['detected_tables']}"]
    if result.get("current_period"):
        lines.extend(["", "## Current period", ""])
        lines.append("- " + ", ".join(f"{k}={fmt(v)}" for k, v in result["current_period"].items() if v is not None))
    lines.extend(["", "## Findings", ""])
    if not result["findings"]:
        lines.append("- None")
    for finding in result["findings"]:
        line = f"- **{finding['severity'].upper()} {finding['code']}** — {finding['location']}: {finding['message']}"
        if "observed" in finding:
            line += f" Observed: {fmt(finding['observed'])}."
        if "expected" in finding:
            line += f" Expected: {fmt(finding['expected'])}."
        if finding.get("action"):
            line += f" Action: {finding['action']}"
        lines.append(line)
    return "\n".join(lines)


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("report", type=Path)
    parser.add_argument("--format", choices=("json", "markdown"), default="json")
    args = parser.parse_args()
    if not args.report.exists():
        parser.error(f"Report not found: {args.report}")
    try:
        result = audit(args.report)
    except Exception as exc:
        print(json.dumps({"status": "ERROR", "error": str(exc)}, ensure_ascii=False) if args.format == "json" else f"# Report audit: ERROR\n\n{exc}")
        return 2
    print(json.dumps(result, ensure_ascii=False, indent=2) if args.format == "json" else as_markdown(result))
    # A report-level FAIL is a successful audit result, not a script failure.
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
