#!/usr/bin/env python3
"""
Sync local Douyin Compass / Qianchuan shop reports into Feishu Base.

Default mode is dry-run. Add --apply to write records and optionally --fix-formulas
to rewrite copied monthly summary formulas to the current month tables.
"""

from __future__ import annotations

import argparse
import json
import pathlib
import re
import subprocess
import sys
from collections import defaultdict
from dataclasses import dataclass
from typing import Any

import pandas as pd


ROOT = pathlib.Path(__file__).resolve().parents[1]
DEFAULT_REPORT_DIR = pathlib.Path.home() / "Desktop" / "店铺数据报表"
LARK_CLI = ROOT / "bin" / "lark-cli"


CONFIG: dict[str, Any] = {
    "protein": {
        "base_token": "QKqrbSMrCahsk9sXOo0c2E1Hn2c",
        "months": {
            "2026-06": {
                "special": "tblDlE8QL6ZocdOL",
                "flagship": "tblGQAq865jWqS8v",
                "daily_total": "tblS737CQgNzHjmz",
            },
            "2026-07": {
                "special": "tblDxx8kczymwJwI",
                "flagship": "tblH2rR2cbwe03Sg",
                "daily_total": "tbln0drSuewTRyFU",
                "special_monthly": "tbl73wlYDPyuJ0i9",
                "flagship_monthly": "tblJpSXwFLvY08Sm",
                "sales_monthly": "tblkSkNdNsmyQEx5",
            },
        },
        "natural_fields": {"special": "fldob1CDyn", "flagship": "fldcd7mxOm"},
    },
    "tea": {
        "base_token": "JGxLbPzsCahGWVsj9eOcSYZBnHh",
        "months": {
            "2026-07": {
                "daily": "tblZXwlJHHf30Hbw",
                "monthly": "tbl1rnslu6TLqVFl",
            }
        },
    },
}


SUMMARY_FORMULA_FIELDS = {
    "tea_monthly": {
        "flda9wcl1M": ("视频退款金额", "fldHyCBusL"),
        "fldLDuCQ36": ("退款金额", "fld7UfbCSY"),
        "fldFhDQbb4": ("视频GMV", "fldO55Pk1C"),
        "fldxcbOojX": ("直播GMV", "fldbqT042u"),
        "fldvMpfLtI": ("直播投放金额", "fld66X3DOC"),
        "fldEld9LNY": ("GMV", "fldbIu2oWz"),
        "fldwER8bgB": ("直播退款金额", "fld9jqa5Rk"),
        "fldNbylRbn": ("广告投放金额", "fldrEIgyRj"),
    },
    "protein_flagship_monthly": {
        "fld6QsUp83": ("视频GMV", "fld6QsUp83"),
        "fldmDEtXt1": ("退款金额", "fldmDEtXt1"),
        "fldrQzjUSS": ("商品投放金额", "fldrQzjUSS"),
        "fldhO7fzhg": ("视频退款金额", "fldhO7fzhg"),
        "fldM4hSnDP": ("直播投放金额", "fldM4hSnDP"),
        "fldW9iDs76": ("直播退款金额", "fldW9iDs76"),
        "fldgqD6fE7": ("GMV", "fldgqD6fE7"),
        "fldEBm1JJ4": ("广告投放金额", "fldEBm1JJ4"),
        "fldYuoZTwo": ("直播GMV", "fldYuoZTwo"),
    },
}


@dataclass
class ReportFiles:
    special_deal: pathlib.Path | None = None
    special_settle: pathlib.Path | None = None
    flagship_deal: pathlib.Path | None = None
    flagship_settle: pathlib.Path | None = None
    tea_deal: pathlib.Path | None = None
    tea_settle: pathlib.Path | None = None
    protein_qianchuan: pathlib.Path | None = None
    tea_qianchuan: pathlib.Path | None = None


def fail(message: str) -> None:
    print(json.dumps({"ok": False, "error": message}, ensure_ascii=False), file=sys.stderr)
    raise SystemExit(1)


def num(value: Any) -> float:
    if pd.isna(value):
        return 0.0
    if isinstance(value, str):
        value = value.replace(",", "").replace("¥", "").strip()
        if value in ("", "--"):
            return 0.0
    return float(value)


def ymd(value: Any) -> str | None:
    if pd.isna(value):
        return None
    text = str(value).strip()
    if re.fullmatch(r"\d{8}", text):
        return text
    try:
        return pd.to_datetime(value).strftime("%Y%m%d")
    except Exception:
        return None


def iso_date(yyyymmdd: str) -> str:
    return f"{yyyymmdd[:4]}-{yyyymmdd[4:6]}-{yyyymmdd[6:]} 00:00:00"


def parse_dates(value: str | None, month: str) -> list[str]:
    if not value:
        start = month.replace("-", "") + "01"
        end = pd.Period(month, freq="M").end_time.strftime("%Y%m%d")
        return list(pd.date_range(start, end).strftime("%Y%m%d"))
    dates: list[str] = []
    for part in value.split(","):
        part = part.strip()
        if ":" in part:
            left, right = part.split(":", 1)
            dates.extend(pd.date_range(left, right).strftime("%Y%m%d"))
        else:
            dates.append(part.replace("-", ""))
    return sorted(set(dates))


def read_sheet(path: pathlib.Path, sheet: str) -> pd.DataFrame:
    try:
        return pd.read_excel(path, sheet_name=sheet)
    except Exception as exc:
        fail(f"读取 {path.name} / {sheet} 失败: {exc}")


def latest_total_gmv(path: pathlib.Path) -> float:
    df = read_sheet(path, "成交概览")
    df["_date"] = df["日期"].map(ymd)
    latest = sorted(d for d in df["_date"].dropna().unique())[-1]
    rows = df[(df["_date"] == latest) & (df["载体类型"] == "全部") & (df["投放时段"] == "不限")]
    return num(rows.iloc[0]["成交金额"]) if not rows.empty else 0.0


def latest_settlement(path: pathlib.Path) -> float:
    df = read_sheet(path, "收支分析")
    df["_date"] = df["日期"].map(ymd)
    latest = sorted(d for d in df["_date"].dropna().unique())[-1]
    rows = df[
        (df["_date"] == latest)
        & (df["经营类型"] == "全店")
        & (df["载体类型"] == "全部")
        & (df["推广时段"] == "不限")
    ]
    return num(rows.iloc[0]["结算金额"]) if not rows.empty else 0.0


def classify_reports(report_dir: pathlib.Path) -> ReportFiles:
    files = ReportFiles()
    for path in sorted(report_dir.glob("*.xlsx")):
        try:
            xl = pd.ExcelFile(path)
        except Exception:
            continue
        sheets = set(xl.sheet_names)
        if "成交概览" in sheets:
            gmv = latest_total_gmv(path)
            if gmv > 100000:
                files.flagship_deal = path
            elif gmv < 20000:
                files.special_deal = path
            else:
                files.tea_deal = path
        elif "收支分析" in sheets:
            settlement = latest_settlement(path)
            if settlement > 100000:
                files.flagship_settle = path
            elif settlement < 20000:
                files.special_settle = path
            else:
                files.tea_settle = path
        elif "Sheet1" in sheets:
            df = pd.read_excel(path, sheet_name="Sheet1", nrows=30)
            joined = " ".join(str(v) for v in df.astype(str).values.ravel())
            if "蛋白粉" in joined or "伊利营养食品" in joined:
                files.protein_qianchuan = path
            elif "茶活力" in joined or "漪象" in joined:
                files.tea_qianchuan = path
    return files


def require_files(project: str, files: ReportFiles) -> None:
    missing: list[str] = []
    if project == "protein":
        for name in ["special_deal", "special_settle", "flagship_deal", "flagship_settle", "protein_qianchuan"]:
            if getattr(files, name) is None:
                missing.append(name)
    if project == "tea":
        for name in ["tea_deal", "tea_settle", "tea_qianchuan"]:
            if getattr(files, name) is None:
                missing.append(name)
    if missing:
        fail("缺少必要报表: " + ", ".join(missing))


def deal_metrics(path: pathlib.Path, wanted_dates: set[str]) -> dict[str, dict[str, Any]]:
    df = read_sheet(path, "成交概览")
    df["_date"] = df["日期"].map(ymd)
    out: dict[str, dict[str, Any]] = {}
    mapping = {
        "全部": ("GMV", "退款金额"),
        "直播": ("直播GMV", "直播退款金额"),
        "短视频": ("视频GMV", "视频退款金额"),
    }
    for date in sorted(wanted_dates):
        day = df[(df["_date"] == date) & (df["投放时段"] == "不限")]
        row: dict[str, Any] = {"日期": iso_date(date)}
        for carrier, (gmv_field, refund_field) in mapping.items():
            hit = day[day["载体类型"] == carrier]
            if hit.empty:
                row[gmv_field] = 0.0
                row[refund_field] = 0.0
            else:
                first = hit.iloc[0]
                row[gmv_field] = round(num(first["成交金额"]), 2)
                row[refund_field] = round(num(first["成交退款金额(支付时间)"]), 2)
        out[date] = row
    return out


def settlement_metrics(path: pathlib.Path, wanted_dates: set[str], include_natural: bool) -> dict[str, dict[str, float]]:
    df = read_sheet(path, "收支分析")
    df["_date"] = df["日期"].map(ymd)
    out: dict[str, dict[str, float]] = defaultdict(lambda: {"自然成交金额": 0.0, "直播投放参考": 0.0})
    for _, row in df.iterrows():
        date = row["_date"]
        if date not in wanted_dates or row.get("经营类型") != "全店":
            continue
        if include_natural and row.get("载体类型") == "全部" and row.get("推广时段") == "非投放时段":
            out[date]["自然成交金额"] = round(num(row.get("结算金额")), 2)
        if row.get("载体类型") == "直播" and row.get("推广时段") == "不限":
            out[date]["直播投放参考"] = num(row.get("投放消耗（店铺被投）"))
    return dict(out)


def qianchuan_metrics(path: pathlib.Path, wanted_dates: set[str], project: str) -> dict[str, dict[str, dict[str, float]]]:
    df = read_sheet(path, "Sheet1")
    df["_date"] = df["日期"].map(ymd)
    out: dict[str, dict[str, dict[str, float]]] = defaultdict(lambda: defaultdict(lambda: {"total": 0.0, "nongrant": 0.0}))
    for _, row in df.iterrows():
        date = row["_date"]
        if date not in wanted_dates:
            continue
        if project == "protein":
            key = str(row["所属组织"])
        else:
            key = "tea"
        out[key][date]["total"] += num(row["账户总消耗"])
        out[key][date]["nongrant"] += num(row["非赠款消耗"])
    return out


def add_spend(
    rows: dict[str, dict[str, Any]],
    settle: dict[str, dict[str, float]],
    spend: dict[str, dict[str, float]],
    include_natural: bool,
) -> dict[str, dict[str, Any]]:
    for date, row in rows.items():
        ad = spend[date]["nongrant"]
        total = spend[date]["total"]
        ratio = ad / total if total else 0.0
        row["广告投放金额"] = round(ad, 2)
        if include_natural:
            row["自然成交金额"] = round(settle.get(date, {}).get("自然成交金额", 0.0), 2)
        row["直播投放金额"] = round(settle.get(date, {}).get("直播投放参考", 0.0) * ratio, 2)
    return rows


def build_payload(project: str, files: ReportFiles, dates: list[str]) -> dict[str, Any]:
    wanted_dates = set(dates)
    if project == "protein":
        qc = qianchuan_metrics(files.protein_qianchuan, wanted_dates, "protein")  # type: ignore[arg-type]
        special = add_spend(
            deal_metrics(files.special_deal, wanted_dates),  # type: ignore[arg-type]
            settlement_metrics(files.special_settle, wanted_dates, True),  # type: ignore[arg-type]
            qc["蛋白粉专卖店"],
            True,
        )
        flagship = add_spend(
            deal_metrics(files.flagship_deal, wanted_dates),  # type: ignore[arg-type]
            settlement_metrics(files.flagship_settle, wanted_dates, True),  # type: ignore[arg-type]
            qc["蛋白粉旗舰店"],
            True,
        )
        return {
            "special": special,
            "flagship": flagship,
            "daily_total": {date: {"日期": iso_date(date)} for date in dates},
        }
    qc = qianchuan_metrics(files.tea_qianchuan, wanted_dates, "tea")  # type: ignore[arg-type]
    daily = add_spend(
        deal_metrics(files.tea_deal, wanted_dates),  # type: ignore[arg-type]
        settlement_metrics(files.tea_settle, wanted_dates, False),  # type: ignore[arg-type]
        qc["tea"],
        False,
    )
    return {"daily": daily}


def run_lark(args: list[str], apply: bool) -> dict[str, Any]:
    cmd = [str(LARK_CLI), "base", *args, "--as", "user"]
    if not apply:
        return {"dry_run": True, "cmd": " ".join(cmd)}
    proc = subprocess.run(cmd, cwd=ROOT, text=True, capture_output=True)
    if proc.returncode != 0:
        fail(f"lark-cli 失败: {' '.join(cmd)}\n{proc.stderr or proc.stdout}")
    try:
        return json.loads(proc.stdout)
    except json.JSONDecodeError:
        return {"raw": proc.stdout}


def fetch_date_records(base_token: str, table_id: str, date_field: str, apply: bool) -> dict[str, str]:
    result = run_lark(
        [
            "+record-list",
            "--base-token",
            base_token,
            "--table-id",
            table_id,
            "--field-id",
            date_field,
            "--limit",
            "200",
            "--format",
            "json",
        ],
        apply,
    )
    if not apply:
        return {}
    data = result.get("data", {})
    rows = data.get("data", [])
    ids = data.get("record_id_list", [])
    out: dict[str, str] = {}
    for record_id, row in zip(ids, rows):
        if not row:
            continue
        date = ymd(row[0])
        if date:
            out[date] = record_id
    return out


def upsert_rows(
    base_token: str,
    table_id: str,
    date_field: str,
    rows: dict[str, dict[str, Any]],
    apply: bool,
) -> dict[str, int]:
    if not apply:
        return {"planned": len(rows), "created": 0, "updated": 0, "remote_lookup_skipped": 1}
    existing = fetch_date_records(base_token, table_id, date_field, apply)
    counts = {"created": 0, "updated": 0, "planned": len(rows)}
    for date, row in sorted(rows.items()):
        args = [
            "+record-upsert",
            "--base-token",
            base_token,
            "--table-id",
            table_id,
            "--json",
            json.dumps(row, ensure_ascii=False, separators=(",", ":")),
        ]
        if date in existing:
            args.extend(["--record-id", existing[date]])
            counts["updated"] += 1
        else:
            counts["created"] += 1
        run_lark(args, apply)
    return counts


def formula_expr(source_table: str, source_field: str) -> str:
    return (
        f'bitable::$table[{source_table}].FILTER(CurrentValue.$column[{source_field}]!="")'
        f".$column[{source_field}].LISTCOMBINE().SUM()"
    )


def update_formula(base_token: str, table_id: str, field_id: str, name: str, expression: str, apply: bool) -> None:
    run_lark(
        [
            "+field-update",
            "--base-token",
            base_token,
            "--table-id",
            table_id,
            "--field-id",
            field_id,
            "--json",
            json.dumps({"type": "formula", "name": name, "expression": expression}, ensure_ascii=False, separators=(",", ":")),
            "--yes",
            "--i-have-read-guide",
        ],
        apply,
    )


def fix_formulas(project: str, month: str, apply: bool) -> int:
    config = CONFIG[project]
    base_token = config["base_token"]
    month_config = config["months"][month]
    changed = 0
    if project == "tea":
        daily_table = month_config["daily"]
        monthly_table = month_config["monthly"]
        for field_id, (name, source_field) in SUMMARY_FORMULA_FIELDS["tea_monthly"].items():
            update_formula(base_token, monthly_table, field_id, name, formula_expr(daily_table, source_field), apply)
            changed += 1
    elif project == "protein" and "flagship_monthly" in month_config:
        source_table = month_config["flagship"]
        monthly_table = month_config["flagship_monthly"]
        for field_id, (name, source_field) in SUMMARY_FORMULA_FIELDS["protein_flagship_monthly"].items():
            update_formula(base_token, monthly_table, field_id, name, formula_expr(source_table, source_field), apply)
            changed += 1
    return changed


def sync(project: str, month: str, dates: list[str], report_dir: pathlib.Path, apply: bool, do_fix_formulas: bool) -> dict[str, Any]:
    files = classify_reports(report_dir)
    require_files(project, files)
    payload = build_payload(project, files, dates)
    project_config = CONFIG[project]
    base_token = project_config["base_token"]
    month_config = project_config["months"].get(month)
    if not month_config:
        fail(f"{project} 缺少 {month} 的表配置")

    summary: dict[str, Any] = {
        "project": project,
        "month": month,
        "dates": dates,
        "mode": "apply" if apply else "dry-run",
        "files": {k: str(v.name) for k, v in files.__dict__.items() if v},
        "tables": month_config,
        "writes": {},
    }

    if project == "protein":
        summary["writes"]["special"] = upsert_rows(base_token, month_config["special"], "日期", payload["special"], apply)
        summary["writes"]["flagship"] = upsert_rows(base_token, month_config["flagship"], "日期", payload["flagship"], apply)
        summary["writes"]["daily_total"] = upsert_rows(base_token, month_config["daily_total"], "日期", payload["daily_total"], apply)
    else:
        summary["writes"]["daily"] = upsert_rows(base_token, month_config["daily"], "日期", payload["daily"], apply)

    if do_fix_formulas:
        summary["formula_updates"] = fix_formulas(project, month, apply)
    return summary


def main() -> None:
    parser = argparse.ArgumentParser(description="Sync shop report Excel files to Feishu Base.")
    parser.add_argument("--project", choices=["protein", "tea"], required=True)
    parser.add_argument("--month", required=True, help="Month like 2026-07")
    parser.add_argument("--dates", help="Comma list or range, e.g. 2026-07-01:2026-07-03,2026-06-29")
    parser.add_argument("--report-dir", default=str(DEFAULT_REPORT_DIR))
    parser.add_argument("--apply", action="store_true", help="Actually write to Feishu. Default is dry-run.")
    parser.add_argument("--fix-formulas", action="store_true", help="Also rewrite monthly summary formulas to current tables.")
    args = parser.parse_args()

    dates = parse_dates(args.dates, args.month)
    result = sync(
        project=args.project,
        month=args.month,
        dates=dates,
        report_dir=pathlib.Path(args.report_dir),
        apply=args.apply,
        do_fix_formulas=args.fix_formulas,
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
