#!/usr/bin/env python3
"""底稿抽样与数据校验引擎 / Workpaper sampling and validation engine.

三个命令：
    demo      生成一套合成账簿与空白底稿模板（无任何客户数据）
    sample    按规则抽样，把样本回填进底稿模板
    validate  跑校验规则，输出异常清单
    run       sample + validate 一起跑

设计约束：
    1. 只读输入、只写输出目录，不改原始账簿。
    2. 所有规则来自 rules.json 的列映射，不绑定任何一家事务所的模板。
    3. 输出必须是"可复核"的：每条异常带规则号、凭证号、可定位说明。

用法：
    python3 workpaper.py demo   --out demo
    python3 workpaper.py run    --ledger demo/ledger.xlsx \
                                --template demo/template.xlsx \
                                --rules config/rules.json --out out
"""
from __future__ import annotations

import argparse
import json
import statistics
from collections import Counter, defaultdict
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------
# 规则
# --------------------------------------------------------------------------

DEFAULT_RULES = {
    "columns": {
        "voucher": "凭证号",
        "date": "日期",
        "account": "科目",
        "summary": "摘要",
        "debit": "借方",
        "credit": "贷方",
        "preparer": "制单人",
        "reviewer": "审核人",
    },
    "period": {"start": "2025-01-01", "end": "2025-12-31"},
    "sample": {"size": 25, "amount_quantile": 0.90, "key_accounts": ["1001", "1122", "2202", "6001"]},
    "checks": {
        "balance": True,
        "required": True,
        "period": True,
        "duplicate": True,
        "sod": True,
        "outlier": True,
        "coverage": True,
    },
    "keywords": ["调整", "冲销", "红字", "重分类", "暂估"],
}


def load_rules(path: str | None) -> dict:
    rules = json.loads(json.dumps(DEFAULT_RULES))  # deep copy
    if path:
        overlay = json.loads(Path(path).read_text(encoding="utf-8"))
        for key, value in overlay.items():
            if isinstance(value, dict) and isinstance(rules.get(key), dict):
                rules[key].update(value)
            else:
                rules[key] = value
    return rules


# --------------------------------------------------------------------------
# 读写
# --------------------------------------------------------------------------

def read_ledger(path: Path, rules: dict) -> list[dict]:
    cols = rules["columns"]
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = ws.iter_rows(values_only=True)
    header = [str(c).strip() if c is not None else "" for c in next(rows)]
    index = {name: header.index(name) for name in cols.values() if name in header}
    missing = [name for name in cols.values() if name not in header]
    if missing:
        raise SystemExit(f"账簿缺少列: {missing}; 实际表头: {header}")

    out: list[dict] = []
    for raw in rows:
        if raw is None or all(v in (None, "") for v in raw):
            continue
        item = {key: raw[index[name]] for key, name in cols.items()}
        item["debit"] = float(item["debit"] or 0)
        item["credit"] = float(item["credit"] or 0)
        item["date"] = as_date(item["date"])
        item["row_no"] = len(out) + 2  # Excel 行号，便于回原表定位
        out.append(item)
    wb.close()
    return out


def as_date(value) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str) and value.strip():
        text = value.strip().replace("/", "-")
        for fmt in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d-%m-%Y"):
            try:
                return datetime.strptime(text, fmt).date()
            except ValueError:
                continue
    return None


def style_header(ws, row: int = 1) -> None:
    fill = PatternFill("solid", fgColor="1F4E79")
    for cell in ws[row]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = f"A{row + 1}"


def autosize(ws, max_width: int = 48) -> None:
    for column in ws.columns:
        letter = get_column_letter(column[0].column)
        width = max((len(str(c.value)) for c in column if c.value is not None), default=8)
        ws.column_dimensions[letter].width = min(max(10, width * 1.6), max_width)


# --------------------------------------------------------------------------
# 抽样
# --------------------------------------------------------------------------

def score_row(row: dict, amount_cutoff: float, rules: dict) -> tuple[float, list[str]]:
    """给每条分录打分，并记录抽样理由。分数越高越优先检查。"""
    score, reasons = 0.0, []
    amount = max(row["debit"], row["credit"])

    if amount >= amount_cutoff:
        score += 3
        reasons.append(f"金额≥{amount_cutoff:,.0f}")
    if str(row["account"]).startswith(tuple(rules["sample"]["key_accounts"])):
        score += 2
        reasons.append("关键科目")
    if row["preparer"] and row["preparer"] == row["reviewer"]:
        score += 2
        reasons.append("制单人=审核人")
    if any(word in str(row["summary"] or "") for word in rules["keywords"]):
        score += 1
        reasons.append("摘要含调整性关键词")
    period_end = datetime.strptime(rules["period"]["end"], "%Y-%m-%d").date()
    if row["date"] and (period_end - row["date"]).days <= 5:
        score += 1
        reasons.append("期末5天内")
    return score, reasons


def select_sample(rows: list[dict], rules: dict) -> list[dict]:
    amounts = sorted(max(r["debit"], r["credit"]) for r in rows if max(r["debit"], r["credit"]) > 0)
    quantile = float(rules["sample"].get("amount_quantile", 0.90))
    if len(amounts) >= 10:
        cutoff = amounts[min(len(amounts) - 1, int(quantile * (len(amounts) - 1)))]
    else:
        cutoff = 0.0

    scored = []
    for row in rows:
        score, reasons = score_row(row, cutoff, rules)
        scored.append({**row, "_score": score, "_reasons": reasons})

    # 同一凭证只抽一次，取该凭证下分数最高的分录
    best: dict[str, dict] = {}
    for row in sorted(scored, key=lambda r: (-r["_score"], -max(r["debit"], r["credit"]))):
        best.setdefault(str(row["voucher"]), row)

    ranked = sorted(best.values(), key=lambda r: (-r["_score"], -max(r["debit"], r["credit"])))
    targeted = [r for r in ranked if r["_score"] > 0][: rules["sample"]["size"]]
    if not targeted and ranked:
        targeted = ranked[: min(len(ranked), rules["sample"]["size"])]
    return targeted


def write_sample(template: Path, sample: list[dict], out: Path, rules: dict) -> Path:
    wb = load_workbook(template)
    ws = wb["抽样"] if "抽样" in wb.sheetnames else wb.create_sheet("抽样")
    headers = ["序号", "凭证号", "日期", "科目", "摘要", "借方", "贷方", "抽样理由"]
    if ws.max_row == 1 and ws["A1"].value is None:
        ws.append(headers)
        style_header(ws)
    for i, row in enumerate(sample, start=1):
        reason = "；".join(row["_reasons"]) or "随机补充"
        ws.append([
            i, row["voucher"], row["date"].isoformat() if row["date"] else "",
            str(row["account"]), row["summary"], row["debit"] or None,
            row["credit"] or None, reason,
        ])
        ws.cell(row=ws.max_row, column=6).number_format = "#,##0.00"
        ws.cell(row=ws.max_row, column=7).number_format = "#,##0.00"
    autosize(ws)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out


# --------------------------------------------------------------------------
# 校验
# --------------------------------------------------------------------------

def run_checks(rows: list[dict], rules: dict) -> list[dict]:
    checks = rules["checks"]
    cols = rules["columns"]
    start = datetime.strptime(rules["period"]["start"], "%Y-%m-%d").date()
    end = datetime.strptime(rules["period"]["end"], "%Y-%m-%d").date()
    found: list[dict] = []

    def add(rule: str, severity: str, row: dict | None, message: str) -> None:
        found.append({
            "规则": rule,
            "级别": severity,
            "凭证号": row["voucher"] if row else "",
            "行号": row["row_no"] if row else "",
            "说明": message,
        })

    if checks.get("balance"):
        totals: dict[str, float] = defaultdict(float)
        for row in rows:
            totals[str(row["voucher"])] += row["debit"] - row["credit"]
        for voucher, diff in totals.items():
            if abs(diff) > 0.005:
                sample_row = next(r for r in rows if str(r["voucher"]) == voucher)
                add("BAL-01 借贷平衡", "高", sample_row, f"凭证借贷差额 {diff:,.2f}")

    if checks.get("required"):
        for row in rows:
            for key in ("voucher", "date", "account", "preparer"):
                if row[key] in (None, ""):
                    add("REQ-01 必填缺失", "高", row, f"字段「{cols.get(key, key)}」为空")

    if checks.get("period"):
        for row in rows:
            if row["date"] is None:
                add("PER-01 日期无法解析", "高", row, f"原始值无法识别为日期")
            elif not (start <= row["date"] <= end):
                add("PER-02 期间外", "中", row, f"{row['date']} 不在 {start}~{end}")

    if checks.get("duplicate"):
        # 同一凭证号只能对应一个业务日期；多行分录是正常的，不算重复。
        dates_by_voucher: dict[str, set] = defaultdict(set)
        for row in rows:
            if row["date"] is not None:
                dates_by_voucher[str(row["voucher"])].add(row["date"])
        for voucher, dates in dates_by_voucher.items():
            if len(dates) > 1:
                sample_row = next(r for r in rows if str(r["voucher"]) == voucher)
                add("DUP-01 凭证号多日期", "中", sample_row, f"凭证号对应 {len(dates)} 个不同日期")

        # 完全相同的分录重复出现
        line_counts = Counter(
            (str(r["voucher"]), str(r["account"]), round(r["debit"], 2), round(r["credit"], 2), str(r["summary"]))
            for r in rows
        )
        reported: set = set()
        for row in rows:
            key = (str(row["voucher"]), str(row["account"]), round(row["debit"], 2), round(row["credit"], 2), str(row["summary"]))
            if line_counts[key] > 1 and key not in reported:
                reported.add(key)
                add("DUP-02 分录重复", "中", row, f"同一凭证下该分录出现 {line_counts[key]} 次")

    if checks.get("sod"):
        for row in rows:
            if row["preparer"] and row["preparer"] == row["reviewer"]:
                add("SOD-01 职责分离", "高", row, f"制单人与审核人均为 {row['preparer']}")

    if checks.get("outlier"):
        amounts = [max(r["debit"], r["credit"]) for r in rows]
        if len(amounts) >= 10:
            mean = statistics.fmean(amounts)
            sd = statistics.pstdev(amounts)
            if sd > 0:
                for row in rows:
                    amount = max(row["debit"], row["credit"])
                    if (amount - mean) / sd > 3:
                        add("OUT-01 金额离群", "低", row, f"金额 {amount:,.2f} 偏离均值 {((amount - mean) / sd):.1f}σ")

    if checks.get("coverage"):
        total = sum(max(r["debit"], r["credit"]) for r in rows)
        if total > 0:
            by_voucher: dict[str, float] = defaultdict(float)
            for row in rows:
                by_voucher[str(row["voucher"])] += max(row["debit"], row["credit"])
            top = sorted(by_voucher.items(), key=lambda kv: -kv[1])[: rules["sample"]["size"]]
            covered = sum(v for _, v in top) / total
            found.append({
                "规则": "COV-01 覆盖率",
                "级别": "信息",
                "凭证号": "",
                "行号": "",
                "说明": f"按金额降序取 {len(top)} 张凭证可覆盖总额 {covered:.1%}",
            })

    return found


def write_exceptions(exceptions: list[dict], out: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "异常清单"
    headers = ["规则", "级别", "凭证号", "行号", "说明"]
    ws.append(headers)
    style_header(ws)
    severity_fill = {"高": "FDE2E1", "中": "FFF2CC", "低": "E2EFDA", "信息": "DDEBF7"}
    for item in exceptions:
        ws.append([item[h] for h in headers])
        fill = severity_fill.get(item["级别"])
        if fill:
            for cell in ws[ws.max_row]:
                cell.fill = PatternFill("solid", fgColor=fill)
    autosize(ws)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out


# --------------------------------------------------------------------------
# 合成演示数据
# --------------------------------------------------------------------------

def make_demo(out: Path) -> None:
    """生成一套合成序时账：160 张凭证（每张 2-3 条分录）+ 7 类埋入缺陷。"""
    import random
    from datetime import timedelta

    rng = random.Random(20261129)
    debit_accounts = ["1002 银行存款", "1122 应收账款", "1601 固定资产", "5001 生产成本", "6602 管理费用"]
    credit_accounts = ["2202 应付账款", "6001 主营业务收入", "1002 银行存款", "2241 其他应付款"]
    people = ["A. Chen", "L. Wang", "M. Liu", "Q. Zhao", "Y. Sun"]
    summaries = ["采购付款", "销售收款", "计提折旧", "费用报销", "结转成本", "暂估入库", "调整分录", "重分类"]
    rows: list[dict] = []

    for i in range(1, 161):
        voucher = f"PZ-2025-{i:04d}"
        day = date(2025, 1, 1) + timedelta(days=rng.randrange(0, 358))
        summary = rng.choice(summaries)
        amount = round(abs(rng.gauss(120_000, 90_000)) + 2_000, 2)
        preparer = rng.choice(people)
        reviewer = rng.choice([p for p in people if p != preparer])
        rows.append({"voucher": voucher, "date": day, "account": rng.choice(debit_accounts),
                     "summary": summary, "debit": amount, "credit": 0.0,
                     "preparer": preparer, "reviewer": reviewer})
        rows.append({"voucher": voucher, "date": day, "account": rng.choice(credit_accounts),
                     "summary": summary, "debit": 0.0, "credit": amount,
                     "preparer": preparer, "reviewer": reviewer})
        if rng.random() < 0.25:  # 部分凭证三分录
            extra = round(amount * rng.uniform(0.1, 0.4), 2)
            rows.append({"voucher": voucher, "date": day, "account": rng.choice(debit_accounts),
                         "summary": summary, "debit": extra, "credit": 0.0,
                         "preparer": preparer, "reviewer": reviewer})
            rows.append({"voucher": voucher, "date": day, "account": rng.choice(credit_accounts),
                         "summary": summary, "debit": 0.0, "credit": extra,
                         "preparer": preparer, "reviewer": reviewer})

    def first(voucher: str) -> int:
        return next(i for i, r in enumerate(rows) if r["voucher"] == voucher)

    # 1) 借贷不平：删掉 PZ-2025-0010 的贷方分录
    rows.pop(next(i for i, r in enumerate(rows) if r["voucher"] == "PZ-2025-0010" and r["credit"] > 0))
    # 2) 期间外：PZ-2025-0030 全部改到 2024-11-30
    for row in rows:
        if row["voucher"] == "PZ-2025-0030":
            row["date"] = date(2024, 11, 30)
    # 3) 职责分离：PZ-2025-0040 制单人=审核人
    for row in rows:
        if row["voucher"] == "PZ-2025-0040":
            row["reviewer"] = row["preparer"]
    # 4) 凭证号重复：复制 PZ-2025-0050 的全部行，编号不变
    dup = [dict(r) for r in rows if r["voucher"] == "PZ-2025-0050"]
    rows.extend(dup)
    # 5) 金额离群：PZ-2025-0060 金额放大
    for row in rows:
        if row["voucher"] == "PZ-2025-0060":
            row["debit"] = 9_800_000.0 if row["debit"] > 0 else 0.0
            row["credit"] = 9_800_000.0 if row["credit"] > 0 else 0.0
    # 6) 必填缺失：PZ-2025-0070 制单人为空
    for row in rows:
        if row["voucher"] == "PZ-2025-0070":
            row["preparer"] = None
    # 7) 摘要缺失：PZ-2025-0080 摘要为空（人工复核用，不触发必填校验）
    for row in rows:
        if row["voucher"] == "PZ-2025-0080":
            row["summary"] = None

    wb = Workbook()
    ws = wb.active
    ws.title = "序时账"
    ws.append(["凭证号", "日期", "科目", "摘要", "借方", "贷方", "制单人", "审核人"])
    style_header(ws)
    for row in rows:
        ws.append([row["voucher"], row["date"], row["account"], row["summary"],
                   row["debit"] or None, row["credit"] or None, row["preparer"], row["reviewer"]])
        ws.cell(row=ws.max_row, column=2).number_format = "yyyy-mm-dd"
        ws.cell(row=ws.max_row, column=5).number_format = "#,##0.00"
        ws.cell(row=ws.max_row, column=6).number_format = "#,##0.00"
    autosize(ws)
    out.mkdir(parents=True, exist_ok=True)
    wb.save(out / "ledger.xlsx")

    tpl = Workbook()
    tpl.remove(tpl.active)
    cover = tpl.create_sheet("封面")
    cover["B2"] = "XX 公司 2025 年度审计 —— 抽样底稿（演示数据）"
    cover["B2"].font = Font(bold=True, size=14)
    cover["B4"] = "说明：本文件由 audit-workpaper-kit 自动生成，全部为合成数据，不含任何客户信息。"
    cover.column_dimensions["B"].width = 72
    sheet = tpl.create_sheet("抽样")
    sheet.append(["序号", "凭证号", "日期", "科目", "摘要", "借方", "贷方", "抽样理由"])
    style_header(sheet)
    tpl.save(out / "template.xlsx")


# --------------------------------------------------------------------------
# 入口
# --------------------------------------------------------------------------

def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="底稿抽样与数据校验引擎")
    sub = parser.add_subparsers(dest="command", required=True)

    demo = sub.add_parser("demo", help="生成合成账簿与空白模板")
    demo.add_argument("--out", default="demo")

    for name in ("sample", "validate", "run"):
        p = sub.add_parser(name)
        p.add_argument("--ledger", required=True)
        p.add_argument("--template", required=name != "validate")
        p.add_argument("--rules", default=None)
        p.add_argument("--out", default="out")

    args = parser.parse_args(argv)

    if args.command == "demo":
        make_demo(Path(args.out))
        print(json.dumps({"ok": True, "out": args.out, "files": ["ledger.xlsx", "template.xlsx"]}, ensure_ascii=False))
        return 0

    rules = load_rules(args.rules)
    rows = read_ledger(Path(args.ledger), rules)
    out = Path(args.out)
    summary: dict = {"ok": True, "rows": len(rows), "out": str(out)}

    if args.command in ("sample", "run"):
        sample = select_sample(rows, rules)
        target = write_sample(Path(args.template), sample, out / "workpaper_filled.xlsx", rules)
        summary["sampled"] = len(sample)
        summary["filled"] = str(target)

    if args.command in ("validate", "run"):
        exceptions = run_checks(rows, rules)
        target = write_exceptions(exceptions, out / "exceptions.xlsx")
        summary["exceptions"] = len(exceptions)
        summary["by_level"] = dict(Counter(e["级别"] for e in exceptions))
        summary["exceptions_file"] = str(target)

    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
