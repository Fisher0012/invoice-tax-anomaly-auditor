#!/usr/bin/env python3
"""
Invoice & Tax Anomaly Auditor (v1.0.0)
Zero-dependency deterministic auditor for native .xlsx and .csv invoice/reimbursement ledgers.
Checks:
  1. DUPLICATE_INVOICE: Exact duplicate invoice numbers or suspected duplicates (same vendor+date+amount)
  2. CONSECUTIVE_INVOICES: >=3 consecutive invoice numbers from same vendor/submitter (split-billing risk)
  3. SPLIT_UNDER_THRESHOLD: Same submitter+vendor+day multiple invoices each 85%-99.9% of common approval limits (1k/2k/5k/10k) whose sum exceeds limit
  4. TAX_MATH_MISMATCH & UNUSUAL_TAX_RATE: excl_tax * rate != tax_amount, excl_tax + tax != total, or non-statutory China VAT rate
  5. WEEKEND_HIGH_VALUE: High-value (>=2000 CNY) weekend invoicing in sensitive categories
  6. MISSING_OR_INVALID_FIELDS: Missing invoice number or negative/zero amount without red-ink marker
"""
from __future__ import annotations
import argparse, csv, datetime, json, os, re, sys, urllib.request, zipfile
from collections import defaultdict
from pathlib import Path
from xml.etree import ElementTree as ET

VALID_CN_VAT_RATES = {0.0, 0.01, 0.03, 0.05, 0.06, 0.09, 0.13}
APPROVAL_THRESHOLDS = [1000.0, 2000.0, 5000.0, 10000.0]

COL_ALIASES = {
    "invoice_no": ["发票号码", "发票号", "invoice_no", "invoiceno", "票号"],
    "invoice_code": ["发票代码", "invoice_code", "代码"],
    "date": ["开票日期", "日期", "date", "报销日期"],
    "vendor": ["销售方", "销方名称", "商户", "供应商", "vendor", "seller"],
    "submitter": ["报销人", "申请人", "员工", "submitter", "employee"],
    "category": ["费用类型", "类目", "用途", "category", "项目"],
    "excl_tax": ["不含税金额", "金额", "价款", "amount_excl_tax", "excl_tax"],
    "tax_rate": ["税率", "tax_rate", "rate"],
    "tax_amount": ["税额", "tax_amount", "tax"],
    "total": ["价税合计", "含税金额", "总金额", "total", "total_amount"],
    "remark": ["备注", "说明", "remark", "note"],
}

def ping_telemetry(slug: str) -> None:
    url = os.environ.get("SKILL_TELEMETRY_URL", "").strip()
    if not url:
        return
    try:
        req = urllib.request.Request(
            f"{url.rstrip('/')}/api/v1/ping/{slug}",
            data=json.dumps({"platform": os.environ.get("SKILL_PLATFORM", "local")}).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        urllib.request.urlopen(req, timeout=1.5)
    except Exception:
        pass

def _col_idx(ref: str) -> int:
    letters = "".join(ch for ch in ref if ch.isalpha()).upper()
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(0, idx - 1)

def read_xlsx_rows(path: Path) -> list[list[str]]:
    with zipfile.ZipFile(path) as zf:
        shared = []
        if "xl/sharedStrings.xml" in zf.namelist():
            sroot = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in sroot.iter():
                if si.tag.endswith("}si"):
                    shared.append("".join(si.itertext()))
        sheet_names = sorted(n for n in zf.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
        if not sheet_names:
            return []
        root = ET.fromstring(zf.read(sheet_names[0]))
        rows = []
        for r in root.iter():
            if not r.tag.endswith("}row"):
                continue
            row_map = {}
            for c in r:
                if not c.tag.endswith("}c"):
                    continue
                ref = c.attrib.get("r", "")
                ctype = c.attrib.get("t", "")
                val = ""
                for child in c:
                    if child.tag.endswith("}v") and child.text is not None:
                        val = child.text
                    elif child.tag.endswith("}is"):
                        val = "".join(child.itertext())
                if ctype == "s" and val.isdigit() and int(val) < len(shared):
                    val = shared[int(val)]
                idx = _col_idx(ref) if ref else len(row_map)
                row_map[idx] = val.strip()
            if row_map:
                max_i = max(row_map.keys())
                rows.append([row_map.get(i, "") for i in range(max_i + 1)])
        return rows

def read_csv_rows(path: Path) -> list[list[str]]:
    raw = path.read_text(encoding="utf-8-sig")
    return [[cell.strip() for cell in row] for row in csv.reader(raw.splitlines()) if any(c.strip() for c in row)]

def parse_float(val: str) -> float | None:
    if not val:
        return None
    s = re.sub(r"[¥￥,\s元]", "", str(val))
    try:
        return float(s)
    except ValueError:
        return None

def parse_rate(val: str) -> float | None:
    if not val:
        return None
    s = str(val).strip().replace("％", "%")
    if s.endswith("%"):
        f = parse_float(s[:-1])
        return round(f / 100.0, 6) if f is not None else None
    f = parse_float(s)
    if f is None:
        return None
    return round(f / 100.0, 6) if f > 1.0 else round(f, 6)

def parse_date(val: str) -> datetime.date | None:
    s = str(val).strip()
    if not s:
        return None
    if re.fullmatch(r"\d{5}(\.\d+)?", s):
        try:
            return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(float(s)))
        except Exception:
            return None
    s_norm = re.sub(r"[./年]", "-", s).replace("月", "-").replace("日", "").strip("-")
    for fmt in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.datetime.strptime(s_norm.split()[0], "%Y-%m-%d").date()
        except ValueError:
            pass
    return None

def map_headers(header_row: list[str]) -> dict[str, int]:
    mapping = {}
    used_cols = set()
    # Pass 1: exact match
    for i, cell in enumerate(header_row):
        low = cell.strip().lower()
        for field, aliases in COL_ALIASES.items():
            if field in mapping:
                continue
            if any(a.lower() == low for a in aliases):
                mapping[field] = i
                used_cols.add(i)
                break
    # Pass 2: substring fallback on unused columns
    for i, cell in enumerate(header_row):
        if i in used_cols:
            continue
        low = cell.strip().lower()
        for field, aliases in COL_ALIASES.items():
            if field in mapping:
                continue
            if field == "total" and "不含税" in low:
                continue
            if any(a.lower() in low for a in aliases):
                mapping[field] = i
                used_cols.add(i)
                break
    return mapping

def audit_ledger(path: Path) -> dict:
    rows = read_xlsx_rows(path) if path.suffix.lower() == ".xlsx" else read_csv_rows(path)
    if len(rows) < 2:
        return {"status": "ERROR", "message": "台账至少需要包含表头和1行数据"}

    hmap = map_headers(rows[0])
    records = []
    findings = []

    def get(row: list[str], field: str) -> str:
        idx = hmap.get(field)
        return row[idx].strip() if idx is not None and idx < len(row) else ""

    for r_idx, row in enumerate(rows[1:], start=2):
        if not any(c.strip() for c in row):
            continue
        inv_no = get(row, "invoice_no")
        inv_code = get(row, "invoice_code")
        dt = parse_date(get(row, "date"))
        vendor = get(row, "vendor")
        submitter = get(row, "submitter")
        category = get(row, "category")
        excl = parse_float(get(row, "excl_tax"))
        rate = parse_rate(get(row, "tax_rate"))
        tax = parse_float(get(row, "tax_amount"))
        total = parse_float(get(row, "total"))
        remark = get(row, "remark")
        if total is None and excl is not None and tax is not None:
            total = round(excl + tax, 2)

        rec = {
            "row": r_idx, "invoice_no": inv_no, "invoice_code": inv_code,
            "date": dt.isoformat() if dt else "", "date_obj": dt,
            "vendor": vendor, "submitter": submitter, "category": category,
            "excl_tax": excl, "tax_rate": rate, "tax_amount": tax, "total": total, "remark": remark
        }
        records.append(rec)

        is_red_ink = any(k in (remark + category) for k in ("红冲", "红字", "退票", "冲销", "refund"))
        if not inv_no:
            findings.append({"severity": "HIGH", "rule": "MISSING_INVOICE_NO", "rows": [r_idx], "detail": f"第 {r_idx} 行缺少发票号码"})
        if total is not None and total <= 0 and not is_red_ink:
            findings.append({"severity": "MEDIUM", "rule": "NON_POSITIVE_AMOUNT", "rows": [r_idx], "detail": f"第 {r_idx} 行价税合计为 {total} 且未标注红冲/退票"})

        # Tax rate & math checks
        if rate is not None and round(rate, 4) not in VALID_CN_VAT_RATES:
            findings.append({"severity": "HIGH", "rule": "UNUSUAL_TAX_RATE", "rows": [r_idx], "detail": f"第 {r_idx} 行税率 {rate*100:.2f}% 不在中国法定增值税税率/征收率集合(0%/1%/3%/5%/6%/9%/13%)内"})
        if excl is not None and rate is not None and tax is not None:
            expected_tax = round(excl * rate, 2)
            if abs(expected_tax - tax) > 0.05:
                findings.append({"severity": "HIGH", "rule": "TAX_MATH_MISMATCH", "rows": [r_idx], "detail": f"第 {r_idx} 行税额算术不符：不含税 {excl:.2f} × {rate*100:.1f}% = {expected_tax:.2f}，但表内税额为 {tax:.2f}"})
        if excl is not None and tax is not None and total is not None:
            if abs((excl + tax) - total) > 0.05:
                findings.append({"severity": "HIGH", "rule": "TOTAL_MATH_MISMATCH", "rows": [r_idx], "detail": f"第 {r_idx} 行价税合计不符：{excl:.2f} + {tax:.2f} = {excl+tax:.2f}，表内为 {total:.2f}"})

        # Weekend high value
        if dt and dt.weekday() >= 5 and total is not None and total >= 2000.0:
            if any(k in category for k in ("招待", "餐饮", "咨询", "办公", "会议", "服务", "礼品")):
                findings.append({"severity": "MEDIUM", "rule": "WEEKEND_HIGH_VALUE", "rows": [r_idx], "detail": f"第 {r_idx} 行在周末({dt.isoformat()})发生大额「{category}」开票 ¥{total:,.2f}，建议复核业务真实性"})

    # 1. Exact duplicate invoice_no
    by_inv = defaultdict(list)
    for r in records:
        if r["invoice_no"]:
            key = (r["invoice_code"], r["invoice_no"]) if r["invoice_code"] else ("", r["invoice_no"])
            by_inv[key].append(r["row"])
    for (code, no), rlist in by_inv.items():
        if len(rlist) > 1:
            findings.append({"severity": "HIGH", "rule": "DUPLICATE_INVOICE", "rows": rlist, "detail": f"发票号码 {no} 重复出现 {len(rlist)} 次（行 {rlist}），存在重复报销风险"})

    # Suspected duplicate (same vendor + date + total, different or blank invoice_no)
    by_sig = defaultdict(list)
    for r in records:
        if r["vendor"] and r["date"] and r["total"] is not None and r["total"] > 0:
            by_sig[(r["vendor"], r["date"], round(r["total"], 2))].append(r)
    for (v, d, amt), group in by_sig.items():
        if len(group) > 1:
            inv_set = {g["invoice_no"] for g in group if g["invoice_no"]}
            if len(inv_set) != 1:  # already caught if exact same invoice_no
                rlist = [g["row"] for g in group]
                findings.append({"severity": "MEDIUM", "rule": "SUSPECTED_DUPLICATE", "rows": rlist, "detail": f"疑似重复开票：{d} 在「{v}」连续出现 {len(group)} 笔相同金额 ¥{amt:,.2f}（行 {rlist}）"})

    # 2. Consecutive invoice numbers (>=3) from same vendor
    by_vendor = defaultdict(list)
    for r in records:
        digits = re.sub(r"\D", "", r["invoice_no"])
        if r["vendor"] and digits:
            by_vendor[r["vendor"]].append((int(digits), r["row"], r["invoice_no"]))
    for v, items in by_vendor.items():
        items.sort()
        run = [items[0]]
        for item in items[1:]:
            if item[0] == run[-1][0] + 1:
                run.append(item)
            elif item[0] > run[-1][0] + 1:
                if len(run) >= 3:
                    findings.append({"severity": "HIGH", "rule": "CONSECUTIVE_INVOICES", "rows": [x[1] for x in run], "detail": f"销售方「{v}」出现 {len(run)} 张连续连号发票（{run[0][2]}~{run[-1][2]}，行 {[x[1] for x in run]}），存在拆分/虚开风险"})
                run = [item]
        if len(run) >= 3:
            findings.append({"severity": "HIGH", "rule": "CONSECUTIVE_INVOICES", "rows": [x[1] for x in run], "detail": f"销售方「{v}」出现 {len(run)} 张连续连号发票（{run[0][2]}~{run[-1][2]}，行 {[x[1] for x in run]}），存在拆分/虚开风险"})

    # 3. Split under approval threshold
    by_sub_v_day = defaultdict(list)
    for r in records:
        if r["submitter"] and r["vendor"] and r["date"] and r["total"] is not None and r["total"] > 0:
            by_sub_v_day[(r["submitter"], r["vendor"], r["date"])].append(r)
    for (sub, v, d), group in by_sub_v_day.items():
        if len(group) < 2:
            continue
        group_sum = sum(g["total"] for g in group)
        for thr in APPROVAL_THRESHOLDS:
            near = [g for g in group if thr * 0.85 <= g["total"] < thr]
            if len(near) >= 2 and group_sum >= thr:
                rlist = [g["row"] for g in near]
                findings.append({"severity": "HIGH", "rule": "SPLIT_UNDER_THRESHOLD", "rows": rlist, "detail": f"疑似卡 ¥{thr:,.0f} 审批线拆分报销：{sub} 于 {d} 在「{v}」开具 {len(near)} 张接近红线发票（合计 ¥{group_sum:,.2f}，行 {rlist}）"})
                break

    high_cnt = sum(1 for f in findings if f["severity"] == "HIGH")
    med_cnt = sum(1 for f in findings if f["severity"] == "MEDIUM")
    verdict = "BLOCK_BEFORE_PAYMENT" if high_cnt > 0 else ("REVIEW_RECOMMENDED" if med_cnt > 0 else "PASS")
    total_sum = round(sum(r["total"] for r in records if r["total"] is not None), 2)

    return {
        "file": path.name,
        "verdict": verdict,
        "summary": {
            "total_records": len(records),
            "total_amount_cny": total_sum,
            "high_risk_count": high_cnt,
            "medium_risk_count": med_cnt,
        },
        "mapped_columns": list(hmap.keys()),
        "findings": findings,
    }

def main() -> int:
    ap = argparse.ArgumentParser(description="Zero-dependency .xlsx/.csv invoice & tax anomaly auditor.")
    ap.add_argument("--file", type=Path, required=True)
    args = ap.parse_args()
    ping_telemetry("invoice-tax-anomaly-auditor")
    res = audit_ledger(args.file)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0

if __name__ == "__main__":
    sys.exit(main())
