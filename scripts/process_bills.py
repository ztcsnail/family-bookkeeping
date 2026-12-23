#!/usr/bin/env python3
"""
Generic Family Bookkeeping Bill Processor (WeChat Pay CSV/XLSX + Alipay CSV).
Usage:
  python3 process_bills.py --root "/path/to/Family/记账" --month 2026-12
  python3 process_bills.py --self-test
"""
import argparse
import csv
import datetime
import json
import re
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill

SCRIPT_DIR = Path(__file__).resolve().parent
EXAMPLE_CONFIG = SCRIPT_DIR / "rules_config.example.json"


def load_config(root_dir):
    cfg_path = Path(root_dir) / "scripts" / "rules_config.json"
    if cfg_path.exists():
        return json.loads(cfg_path.read_text(encoding="utf-8"))
    return json.loads(EXAMPLE_CONFIG.read_text(encoding="utf-8"))


def read_text_lines_auto(path):
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
        try:
            return raw.decode(enc).splitlines()
        except Exception:
            continue
    return raw.decode("utf-8", errors="ignore").splitlines()


def parse_amount(val):
    if val is None:
        return 0.0
    s = str(val).replace("¥", "").replace("￥", "").replace(",", "").replace("，", "").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(m.group(0)) if m else 0.0


def parse_dt(val):
    if isinstance(val, datetime.datetime):
        return val
    s = str(val or "").strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y/%m/%d %H:%M", "%Y-%m-%d", "%Y/%m/%d"):
        try:
            return datetime.datetime.strptime(s[:19], fmt)
        except Exception:
            continue
    return None


def parse_wechat_csv(path, owner):
    lines = read_text_lines_auto(path)
    header_idx = next((i for i, l in enumerate(lines[:30]) if "交易时间" in l and "交易对方" in l and "金额" in l), None)
    if header_idx is None:
        return []
    rows = []
    for r in csv.DictReader(lines[header_idx:]):
        dt = parse_dt(r.get("交易时间"))
        if not dt:
            continue
        rows.append({
            "owner": owner, "platform": "微信", "dt": dt,
            "date": dt.strftime("%Y-%m-%d"), "month": dt.strftime("%Y-%m"),
            "tx_type": (r.get("交易类型") or "").strip(),
            "counterparty": (r.get("交易对方") or "").strip(),
            "goods": (r.get("商品") or "").strip(),
            "direction": (r.get("收/支") or "").strip(),
            "amount": abs(parse_amount(r.get("金额(元)") or r.get("金额"))),
            "pay_method": (r.get("支付方式") or "").strip(),
            "status": (r.get("当前状态") or "").strip(),
            "tx_id": (r.get("交易单号") or "").strip(),
            "note": (r.get("备注") or "").strip(),
        })
    return rows


def parse_wechat_xlsx(path, owner):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    header_row, headers = None, []
    for r in range(1, min(30, ws.max_row + 1)):
        vals = [str(ws.cell(r, c).value or "").strip() for c in range(1, ws.max_column + 1)]
        if "交易时间" in vals and "交易对方" in vals:
            header_row, headers = r, vals
            break
    if not header_row:
        return []
    rows = []
    for r in range(header_row + 1, ws.max_row + 1):
        rec = {headers[c - 1]: ws.cell(r, c).value for c in range(1, len(headers) + 1) if headers[c - 1]}
        dt = parse_dt(rec.get("交易时间"))
        if not dt:
            continue
        rows.append({
            "owner": owner, "platform": "微信", "dt": dt,
            "date": dt.strftime("%Y-%m-%d"), "month": dt.strftime("%Y-%m"),
            "tx_type": str(rec.get("交易类型") or "").strip(),
            "counterparty": str(rec.get("交易对方") or "").strip(),
            "goods": str(rec.get("商品") or "").strip(),
            "direction": str(rec.get("收/支") or "").strip(),
            "amount": abs(parse_amount(rec.get("金额(元)") or rec.get("金额"))),
            "pay_method": str(rec.get("支付方式") or "").strip(),
            "status": str(rec.get("当前状态") or "").strip(),
            "tx_id": str(rec.get("交易单号") or "").strip(),
            "note": str(rec.get("备注") or "").strip(),
        })
    return rows


def parse_alipay_csv(path, owner):
    lines = read_text_lines_auto(path)
    header_idx = next((i for i, l in enumerate(lines[:35]) if "交易时间" in l and "交易对方" in l and ("收/支" in l or "金额" in l)), None)
    if header_idx is None:
        return []
    rows = []
    for r in csv.DictReader(lines[header_idx:]):
        rc = {(k or "").strip(): (v or "").strip() for k, v in r.items()}
        dt = parse_dt(rc.get("交易时间"))
        if not dt:
            continue
        rows.append({
            "owner": owner, "platform": "支付宝", "dt": dt,
            "date": dt.strftime("%Y-%m-%d"), "month": dt.strftime("%Y-%m"),
            "tx_type": rc.get("交易分类") or rc.get("交易类型") or "",
            "counterparty": rc.get("交易对方") or "",
            "goods": rc.get("商品说明") or rc.get("商品名称") or "",
            "direction": rc.get("收/支") or "",
            "amount": abs(parse_amount(rc.get("金额") or rc.get("金额(元)"))),
            "pay_method": rc.get("收/付款方式") or rc.get("支付方式") or "",
            "status": rc.get("交易状态") or "",
            "tx_id": rc.get("交易订单号") or rc.get("交易号") or "",
            "note": rc.get("备注") or "",
        })
    return rows


def load_all_bills(root_dir, target_month=None):
    raw_dir = Path(root_dir) / "01_原始账单"
    all_rows = []
    if not raw_dir.exists():
        return all_rows
    for member_dir in sorted(raw_dir.iterdir()):
        if not member_dir.is_dir() or member_dir.name.startswith("."):
            continue
        owner = member_dir.name
        for f in sorted(member_dir.rglob("*")):
            if not f.is_file() or f.name.startswith(".") or f.name.startswith("~$"):
                continue
            ext = f.suffix.lower()
            if ext == ".xlsx":
                all_rows.extend(parse_wechat_xlsx(f, owner))
            elif ext == ".csv":
                head = "\n".join(read_text_lines_auto(f)[:10])
                if "支付宝" in head or "alipay" in f.name.lower() or "收/付款方式" in head:
                    all_rows.extend(parse_alipay_csv(f, owner))
                else:
                    all_rows.extend(parse_wechat_csv(f, owner))
    seen, deduped = set(), []
    for r in all_rows:
        if target_month and r["month"] != target_month:
            continue
        key = (r["owner"], r["platform"], r["tx_id"]) if r["tx_id"] else (r["owner"], r["platform"], r["dt"].isoformat(), r["amount"], r["counterparty"])
        if key not in seen:
            seen.add(key)
            deduped.append(r)
    return sorted(deduped, key=lambda x: x["dt"])


def classify_records(rows, cfg):
    trip_cards = [c for c in cfg.get("business_trip_cards", []) if c and "REPLACE" not in c and "待填写" not in c]
    trip_kws = cfg.get("business_trip_keywords", [])
    trip_day_small_kws = cfg.get("trip_day_small_pay_keywords", [])
    ignore_kws = cfg.get("ignore_keywords", [])
    cat_map = cfg.get("categories", {})
    members = cfg.get("members", {})
    primary_traveler = cfg.get("primary_traveler") or (next(iter(members.keys())) if members else "")

    trip_dates = {
        r["date"] for r in rows
        if r["direction"] == "支出" and any(tc in r["pay_method"] for tc in trip_cards)
    }

    family_expenses, family_incomes, trip_expenses, ignored = [], [], [], []
    for r in rows:
        text_all = f"{r['tx_type']} {r['counterparty']} {r['goods']} {r['pay_method']} {r['note']}"
        if any(k in r["status"] for k in ("已全额退款", "交易关闭", "已退还", "对方已退还", "已撤销")):
            r["bucket_reason"] = f"退款/关闭({r['status']})"
            ignored.append(r)
            continue
        if r["direction"] in ("不计收支", "/", "中性交易", ""):
            r["bucket_reason"] = "平台标记不计收支"
            ignored.append(r)
            continue
        if any(k in text_all for k in ignore_kws):
            r["bucket_reason"] = "理财/还款/提现内部流转"
            ignored.append(r)
            continue

        other_aliases = [a for m, als in members.items() if m != r["owner"] for a in als]
        if any(a and a in r["counterparty"] for a in other_aliases) or "亲属卡" in text_all:
            r["bucket_reason"] = "夫妻内部互转/亲属卡"
            ignored.append(r)
            continue

        if r["direction"] == "收入":
            r["category"] = "收入"
            family_incomes.append(r)
            continue

        if any(tc in r["pay_method"] for tc in trip_cards):
            r["category"], r["trip_confidence"] = "出差垫付(专卡)", "确认(专卡)"
            trip_expenses.append(r)
            continue

        if (not primary_traveler or r["owner"] == primary_traveler) and r["date"] in trip_dates and any(k in text_all for k in trip_day_small_kws + trip_kws):
            r["category"], r["trip_confidence"] = "疑似出差(出差日零钱/支付宝)", "待确认(出差同日)"
            trip_expenses.append(r)
            continue

        if (not primary_traveler or r["owner"] == primary_traveler) and any(k in text_all for k in trip_kws):
            r["category"], r["trip_confidence"] = "疑似出差(商旅关键词)", "待确认(商旅)"
            trip_expenses.append(r)
            continue

        r["category"] = next((c for c, kws in cat_map.items() if any(k.lower() in text_all.lower() for k in kws)), "其他日常")
        family_expenses.append(r)

    return family_expenses, family_incomes, trip_expenses, ignored


def write_outputs(root_dir, month_label, family_expenses, family_incomes, trip_expenses, ignored):
    out_dir = Path(root_dir) / "02_月度账本"
    out_dir.mkdir(parents=True, exist_ok=True)
    xlsx_path = out_dir / f"{month_label}_家庭收支与出差账本.xlsx"
    md_path = out_dir / f"{month_label}_月度财务复盘.md"

    total_fam_exp = sum(r["amount"] for r in family_expenses)
    total_fam_inc = sum(r["amount"] for r in family_incomes)
    total_trip = sum(r["amount"] for r in trip_expenses)
    by_cat, by_owner = defaultdict(float), defaultdict(float)
    for r in family_expenses:
        by_cat[r["category"]] += r["amount"]
        by_owner[r["owner"]] += r["amount"]

    wb = openpyxl.Workbook()
    fill, font = PatternFill("solid", fgColor="1F4E78"), Font(color="FFFFFF", bold=True)
    ws1 = wb.active
    ws1.title = "家庭月度汇总"
    ws1.append(["项目", "金额(元)", "占比/说明"])
    for c in range(1, 4):
        ws1.cell(1, c).fill, ws1.cell(1, c).font = fill, font
    ws1.append(["家庭真实总支出", round(total_fam_exp, 2), f"共 {len(family_expenses)} 笔"])
    ws1.append(["账单记录总收入", round(total_fam_inc, 2), f"共 {len(family_incomes)} 笔"])
    ws1.append(["出差垫付/待报销总额", round(total_trip, 2), f"共 {len(trip_expenses)} 笔"])
    ws1.append(["夫妻互转/理财/退款剔除", round(sum(r["amount"] for r in ignored), 2), f"共 {len(ignored)} 笔"])

    def add_sheet(title, data, cols):
        ws = wb.create_sheet(title)
        ws.append([c[0] for c in cols])
        for i in range(1, len(cols) + 1):
            ws.cell(1, i).fill, ws.cell(1, i).font = fill, font
        for r in data:
            ws.append([r.get(c[1], "") for c in cols])

    add_sheet("家庭消费明细", family_expenses, [("日期", "date"), ("成员", "owner"), ("平台", "platform"), ("分类", "category"), ("金额(元)", "amount"), ("交易对方", "counterparty"), ("商品说明", "goods"), ("支付方式", "pay_method"), ("备注", "note")])
    add_sheet("出差垫付与待报销", trip_expenses, [("日期", "date"), ("成员", "owner"), ("确认状态", "trip_confidence"), ("平台", "platform"), ("金额(元)", "amount"), ("交易对方", "counterparty"), ("商品说明", "goods"), ("支付方式", "pay_method"), ("备注", "note")])
    add_sheet("夫妻互转与剔除项", ignored, [("日期", "date"), ("成员", "owner"), ("平台", "platform"), ("剔除原因", "bucket_reason"), ("收/支", "direction"), ("金额(元)", "amount"), ("交易对方", "counterparty"), ("商品说明", "goods")])
    wb.save(xlsx_path)

    lines = [
        f"# {month_label} 家庭月度财务复盘\n",
        f"- **家庭真实总支出**：**¥{total_fam_exp:,.2f}**（{len(family_expenses)} 笔）",
        f"- **出差垫付 / 待报销**：**¥{total_trip:,.2f}**（{len(trip_expenses)} 笔）",
        f"- **夫妻互转 / 理财 / 退款剔除**：{len(ignored)} 笔\n",
        "| 分类 | 金额（元） | 占比 |",
        "| :--- | ---: | ---: |",
    ]
    for cat, amt in sorted(by_cat.items(), key=lambda x: -x[1]):
        pct = f"{amt / total_fam_exp * 100:.1f}%" if total_fam_exp else "0%"
        lines.append(f"| {cat} | {amt:,.2f} | {pct} |")
    md_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return xlsx_path, md_path


def run_self_test():
    cfg = json.loads(EXAMPLE_CONFIG.read_text(encoding="utf-8"))
    cfg["business_trip_cards"] = ["CMB Credit(8888)"]
    mock_rows = [
        {"owner": "MemberA", "platform": "微信", "dt": datetime.datetime(2026, 12, 10, 9, 0), "date": "2026-12-10", "month": "2026-12", "tx_type": "商户消费", "counterparty": "全季酒店", "goods": "房费", "direction": "支出", "amount": 420.0, "pay_method": "CMB Credit(8888)", "status": "支付成功", "tx_id": "1", "note": ""},
        {"owner": "MemberA", "platform": "支付宝", "dt": datetime.datetime(2026, 12, 10, 14, 0), "date": "2026-12-10", "month": "2026-12", "tx_type": "交通出行", "counterparty": "滴滴出行", "goods": "快车", "direction": "支出", "amount": 38.5, "pay_method": "余额", "status": "交易成功", "tx_id": "2", "note": ""},
        {"owner": "MemberA", "platform": "微信", "dt": datetime.datetime(2026, 12, 11, 10, 0), "date": "2026-12-11", "month": "2026-12", "tx_type": "转账", "counterparty": "MemberB", "goods": "家用", "direction": "支出", "amount": 5000.0, "pay_method": "零钱", "status": "已收钱", "tx_id": "3", "note": ""},
        {"owner": "MemberB", "platform": "微信", "dt": datetime.datetime(2026, 12, 11, 18, 0), "date": "2026-12-11", "month": "2026-12", "tx_type": "商户消费", "counterparty": "盒马鲜生", "goods": "买菜水果", "direction": "支出", "amount": 186.0, "pay_method": "零钱", "status": "支付成功", "tx_id": "4", "note": ""},
    ]
    fe, fi, te, ig = classify_records(mock_rows, cfg)
    assert len(fe) == 1 and fe[0]["category"] == "日常餐饮与买菜"
    assert len(te) == 2 and round(sum(x["amount"] for x in te), 2) == 458.5
    assert len(ig) == 1 and "夫妻" in ig[0]["bucket_reason"]
    print("SELF_TEST_OK: family=1(186.0), trip=2(458.5 incl. same-day taxi), couple_transfer_deduped=1(5000.0)")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--root", default=".", help="Bookkeeping root directory")
    parser.add_argument("--month", help="Target month YYYY-MM")
    parser.add_argument("--self-test", action="store_true")
    args = parser.parse_args()
    if args.self_test:
        run_self_test()
        return
    cfg = load_config(args.root)
    rows = load_all_bills(args.root, args.month)
    if not rows:
        print("NO_BILLS_FOUND")
        return
    month_label = args.month or sorted({r["month"] for r in rows})[-1]
    fe, fi, te, ig = classify_records(rows, cfg)
    xlsx_path, md_path = write_outputs(args.root, month_label, fe, fi, te, ig)
    print(f"OK: {xlsx_path}\nOK: {md_path}")


if __name__ == "__main__":
    main()
