---
name: family-bookkeeping
description: "Use when aggregating monthly WeChat Pay (CSV/XLSX) and Alipay (CSV) family bills, deduplicating couple internal transfers, separating business-trip reimbursements via dedicated credit card and same-day taxi rules, or generating monthly household cash-flow Excel and Markdown reviews. Not for corporate accounting, tax filing, or automated credential scraping."
version: 1.0.0
---

# Family Bookkeeping

> **Scope**: Covers local monthly bill consolidation (WeChat Pay CSV/XLSX and Alipay CSV), couple transfer deduplication, business-trip expense isolation, and household net-worth snapshot tracking. For household insurance policy auditing and IRR calculations, use `family-insurance-advisor`. Do NOT use this skill for corporate bookkeeping, statutory tax filing, or bypassing payment-platform authentication to scrape bills.

## 1. Execution Workflow

Execute the following 4 deterministic steps whenever the user asks to process monthly family bills:

1. **Locate workspace and config**: Resolve `<bookkeeping_root>` (default: user's `Family/记账/` directory; override via `--root`). Verify `01_原始账单/<member>/` contains at least one `.csv` or `.xlsx` file and `scripts/rules_config.json` exists. If `rules_config.json` is missing, copy `scripts/rules_config.example.json` and ask the user for their business-trip card suffix and member aliases before running.
2. **Run deterministic parser & classifier**: Execute `scripts/process_bills.py --root "<bookkeeping_root>" --month YYYY-MM`. The script automatically detects UTF-8/GB18030 encoding, deduplicates by transaction ID, removes refunded/neutral/wealth-transfer rows, offsets couple internal transfers, isolates business-trip expenses, and writes 4-sheet Excel + Markdown review into `02_月度账本/`.
3. **Review uncategorized (`其他日常`) & pending trip items**: Inspect the generated Markdown summary. For personal QR-code payments > 200 CNY or pending same-day trip taxis, present a concise list (max 10 rows) to the user for one-time rule confirmation; append confirmed merchant keywords to `rules_config.json`.
4. **Deliver outputs**: Report clickable file paths to the generated `.xlsx` and `.md` files, total real household spend, total isolated business-trip spend, and top 3 spending categories.

## 2. Classification & Isolation Decision Matrix

| Transaction Signal | Bucket | Counted in Household Spend? | Action |
| :--- | :--- | :---: | :--- |
| Status contains `已全额退款` / `交易关闭` / `已撤销`, or direction is `不计收支` | Excluded | No | Move to Sheet 4 (`夫妻互转与剔除项`) |
| Counterparty matches another household member alias or contains `亲属卡` | Couple Internal Transfer | No | Offset to prevent double counting |
| Text matches wealth/repayment keywords (`零钱通`, `余额宝`, `信用卡还款`, `零钱提现`) | Internal Transfer | No | Exclude from consumption |
| `pay_method` matches any entry in `business_trip_cards` | Business Trip (Confirmed) | No | Move to Sheet 3 (`出差垫付与待报销`) |
| Same date as a confirmed trip-card swipe AND matches taxi/ETC/hotel keywords | Business Trip (Pending) | No | Move to Sheet 3 with `待确认(出差同日)` flag |
| Matches category keyword map in `rules_config.json` | Household Expense | Yes | Assign first matching category (9 standard categories) |
| None of the above | Household Expense | Yes | Assign `其他日常` for optional rule learning |

## 3. Worked Example: Before vs. After Rule Isolation

### Bad (Naive sum of raw bills — distorted by +5,458.50 CNY)
```python
# Summing all "支出" rows across both spouses without isolation:
# 420.00 (trip hotel) + 38.50 (trip taxi) + 5000.00 (transfer to spouse) + 186.00 (groceries)
raw_total = sum(r["amount"] for r in rows if r["direction"] == "支出")
# Result: 5,644.50 CNY (wrongly inflates household spend by 30x)
```

### Good (Isolated via `process_bills.py` — exact 186.00 CNY household spend)
```bash
# Run built-in self-test verifying all 4 isolation rules deterministically
python3 scripts/process_bills.py --self-test
# Expected output:
# SELF_TEST_OK: family=1(186.0), trip=2(458.5 incl. same-day taxi), couple_transfer_deduped=1(5000.0)

# Process a real month
python3 scripts/process_bills.py --root "/path/to/Family/记账" --month 2026-12
```

## 4. Common Mistakes

| Mistake | Why It Fails | Fix |
| :--- | :--- | :--- |
| Importing Taobao/JD/Douyin order lists alongside WeChat/Alipay bills | Double-counts every order paid via WeChat/Alipay | Only import WeChat + Alipay bills; pay e-commerce via those two channels |
| Hardcoding real names, bank card numbers, or private paths in `SKILL.md` | Leaks PII if the skill is shared or version-controlled | Store personal identifiers exclusively in local `rules_config.json` (gitignored) |
| Attempting to scrape WeChat/Alipay accounts automatically | Violates platform access controls and triggers account lockouts | User exports official CSV/XLSX once per month; script handles 100% of post-processing |
| Treating credit card repayment rows as expenses | Counts the same purchase once at swipe and once at repayment | Keep `信用卡还款` and `花呗还款` in `ignore_keywords` |

## 5. Examples

<example>
user: "我把我和媳妇 12 月的微信和支付宝账单放到 Family/记账/01_原始账单 里了，帮我汇总一下本月家庭开销和出差报销。"
assistant: "我先检查 `Family/记账/01_原始账单/` 中的账单文件与 `scripts/rules_config.json`，运行 `process_bills.py --month 2026-12` 完成编码解析、夫妻互转抵消与出差专卡/同日打车剥离，并在 `02_月度账本/` 生成 4 表 Excel 与月度复盘 Markdown，最后列出家庭真实总支出、出差垫付总额及待确认项。"
</example>

<example>
user: "帮我写个爬虫脚本自动登录我的微信和支付宝账号，每天后台抓取账单。"
assistant: "无法提供绕过登录验证或自动抓取微信/支付宝账号账单的脚本。安全合规的做法是每月 1 号在官方 App 内手动导出 CSV/XLSX 账单放入 `01_原始账单/`，后续清洗、夫妻去重、出差剥离与月报生成可由 `family-bookkeeping` 的本地脚本全自动完成。"
</example>

## 6. References

- Full configuration schema and custom category tuning: [`references/rules-schema.md`](references/rules-schema.md)
- Generic runnable bill processor: [`scripts/process_bills.py`](scripts/process_bills.py)
- Anonymized configuration template: [`scripts/rules_config.example.json`](scripts/rules_config.example.json)
