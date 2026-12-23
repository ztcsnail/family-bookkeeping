# Configuration Schema (`rules_config.json`)

Place your personal `rules_config.json` inside `<bookkeeping_root>/scripts/rules_config.json` (never commit personal card numbers or family names to a public repository).

## Fields

| Key | Type | Purpose | Example |
| :--- | :--- | :--- | :--- |
| `members` | `dict[str, list[str]]` | Maps each folder name under `01_原始账单/` to counterparty aliases used to detect couple/family internal transfers | `{"MemberA": ["MemberA", "AliasA"], "MemberB": ["MemberB", "AliasB"]}` |
| `business_trip_cards` | `list[str]` | Substrings matched against `pay_method` (bank name or last 4 digits) for 100% confirmed business-trip isolation | `["CMB Credit(8888)"]` |
| `business_trip_keywords` | `list[str]` | Travel merchant keywords (rail, flights, hotels) for trip candidate detection | `["12306", "携程", "全季"]` |
| `trip_day_small_pay_keywords` | `list[str]` | Taxi/ETC/fuel keywords isolated as pending trip expenses when occurring on the same date as a `business_trip_cards` swipe | `["滴滴", "高德", "ETC"]` |
| `ignore_keywords` | `list[str]` | Non-consumption internal movements excluded from household spend | `["零钱通", "余额宝", "信用卡还款"]` |
| `categories` | `dict[str, list[str]]` | Ordered mapping of household spending categories to merchant/description keywords (first match wins) | `{"日常餐饮与买菜": ["盒马", "美团"]}` |

## Output Structure (`02_月度账本/`)

1. **`YYYY-MM_家庭收支与出差账本.xlsx`**
   - Sheet 1 `家庭月度汇总`: Total real spend, income recorded in bills, isolated trip total, excluded count, member breakdown, category breakdown.
   - Sheet 2 `家庭消费明细`: Every real household expense row.
   - Sheet 3 `出差垫付与待报销`: Confirmed trip-card rows + pending same-day small-pay rows.
   - Sheet 4 `夫妻互转与剔除项`: Audit trail of all excluded transfers, repayments, and refunds.
2. **`YYYY-MM_月度财务复盘.md`**
   - One-page Markdown summary with core KPIs, category table, member split, Top 10 expenses, and business-trip reconciliation table.
