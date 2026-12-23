# family-bookkeeping

> **零日常负担的家庭记账 Agent Skill**｜支持微信支付（CSV/XLSX）与支付宝（CSV）月度账单本地合并、夫妻互转自动抵消、销售/职场出差专卡与同日零钱打车剥离，一键生成 4 表 Excel 账本与 Markdown 月度复盘。
>
> **NLPM 评分：100 / 100（Excellent）**｜100% 本地运行、零隐私上传、跨工具开放标准（Claude Code / Codex / Antigravity）。

## 为什么做这个 Skill？

绝大多数人记账坚持不下来，不是因为懒，而是“每买一杯水就掏手机手记一笔”太反人性。而且一旦涉及**夫妻共同记账**和**经常出差垫付报销**，普通记账 App 很容易把两件事算乱：
1. **夫妻互转重复算**：你转给另一半 5000 元家用，对方花掉 5000 元，直接相加会虚增成花了 10000 元；
2. **出差垫付污染家庭账**：帮公司垫付的高铁、酒店、打车混进生活费，算出来的家庭结余率完全失真。

本 Skill 的解法极其克制：**平时完全不手记**，每月 1 号花 2 分钟导出微信/支付宝官方账单放进本地文件夹，其余清洗、去重、抵消、分账、出报表全部交由确定性 Python 脚本与 AI 自动完成。

## 核心能力

- **微信 + 支付宝自动解析与去重**：自动适配 UTF-8 / GB18030 编码，按交易单号去重，自动剔除全额退款、交易关闭、零钱提现、信用卡还款、基金/理财申赎等非消费流水。
- **夫妻内部互转自动抵消**：识别配偶别名及亲属卡交易，归入内部流转审计表，绝不重复计入家庭支出。
- **出差垫付双层自动剥离**：
  - **硬规则**：支付方式命中你配置的出差专用信用卡 → 100% 归入《出差垫付与待报销》；
  - **同日补漏**：凡出现出差专卡消费的日期，当天用微信零钱/支付宝支付的打车、高速/ETC、加油等自动标记为“疑似出差（出差同日）”，报销不漏单。
- **一键双交付**：输出 4 工作表 Excel（`家庭月度汇总`、`家庭消费明细`、`出差垫付与待报销`、`夫妻互转与剔除项`）+ 一页纸 Markdown 月度复盘。

## 一行安装（Open Agent Skills 标准）

- **Claude Code**：
  ```bash
  git clone https://github.com/ztcsnail/family-bookkeeping.git ~/.claude/skills/family-bookkeeping
  ```
- **Codex CLI**：
  ```bash
  git clone https://github.com/ztcsnail/family-bookkeeping.git ~/.codex/skills/family-bookkeeping
  ```
- **Antigravity**：
  ```bash
  git clone https://github.com/ztcsnail/family-bookkeeping.git ~/.gemini/antigravity-cli/skills/family-bookkeeping
  ```

## 快速上手

1. 在本地新建一个家庭记账目录（例如 `Family/记账/`），内部建立 `01_原始账单/成员A/` 与 `01_原始账单/成员B/`。
2. 复制 `scripts/rules_config.example.json` 为 `<你的记账目录>/scripts/rules_config.json`，填入家庭成员备注名与你的出差专用信用卡尾号/银行名。
3. 先跑一次内置自测验证环境：
   ```bash
   python3 scripts/process_bills.py --self-test
   ```
4. 每月 1 号把导出的微信/支付宝账单丢进 `01_原始账单/`，直接对 AI 说：“**汇总上月家庭账单和出差报销**”，或手动运行：
   ```bash
   python3 scripts/process_bills.py --root "/path/to/Family/记账" --month 2026-12
   ```

## 安全与隐私边界

- 本 Skill **不提供也不支持**绕过微信/支付宝登录校验的自动爬虫脚本，仅处理用户本人从官方 App 导出的本地账单文件。
- 个人姓名、银行卡尾号、真实账单均保存在用户本地目录，切勿提交到公开 Git 仓库。
- 仅供个人与家庭日常财务梳理使用，不替代企业财务做账或法定税务申报。
