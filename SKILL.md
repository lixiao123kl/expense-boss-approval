---
name: expense-boss-approval
description: This skill should be used when building or running an automated workflow that collects reimbursement/expense data from a corporate expense system (e.g. 合思/HESINE or any equivalent fee-control SaaS), cleans and filters it, generates a per-row decision suggestion for boss approval, and writes the result into a fixed 10-column table (local Excel, 飞书多维表格/Base, or 飞书 doc). Use it to bootstrap the "expense collection → clean → boss-approval table with AI advice" pipeline, and to adapt it to a new data source or new company by editing only the marked CONFIG slots.
agent_created: true
---

# Expense Boss-Approval Workflow

## Purpose
Automate the repetitive project-management task of pulling reimbursement records from a corporate expense system, cleaning/normalizing them, filtering only the large tickets that need boss approval, generating a per-row decision suggestion (powered by the Agent/LLM), and writing the result into a fixed table template.

## When to use
- User wants to build or run a "报销数据 -> 清洗 -> 老板审批表" pipeline.
- User mentions 合思费控, 费控系统, 报销审批, expense reimbursement collection + cleaning.
- User wants to reuse this logic for a new company / new expense system and asks how to adapt it.

## Pipeline (fixed skeleton — do not rewrite)
1. Fetch raw records from the source (call `fetch_raw_data()` in scripts/expense_pipeline.py; replace its body with the target system's API or connector).
2. Clean: normalize amount to number, normalize dates to YYYY-MM-DD, dedupe by document id.
3. Filter: keep only rows whose amount exceeds the threshold for their expense type (see CONFIG).
4. For each kept row, generate a 决策性建议 (decision suggestion) using the weighted rubric (see CONFIG).
5. Write the result into the 10-column boss-approval table matching the user's template.

## CONFIG SLOTS (edit per company — this is the only part that changes)
All mutable parameters live in the `CONFIG` block at the top of scripts/expense_pipeline.py. Edit these; never rewrite the pipeline logic.

| Slot | What it controls | Where |
|------|------------------|-------|
| THRESHOLD_PERSONAL / THRESHOLD_OTHER | approval-entry amount thresholds | CONFIG |
| PERSONAL_TYPE | which expense-type string counts as 个人 | CONFIG |
| COLUMN_MAP | maps the source system's field names -> the 10 standard columns | CONFIG |
| INPUT_ADAPTER | how to fetch raw data (API / connector / CSV) | fetch_raw_data() |
| DECISION_WEIGHTS / keywords | what the suggestion prioritizes | draft_advice() |
| AMOUNT_FORMAT / DATE_FORMAT | how raw values are formatted | to_amount() / norm_date() |

## How to reuse for a new data source ("套")
1. Copy the source system's field names into COLUMN_MAP.
2. Set THRESHOLD_PERSONAL / THRESHOLD_OTHER to the new company's approval thresholds.
3. Replace fetch_raw_data() body with the new system's API call (or point it at a CSV / connector).
4. If the new company's cleaning differs, adjust the matching CONFIG slot only (see below).
5. Run scripts/expense_pipeline.py — output is the filled table.

## How to modify when cleaning logic differs
| If the new company differs in... | Edit this |
|----------------------------------|-----------|
| entry thresholds | THRESHOLD_PERSONAL / THRESHOLD_OTHER |
| which type counts as "personal" | PERSONAL_TYPE |
| column / field names | COLUMN_MAP |
| how amounts are formatted (￥, comma, currency) | to_amount() |
| how dates look | norm_date() |
| dedupe key | DEDUPE_KEY |
| decision priorities (urgency / client / priority / deadline / amount) | draft_advice() keyword sets |
| data source (合思 -> 新费控) | fetch_raw_data() |

## Feishu Output (接飞书 Connector → 写飞书)
expense_pipeline.py 先把结果写成 boss_approval_table.xlsx；feishu_output.py 再把这张表推到飞书。两条路径：

### 路径选择
- **飞书多维表格 (Base) — 推荐**：数据落在结构化 Base，可叠加“AI 字段”做逐行实时建议（就是你要的“表格里实时 AI 小助手”）。OUTPUT_TARGET="base"。
- **飞书文档 (Doc) — 备选**：把 10 列表作为表格插入文档。OUTPUT_TARGET="doc"。

### 怎么“连接”飞书（这一步要你本人做）
1. **WorkBuddy 飞书 Connector（最简，但需云端能力就绪）**：打开左侧「连接器」面板 → 找到「飞书」→ 点「连接」→ 用你的飞书账号 OAuth 授权 → 状态变绿。连的是**你自己的飞书账号**，不含前公司数据。
2. **飞书自建应用（推荐、完全自控、不依赖连接器状态）**：去飞书开放平台创建「企业自建应用」，拿到 app_id/app_secret，开通 `bitable:app` / `docx:document` 等权限，把凭证放进 `scripts/config.json`（已被 .gitignore 排除，不入库）或用环境变量。这样无论 WorkBuddy 连接器是否连上，脚本都能直连飞书 OpenAPI 写入。

### 写 Base 前要先建好表
在飞书新建一个多维表格，建 10 个字段（列名默认与本表一致；不同就改 BASE_FIELD_MAP）：
`单据编号 / 申请人 / 所属部门 / 费用类型 / 报销金额（CNY) / 项目背景 / 决策性建议 / 当前审批人 / 老板决策 / 权责月`
- 报销金额（CNY) 设「数字」类型；其余设「文本」。
- 复制多维表格 URL 里的 app_token（bascn... 或新版 UmSU...）和 数据表 table_id（tbl...）填进 `config.json` 的 BASE_APP_TOKEN / BASE_TABLE_ID。

### 多维表格 AI 字段（实时建议，替代 Agent 预生成）
不想每次跑 Agent 预填「决策性建议」，可在 Base 里加一个「AI 字段」列，提示词引用其他列实时生成：
> 根据以下报销单信息，给出老板审批的参考建议（紧急>客户重要性>优先级>结款时间>大额）：
> 费用类型：{{费用类型}}；报销金额：{{报销金额（CNY)}}；项目背景：{{项目背景}}
> 输出格式：建议【批准/暂缓/核减/驳回/谨慎批准】+ 简短理由 + 风险等级。

### 触发方式（接回工作流）
- 定时：用 WorkBuddy Automations 每天/每周跑 `expense_pipeline.py` → `feishu_output.py`。
- 实时（进阶）：飞书/合思事件订阅 → 新单据触发本流程。需合思或飞书开放平台事件回调，依赖你新环境有权限的系统。

## Notes
- The 决策性建议 column is produced by the Agent (LLM) at output time; the script emits a heuristic draft that the Agent refines. Alternatively, when the output target is 飞书多维表格, the native AI 字段 can generate it live.
- Dependencies: openpyxl. Install into an isolated target dir and set PYTHONPATH (Windows venv is unreliable here).
- feishu_output.py 只依赖 openpyxl + 标准库 urllib；Base 路径已对齐飞书 bitable v1 batch_create。Doc 路径的 docx 表格块结构可能需按飞书最新文档微调。
