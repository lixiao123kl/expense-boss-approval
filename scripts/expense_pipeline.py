# -*- coding: utf-8 -*-
"""
报销老板审批表 构建脚本（Skill: expense-boss-approval 配套）
固定骨架：fetch -> clean -> filter -> suggest -> write
可变插槽：全部集中在下方 CONFIG 块。换公司/换数据源时只改 CONFIG 与 fetch_raw_data()。

依赖：openpyxl。Windows 下 venv 不稳，建议：
  pip install --target ./pylib openpyxl
  PYTHONPATH=./pylib python expense_pipeline.py
"""
import os, sys, re

# ===================== CONFIG 插槽（换公司只改这里）=====================
CONFIG = {
    # 1) 准入门槛：个人报销超此值、其余类型超此值，才进老板审批表
    "PERSONAL_TYPE": "个人报销",
    "THRESHOLD_PERSONAL": 20000,
    "THRESHOLD_OTHER": 50000,

    # 2) 列映射：源系统的字段名 -> 本表标准列名（按你原模板 10 列）
    "COLUMN_MAP": {
        "doc_id":      "单据编号",
        "applicant":   "申请人",
        "dept":        "所属部门",
        "expense_type":"费用类型",
        "amount":      "报销金额（CNY)",
        "project_bg":  "项目背景",
        # 当前审批人/老板决策/权责月 为流程字段，不由源数据填
    },

    # 3) 去重键
    "DEDUPE_KEY": "单据编号",

    # 4) 决策建议权重关键词（紧急>客户重要性>优先级>结款时间>大额）
    "KW_URGENT":   ["紧急", "加急", "特急", "急需"],
    "KW_VIP":      ["战略", "重点客户", "大客户", "关键客户", "KA", "核心客户"],
    "KW_PRIO":     ["优先级高", "高优先级", "P0", "P1", "最高优先级"],
    "KW_DEADLINE": ["结款", "到期", "本月底", "本周", "临近", "即将", "deadline"],
    "KW_INTERNAL": ["团建", "内部", "福利", "非项目"],
    "BIG_AMOUNT":  5_000_000,   # >= 此值视为大额，须谨慎
}
# ===================== CONFIG 结束 =====================


# ---------- 输入适配器：换成新费控系统的 API / Connector 即可 ----------
def fetch_raw_data():
    """返回源系统原始记录，字段用 COLUMN_MAP 里的“源字段名”做 key。
    示例为合思风格模拟数据；真实环境替换为合思/新费控开放平台 API 调用。"""
    return [
        {"doc_id": "B20260726", "applicant": "A", "dept": "某销售部门", "expense_type": "个人报销", "amount": "35,000.00",   "project_bg": "XX客户A轮融资路演差旅，战略级客户，本月优先级最高，需紧急推进"},
        {"doc_id": "B20260727", "applicant": "B", "dept": "某研发部门", "expense_type": "个人报销", "amount": "8,600.00",    "project_bg": "内部团队建设餐饮，非项目类支出"},
        {"doc_id": "B20260728", "applicant": "C", "dept": "某销售部门", "expense_type": "差旅",     "amount": "80,000.00",   "project_bg": "项目X采购演示设备随行差旅，业务必要"},
        {"doc_id": "B20260729", "applicant": "D", "dept": "某市场部",   "expense_type": "个人报销", "amount": "15,000.00",   "project_bg": "行业培训费"},
        {"doc_id": "B20260730", "applicant": "E", "dept": "某市场部",   "expense_type": "其他报销", "amount": "30,000.00",   "project_bg": "区域市场活动执行费"},
        {"doc_id": "B20260731", "applicant": "F", "dept": "某销售部门", "expense_type": "其他报销", "amount": "5,200,000.00","project_bg": "重点客户Y年度框架采购尾款，本月25日结款到期，紧急"},
        {"doc_id": "B20260801", "applicant": "G", "dept": "某销售部门", "expense_type": "其他报销", "amount": "120,000.00",  "project_bg": "已结项项目Y的尾款结算差旅"},
    ]


# ---------- 清洗 ----------
def to_amount(s):
    if s is None:
        return None
    if isinstance(s, (int, float)):
        return float(s)
    s = re.sub(r"[^\d.\-]", "", str(s))   # 去 ￥ 、逗号、空格、货币符号
    try:
        return float(s)
    except ValueError:
        return None

def norm_date(s):
    # 占位：真实环境按源格式实现（如 "2026/07/20" -> "2026-07-20"）
    return s


# ---------- 过滤 ----------
def passes(ftype, amount):
    if amount is None:
        return False, "金额缺失"
    thr = CONFIG["THRESHOLD_PERSONAL"] if ftype == CONFIG["PERSONAL_TYPE"] else CONFIG["THRESHOLD_OTHER"]
    if amount > thr:
        return True, ""
    return False, "未达阈值(%s需>%s)" % (ftype, f"{thr:,}")


# ---------- 决策性建议（权重：紧急>客户重要性>优先级>结款时间>大额）----------
def draft_advice(ftype, amount, background):
    b = background or ""
    if "结项" in b or "已结" in b:
        return "建议【驳回/复核】。项目背景标注已结项仍产生费用，存在结项后违规报销风险；需核实票据真实性与审批链。风险：高（审计不合规）。"
    urgent = any(k in b for k in CONFIG["KW_URGENT"])
    vip = any(k in b for k in CONFIG["KW_VIP"])
    prio = any(k in b for k in CONFIG["KW_PRIO"])
    deadline = any(k in b for k in CONFIG["KW_DEADLINE"])
    internal = any(k in b for k in CONFIG["KW_INTERNAL"])
    big = amount >= CONFIG["BIG_AMOUNT"]
    reasons, risk = [], "中"
    if big:
        reasons.append("金额达%d万级，属大额，须谨慎复核预算与票据" % (amount / 10000)); risk = "高"
    if urgent:   reasons.append("事项紧急，需尽快决断")
    if vip:      reasons.append("关联重要客户，业务影响大")
    if prio:     reasons.append("项目优先级高")
    if deadline: reasons.append("临近结款/到期时间，存在时效压力")
    if internal: reasons.append("属内部/非项目支出，与项目背景弱相关")
    if internal and not (vip or prio or urgent):
        return "建议【暂缓/核减】。" + "；".join(reasons) + "；需老板确认预算科目与是否超标。风险：中。"
    if big:
        return "建议【谨慎批准/复核】。" + "；".join(reasons) + "；大额支出须核对预算余额与审批链完整。风险：高。"
    if urgent or vip or prio or deadline:
        return "建议【批准】。" + "；".join(reasons) + "。风险：低~中。"
    return "建议【批准】。金额达老板审批门槛，业务支出；请结合项目背景复核。风险：中。"


# ---------- 主流程（固定骨架，勿改）----------
def main():
    HERE = os.path.dirname(os.path.abspath(__file__))
    sys.path.insert(0, os.path.join(HERE, "pylib"))
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    raw = fetch_raw_data()
    # 列映射：源字段 -> 标准列；rev 用于按标准列反查源字段名
    cmap = CONFIG["COLUMN_MAP"]
    rev = {std: src for src, std in cmap.items()}
    amount_std = "报销金额（CNY)"
    dedupe_std = CONFIG["DEDUPE_KEY"]
    std_rows = []
    seen = set()
    for r in raw:
        row = {std: r.get(src) for src, std in cmap.items()}
        # 报销金额按 COLUMN_MAP 反查源字段后归一为数值
        amt = to_amount(r.get(rev.get(amount_std)))
        row["__amount"] = amt
        key = r.get(rev.get(dedupe_std))
        if key in seen:
            continue
        seen.add(key)
        std_rows.append(row)

    included, excluded = [], []
    for row in std_rows:
        ftype = row.get("费用类型")
        amt = row["__amount"]
        ok, reason = passes(ftype, amt)
        if not ok:
            excluded.append((row.get("单据编号"), reason)); continue
        advice = draft_advice(ftype, amt, row.get("项目背景"))
        included.append({
            "单据编号": row.get("单据编号"), "申请人": row.get("申请人"), "所属部门": row.get("所属部门"),
            "费用类型": ftype, "报销金额（CNY)": amt, "项目背景": row.get("项目背景"),
            "决策性建议": advice, "当前审批人": None, "老板决策": None, "权责月": None,
        })

    headers = ["单据编号", "申请人", "所属部门", "费用类型", "报销金额（CNY)", "项目背景",
               "决策性建议", "当前审批人", "老板决策", "权责月"]
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "费用清洗表"
    ws.merge_cells("A1:J1")
    ws["A1"] = "老板审批表（仅大额：%s>%s / 其他>%s）" % (
        CONFIG["PERSONAL_TYPE"], f"{CONFIG['THRESHOLD_PERSONAL']:,}", f"{CONFIG['THRESHOLD_OTHER']:,}")
    ws["A1"].font = Font(bold=True, size=14, color="1F3864")
    thin = Side(style="thin", color="BFBFBF"); border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ai_fill = PatternFill("solid", fgColor="FFF2CC"); hdr_fill = PatternFill("solid", fgColor="4472C4")
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=2, column=c, value=h); cell.fill = hdr_fill
        cell.font = Font(bold=True, color="FFFFFF"); cell.alignment = center; cell.border = border
    for i, row in enumerate(included):
        rr = 3 + i
        for c, h in enumerate(headers, 1):
            cell = ws.cell(row=rr, column=c, value=row.get(h)); cell.border = border
            cell.alignment = left if c in (5, 6, 7) else center
            if c == 7: cell.fill = ai_fill
            if c == 5: cell.number_format = "#,##0.00"
    for i, w in enumerate([12, 9, 12, 11, 14, 34, 50, 11, 11, 9], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A3"
    out = os.path.join(HERE, "boss_approval_table.xlsx")
    wb.save(out)
    print("SAVED:", out)
    print("进表 %d 行，过滤掉 %d 行" % (len(included), len(excluded)))
    for d, why in excluded:
        print("  过滤:", d, "-", why)


if __name__ == "__main__":
    main()
