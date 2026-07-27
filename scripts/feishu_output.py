# -*- coding: utf-8 -*-
"""
飞书输出适配器（Skill: expense-boss-approval 配套）

读取 expense_pipeline.py 生成的 boss_approval_table.xlsx（10 列），
写入飞书：
  - 飞书多维表格 (Base)  —— 主路径，推荐；可叠加“AI 字段”做实时建议
  - 飞书文档 (Doc)       —— 备选，把表格插入文档

两种鉴权方式（二选一）：
A. 飞书自建应用（推荐，完全自控，不依赖 WorkBuddy 连接器状态）：
   在飞书开放平台创建「企业自建应用」拿到 app_id/app_secret，
   开通 bitable / docx 权限，把凭证放进 scripts/config.json 或环境变量（见下方加载逻辑）。
B. 直接填 access token：把已获取的 tenant_access_token 放进 config.json 的 FEISHU_ACCESS_TOKEN。

依赖：openpyxl（与 expense_pipeline.py 共用 pylib）。无需额外安装。

运行：
  PYTHONPATH=./pylib python feishu_output.py
"""
import os, sys, json, urllib.request, urllib.error, urllib.parse

HERE = os.path.dirname(os.path.abspath(__file__))

# ===================== CONFIG =====================
# 真实密钥不要写在这里！加载优先级：
#   1) scripts/config.json      （本地文件，已被 .gitignore 排除，不入库）
#   2) 环境变量 FEISHU_APP_ID / FEISHU_APP_SECRET / BASE_APP_TOKEN / BASE_TABLE_ID ...
# DEFAULT_CONFIG 仅是占位符，用于缺少 config.json / 环境变量时给出提示。
DEFAULT_CONFIG = {
    "FEISHU_DOMAIN": "https://open.feishu.cn",
    # —— 方式 A：飞书自建应用（推荐）——
    "FEISHU_APP_ID": "",
    "FEISHU_APP_SECRET": "",
    # —— 方式 B：直接填 token（与方式 A 二选一）——
    "FEISHU_ACCESS_TOKEN": "",
    # 输出目标： "base" 或 "doc"
    "OUTPUT_TARGET": "base",

    # —— 飞书多维表格 (Base) ——
    "BASE_APP_TOKEN": "",         # 从 config.json / 环境变量读取
    "BASE_TABLE_ID": "",          # 从 config.json / 环境变量读取
    # Base 列名映射（默认与本表 10 列一致；你 Base 里列名不同就改这里）
    "BASE_FIELD_MAP": {
        "单据编号": "单据编号", "申请人": "申请人", "所属部门": "所属部门",
        "费用类型": "费用类型", "报销金额（CNY)": "报销金额（CNY)",
        "项目背景": "项目背景", "决策性建议": "决策性建议",
        "当前审批人": "当前审批人", "老板决策": "老板决策", "权责月": "权责月",
    },

    # —— 飞书文档 (Doc) ——
    "DOC_ID": "",                       # 已有文档的 documentId；留空则新建文档
    "DOC_TITLE": "老板审批表（自动生成）",
}


def _load_config():
    cfg = dict(DEFAULT_CONFIG)
    # 1) 本地 config.json（不入库）
    cfg_path = os.path.join(HERE, "config.json")
    if os.path.exists(cfg_path):
        try:
            with open(cfg_path, "r", encoding="utf-8") as f:
                cfg.update(json.load(f))
        except Exception as e:
            print("警告：读取 config.json 失败，回退到环境变量/占位符：%s" % e)
    # 2) 环境变量覆盖（最高优先级，适合 CI / 容器）
    for k in ("FEISHU_APP_ID", "FEISHU_APP_SECRET", "FEISHU_ACCESS_TOKEN",
              "BASE_APP_TOKEN", "BASE_TABLE_ID", "DOC_ID"):
        if os.environ.get(k):
            cfg[k] = os.environ[k]
    if not cfg.get("FEISHU_APP_ID") or not cfg.get("FEISHU_APP_SECRET"):
        raise SystemExit(
            "缺少飞书凭证：请复制 scripts/config.example.json 为 config.json 并填入，"
            "或设置环境变量 FEISHU_APP_ID / FEISHU_APP_SECRET。")
    return cfg


CONFIG = _load_config()
# ===================== CONFIG 结束 =====================


# ---------- 读取本地生成的 10 列表 ----------
def read_local_table(path):
    sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "pylib"))
    import openpyxl
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    # 第 2 行是表头，第 3 行起是数据
    headers = [ws.cell(row=2, column=c).value for c in range(1, ws.max_column + 1)]
    rows = []
    for r in range(3, ws.max_row + 1):
        vals = [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
        if all(v is None for v in vals):
            continue
        rows.append({headers[i]: vals[i] for i in range(len(headers))})
    return headers, rows


# ---------- 飞书鉴权 ----------
def _post(url, payload, token=None):
    data = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(url, data=data, method="POST")
    req.add_header("Content-Type", "application/json")
    if token:
        req.add_header("Authorization", "Bearer " + token)
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        return json.loads(e.read().decode("utf-8"))


def get_token():
    if CONFIG.get("FEISHU_ACCESS_TOKEN"):
        return CONFIG["FEISHU_ACCESS_TOKEN"]
    url = CONFIG["FEISHU_DOMAIN"] + "/open-apis/auth/v3/tenant_access_token/internal"
    r = _post(url, {"app_id": CONFIG["FEISHU_APP_ID"],
                    "app_secret": CONFIG["FEISHU_APP_SECRET"]})
    if r.get("code") != 0:
        raise RuntimeError("获取 tenant_access_token 失败: %s" % r)
    return r["tenant_access_token"]


def _get(url, token):
    req = urllib.request.Request(url, method="GET")
    req.add_header("Authorization", "Bearer " + token)
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        return json.loads(e.read().decode("utf-8"))


def _list_existing_keys(token, key_field="单据编号"):
    """返回 Base 中已有的去重键集合（默认按『单据编号』）。
    注意：飞书 list 接口在部分情况下返回空，使用 search 接口更可靠。"""
    app = CONFIG["BASE_APP_TOKEN"]
    tbl = CONFIG["BASE_TABLE_ID"]
    base = CONFIG["FEISHU_DOMAIN"]
    keys = set()
    page_token = ""
    while True:
        u = base + "/open-apis/bitable/v1/apps/%s/tables/%s/records/search" % (app, tbl)
        body = {"page_size": 100, "field_names": [key_field]}
        if page_token:
            body["page_token"] = page_token
        r = _post(u, body, token)
        if r.get("code") != 0:
            return keys
        for rec in r.get("data", {}).get("items", []):
            v = rec.get("fields", {}).get(key_field)
            if v is not None:
                # 飞书 search 返回的文本字段可能是 [{'text':..,'type':..}] 列表或 {'text':..} 对象
                if isinstance(v, list) and v:
                    v = v[0].get("text") if isinstance(v[0], dict) else v[0]
                elif isinstance(v, dict):
                    v = v.get("text")
                if v is not None:
                    keys.add(str(v))
        if not r.get("data", {}).get("has_more"):
            break
        page_token = r.get("data", {}).get("page_token", "")
        if not page_token:
            break
    return keys


def clear_base(token):
    """清空 Base 当前表的所有记录（仅用于重置/调试，慎用）。"""
    app = CONFIG["BASE_APP_TOKEN"]
    tbl = CONFIG["BASE_TABLE_ID"]
    base = CONFIG["FEISHU_DOMAIN"]
    # 用 search 拿到全部 record_id
    ids = []
    page_token = ""
    while True:
        u = base + "/open-apis/bitable/v1/apps/%s/tables/%s/records/search" % (app, tbl)
        body = {"page_size": 100}
        if page_token:
            body["page_token"] = page_token
        r = _post(u, body, token)
        if r.get("code") != 0:
            print("clear: 读取失败", r)
            return
        for rec in r.get("data", {}).get("items", []):
            ids.append(rec.get("record_id"))
        if not r.get("data", {}).get("has_more"):
            break
        page_token = r.get("data", {}).get("page_token", "")
        if not page_token:
            break
    if not ids:
        print("clear: 表已是空的")
        return
    du = base + "/open-apis/bitable/v1/apps/%s/tables/%s/records/batch_delete" % (app, tbl)
    for i in range(0, len(ids), 100):
        _post(du, {"records": ids[i:i + 100]}, token)
    print("clear: 已删除 %d 条记录" % len(ids))


# ---------- 写入飞书多维表格 (Base) ----------
def write_to_base(headers, rows, token):
    field_map = CONFIG["BASE_FIELD_MAP"]
    amount_std = "报销金额（CNY)"
    dedupe_key = "单据编号"
    # 去重：先查 Base 已有的单据编号
    existing = _list_existing_keys(token, dedupe_key)
    records = []
    skipped = 0
    for row in rows:
        key = row.get(dedupe_key)
        if key is not None and str(key) in existing:
            skipped += 1
            continue
        fields = {}
        for std_col, target_col in field_map.items():
            v = row.get(std_col)
            if v is None:
                continue
            # 金额列必须是数值类型
            if std_col == amount_std and isinstance(v, (int, float)):
                fields[target_col] = float(v)
            elif std_col == amount_std:
                try:
                    fields[target_col] = float(str(v).replace(",", "").replace("￥", ""))
                except ValueError:
                    fields[target_col] = str(v)
            else:
                fields[target_col] = str(v)
        records.append({"fields": fields})

    url = (CONFIG["FEISHU_DOMAIN"] +
           "/open-apis/bitable/v1/apps/%s/tables/%s/records/batch_create"
           % (CONFIG["BASE_APP_TOKEN"], CONFIG["BASE_TABLE_ID"]))
    # 每批最多 500 条
    created = 0
    for i in range(0, len(records), 500):
        batch = records[i:i + 500]
        r = _post(url, {"records": batch}, token)
        if r.get("code") != 0:
            raise RuntimeError("写入多维表格失败: %s" % r)
        created += len(r.get("data", {}).get("records", []))
    print("新增写入飞书多维表格 %d 行（已跳过重复 %d 行）。" % (created, skipped))
    print("多维表格链接(在你分享的 Base 中打开): https://www.feishu.cn/base/%s"
          % CONFIG["BASE_APP_TOKEN"])


# ---------- 写入飞书文档 (Doc) —— 备选路径 ----------
def _build_table_block(headers, rows):
    """构造飞书 docx 的 table 块（含表头 + 数据行）。"""
    def cell_block(rid, cid, text):
        return {
            "block_id": "c_%d_%d" % (rid, cid),
            "block_type": 2,  # text
            "text": {"elements": [{"text_run": {"content": "" if text is None else str(text)}}],
                     "style": {}},
        }
    column_size = len(headers)
    total_rows = 1 + len(rows)
    tablerows = []
    # 表头行
    header_cells = ["c_0_%d" % c for c in range(column_size)]
    for c in range(column_size):
        tablerows.append(cell_block(0, c, headers[c]))
    tablerows.append({
        "block_id": "r_0", "block_type": 17,  # table_row
        "table_row": {"cells": header_cells, "row_index": 0},
    })
    # 数据行
    for ri, row in enumerate(rows, 1):
        cell_ids = ["c_%d_%d" % (ri, c) for c in range(column_size)]
        for c in range(column_size):
            tablerows.append(cell_block(ri, c, row.get(headers[c])))
        tablerows.append({
            "block_id": "r_%d" % ri, "block_type": 17,
            "table_row": {"cells": cell_ids, "row_index": ri},
        })
    return {
        "block_type": 16,  # table
        "table": {"property": {"row_size": total_rows, "column_size": column_size}},
        "children": tablerows,
    }


def write_to_doc(headers, rows, token):
    domain = CONFIG["FEISHU_DOMAIN"]
    if CONFIG.get("DOC_ID"):
        doc_id = CONFIG["DOC_ID"]
    else:
        r = _post(domain + "/open-apis/docx/v1/documents",
                  {"title": CONFIG["DOC_TITLE"]}, token)
        if r.get("code") != 0:
            raise RuntimeError("创建文档失败: %s" % r)
        doc_id = r["data"]["document"]["document_id"]
        print("已创建文档，documentId=%s" % doc_id)
    # 文档根 block_id == documentId
    url = (domain + "/open-apis/docx/v1/documents/%s/blocks/%s/children?document_id=%s"
           % (doc_id, doc_id, doc_id))
    table = _build_table_block(headers, rows)
    r = _post(url, {"children": [table], "index": 0}, token)
    if r.get("code") != 0:
        raise RuntimeError("插入表格到文档失败(该接口结构可能需按飞书最新文档微调): %s" % r)
    print("已写入飞书文档 %d 行。" % len(rows))
    print("文档链接: https://www.feishu.cn/docx/%s" % doc_id)


def main():
    HERE = os.path.dirname(os.path.abspath(__file__))
    xlsx = os.path.join(HERE, "boss_approval_table.xlsx")
    if not os.path.exists(xlsx):
        raise SystemExit("找不到 %s，请先运行 expense_pipeline.py 生成。" % xlsx)
    headers, rows = read_local_table(xlsx)
    if not rows:
        print("本地表无数据，跳过写入飞书。")
        return
    token = get_token()
    # 可选参数：python feishu_output.py clear  —— 先清空表再写（用于重置/去调试数据）
    if len(sys.argv) > 1 and sys.argv[1] == "clear":
        clear_base(token)
    target = CONFIG["OUTPUT_TARGET"]
    if target == "base":
        write_to_base(headers, rows, token)
    elif target == "doc":
        write_to_doc(headers, rows, token)
    else:
        raise SystemExit("OUTPUT_TARGET 只能是 'base' 或 'doc'，当前=%s" % target)


if __name__ == "__main__":
    main()
