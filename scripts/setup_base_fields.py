# -*- coding: utf-8 -*-
"""在飞书 Base 中创建本工作流需要的 10 个字段（金额=数字，其余=文本）。"""
import os, sys, json, urllib.request, urllib.error
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import feishu_output as f


def _get(url, token):
    req = urllib.request.Request(url, method="GET")
    req.add_header("Authorization", "Bearer " + token)
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        return json.loads(e.read().decode("utf-8"))


def _del(url, token):
    req = urllib.request.Request(url, method="DELETE")
    req.add_header("Authorization", "Bearer " + token)
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        return json.loads(e.read().decode("utf-8"))


# (标准列名, 飞书字段类型) 1=文本 2=数字
FIELDS = [
    ("单据编号", 1), ("申请人", 1), ("所属部门", 1), ("费用类型", 1),
    ("报销金额（CNY)", 2), ("项目背景", 1), ("决策性建议", 1),
    ("当前审批人", 1), ("老板决策", 1), ("权责月", 1),
]


def main():
    token = f.get_token()
    app = f.CONFIG["BASE_APP_TOKEN"]
    tbl = f.CONFIG["BASE_TABLE_ID"]
    base = f.CONFIG["FEISHU_DOMAIN"]

    # 现有字段
    furl = base + "/open-apis/bitable/v1/apps/%s/tables/%s/fields" % (app, tbl)
    fr = _get(furl, token)
    existing = {}
    if fr.get("code") == 0:
        for fd in fr.get("data", {}).get("items", []):
            existing[fd.get("field_name")] = fd.get("field_id")
    print("现有字段:", existing)

    # 创建缺失字段
    for name, ftype in FIELDS:
        if name in existing:
            print("  已存在，跳过: %s" % name)
            continue
        body = {"field_name": name, "type": ftype}
        r = f._post(base + "/open-apis/bitable/v1/apps/%s/tables/%s/fields" % (app, tbl),
                    body, token)
        if r.get("code") != 0:
            print("  创建失败 %s: %s" % (name, r))
        else:
            print("  已创建: %s (type=%d, id=%s)" % (name, ftype, r.get("data", {}).get("field", {}).get("field_id")))

    # 删掉默认多余的「文本」列（如仍存在）
    if "文本" in existing:
        did = existing["文本"]
        dr = _del(base + "/open-apis/bitable/v1/apps/%s/tables/%s/fields/%s" % (app, tbl, did), token)
        print("  删除默认『文本』列: code=%s msg=%s" % (dr.get("code"), dr.get("msg")))

    # 重新列出确认
    fr2 = _get(furl, token)
    print("最终字段:")
    for fd in fr2.get("data", {}).get("items", []):
        print("   %s (type=%s)" % (fd.get("field_name"), fd.get("type")))


if __name__ == "__main__":
    main()
