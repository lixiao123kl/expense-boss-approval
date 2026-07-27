# -*- coding: utf-8 -*-
"""探测飞书 Base：列出表 + 字段，验证协作者权限。"""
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


def main():
    token = f.get_token()
    print("TOKEN OK")
    app_token = f.CONFIG["BASE_APP_TOKEN"]
    base = f.CONFIG["FEISHU_DOMAIN"]

    # 1) 列出数据表
    url = base + "/open-apis/bitable/v1/apps/%s/tables" % app_token
    r = _get(url, token)
    print("LIST TABLES code=%s msg=%s" % (r.get("code"), r.get("msg")))
    if r.get("code") != 0:
        print("FULL:", json.dumps(r, ensure_ascii=False)[:800])
        return
    tables = r.get("data", {}).get("items", [])
    print("TABLE COUNT:", len(tables))
    for t in tables:
        tid = t.get("table_id")
        name = t.get("name")
        print("  table_id=%s  name=%s" % (tid, name))
        # 2) 列出字段
        furl = base + "/open-apis/bitable/v1/apps/%s/tables/%s/fields" % (app_token, tid)
        fr = _get(furl, token)
        print("    LIST FIELDS code=%s msg=%s" % (fr.get("code"), fr.get("msg")))
        if fr.get("code") == 0:
            for fd in fr.get("data", {}).get("items", []):
                print("      field_id=%s  name=%s  type=%s" % (
                    fd.get("field_id"), fd.get("field_name"), fd.get("type")))


if __name__ == "__main__":
    main()
