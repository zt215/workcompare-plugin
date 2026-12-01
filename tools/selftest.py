# -*- coding: utf-8 -*-
"""端到端自检（不需要平台）：用 Flask test client 打真实接口，检查产物。

    python tools/selftest.py
"""
from __future__ import annotations

import io
import json
import os
import sys
import time
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import dev_server  # noqa: E402

BASE = r"C:\Users\周涛\Desktop\一合科技\数据对比工具"
DOC_A = os.path.join(BASE, "研发人员工时签字表_按日 (2).docx")
DOC_B = os.path.join(BASE, "研发人员工时签字表_按日 (3).docx")
X_ALLOC = os.path.join(BASE, "GX研发人工费月分摊表(1).xlsx")
X_ATT = os.path.join(BASE, "600高新研发人员月工时占比(1).xlsx")
X_PROJ = os.path.join(BASE, "601高新研发项目管理列表.xlsx")

FAIL = []


def files_payload(paths):
    out = []
    for p in paths:
        out.append((io.BytesIO(open(p, "rb").read()), os.path.basename(p)))
    return out


def run(app, paths, opts=None):
    client = app.test_client()
    data = {"files": files_payload(paths), "opts": json.dumps(opts or {})}
    t0 = time.time()
    r = client.post("/p/workcompare/api/run", data=data,
                    content_type="multipart/form-data")
    try:
        body = r.get_json()
    except Exception:  # noqa: BLE001
        body = {"raw": r.data[:300]}
    return r.status_code, body, round(time.time() - t0, 1)


def zip_names(app, body):
    r = app.test_client().get("/p/workcompare/" + body["download"])
    z = zipfile.ZipFile(io.BytesIO(r.data))
    return z, z.namelist()


def check(label, cond, extra=""):
    print("  %s %s %s" % ("✔" if cond else "✘", label, extra))
    if not cond:
        FAIL.append(label)


def main():
    app = dev_server.make_app()
    client = app.test_client()

    print("[0] 页面与健康检查")
    r = client.get("/p/workcompare/")
    check("页面 200", r.status_code == 200, "(%d)" % r.status_code)
    check("页面含标题", "研发工时表对比与核对" in r.get_data(as_text=True))
    h = client.get("/p/workcompare/api/health").get_json()
    check("三份模板就绪", h.get("ok") and all(h["templates"].values()), str(h))

    print("\n[1] 只拖 2 份 Word → 对比 + 三张表")
    code, body, sec = run(app, [DOC_A, DOC_B])
    check("接口 200", code == 200, "(%.0fs)" % sec)
    if code == 200:
        names = [f["name"] for f in body.get("files", [])]
        print("     产物:", names)
        check("有对比结果", any(n.startswith("对比结果") for n in names))
        check("有分摊表", any(n.startswith("月度分摊表") for n in names))
        check("有考勤表", any(n.startswith("月考勤表") for n in names))
        check("有项目管理表", any(n.startswith("项目管理表") for n in names))
        check("没有核对报告（未拖原版）",
              not any(n.startswith("核对报告") for n in names))
        check("判定一致", not body.get("stopped"))

    print("\n[2] 2 Word + 3 原版 Excel → 追加一份合并核对报告")
    code, body, sec = run(app, [DOC_A, DOC_B, X_ALLOC, X_ATT, X_PROJ])
    check("接口 200", code == 200, "(%.0fs)" % sec)
    if code == 200:
        names = [f["name"] for f in body.get("files", [])]
        print("     产物:", names)
        check("只有一份核对报告",
              sum(1 for n in names if n.startswith("核对报告")) == 1)
        check("核对明细 3 组", len(body.get("details") or []) == 3,
              str([d["name"] for d in body.get("details") or []]))
        z, _ = zip_names(app, body)
        rep = [n for n in z.namelist() if n.startswith("核对报告")][0]
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(z.read(rep)))
        print("     报告页:", wb.sheetnames)
        check("报告有汇总页", "汇总" in wb.sheetnames)
        check("汇总行数 = 3 组", wb["汇总"].max_row - 1 == 3,
              "(实际 %d)" % (wb["汇总"].max_row - 1))

    print("\n[3] 只拖 2 份 Excel → 批量核对，只出一份报告")
    code, body, sec = run(app, [X_PROJ, os.path.join(BASE, "工时对比工具", "项目管理表_示例.xlsx")])
    check("接口 200", code == 200, "(%.0fs)" % sec)
    if code == 200:
        names = [f["name"] for f in body.get("files", [])]
        print("     产物:", names)
        check("只有核对报告", len(names) == 1 and names[0].startswith("核对报告"))
        check("模式为 excel", body.get("mode") == "excel")
        check("有核对结论", bool(body.get("details")))

    print("\n[4] 参数校验")
    code, body, _ = run(app, [DOC_A])
    check("单份 Word 被拒", code == 400 and not body.get("ok"), str(body.get("error"))[:60])

    print("\n结论：", "全部通过 ✔" if not FAIL else ("%d 项失败：%s" % (len(FAIL), FAIL)))
    return 0 if not FAIL else 1


if __name__ == "__main__":
    sys.exit(main())
