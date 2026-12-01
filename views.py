# -*- coding: utf-8 -*-
"""研发工时表对比与核对 · 平台插件（B 自定义页面形态）。

把桌面版「Word 工时对比」搬到网页上，两种模式自动切换：

  · 拖 2 份以上 .docx             → 逐格比对 → 一致才生成 分摊表 / 考勤表 / 项目管理表
  · 再拖原版 Excel（分摊/考勤/项目表）→ 生成后自动核对，多组结果合并成一份核对报告
  · 只拖多份 Excel（同类型 2 份起） → 第 1 份当原版，其余各自与它比，合并成一份报告

对齐平台硬约束：
  · 同进程运行，不开端口 / 不做独立服务；wccore/ 是纯业务逻辑，不含 GUI、不弹窗。
  · 不开后台线程常驻：一次上传 → 同步跑完 → 内存字节流下载；样表（1210 张表 × 2 份）
    约十几秒，落在平台单次 timeout 内。
  · 不往插件目录写运行数据：上传件只落系统临时目录、用完即删；结果 zip 存进程内存，
    带 sid 取回；用户勾选项按登录账号存平台 MySQL（见 store.py）。
  · 依赖仅 openpyxl / pymysql（平台白名单内）；docx 用标准库 zipfile + xml.etree 解析，
    不引入 python-docx。
"""
from __future__ import annotations

import io
import json
import logging
import os
import re
import shutil
import tempfile
import threading
import time
import traceback
import uuid
import zipfile
from datetime import datetime
from typing import Any, Dict, List, Tuple

from flask import Blueprint, jsonify, render_template, request, send_file

import store
from auth import current_user, login_required

from wccore import classify

bp = Blueprint("workcompare", __name__, url_prefix="/p/workcompare",
               template_folder="templates")

log = logging.getLogger(__name__)

MAX_FILES = 12
MAX_FILE_MB = 60
MAX_TOTAL_MB = 300
MAX_CACHE = 12
CACHE_TTL = 3600          # 结果 zip 在内存里留 1 小时

DEFAULT_OPTS = {
    "alloc": True,        # 生成月度分摊表
    "att": True,          # 生成月考勤表
    "proj": True,         # 生成项目管理表
    "rec_alloc": True,    # 分摊表 vs 原版
    "rec_att": True,      # 考勤表 vs 原版
    "rec_proj": True,     # 项目管理表 vs 原版
    "ignore_sign": True,  # 忽略“签字”列
}

_CACHE_LOCK = threading.Lock()
_CACHE: Dict[str, Dict[str, Any]] = {}


# ---------------------------------------------------------------------------
# 用户 / 选项
# ---------------------------------------------------------------------------
def _uid() -> int:
    try:
        u = current_user() or {}
        return int(u.get("id") or 0)
    except Exception:  # noqa: BLE001
        return 0


def _opts_of(raw: Any) -> Dict[str, bool]:
    out = dict(DEFAULT_OPTS)
    if isinstance(raw, dict):
        for k in list(out):
            if k in raw:
                out[k] = bool(raw[k])
    return out


def _safe_name(name: str) -> str:
    """只去掉路径分隔符和 Windows 非法字符，中文原样保留。"""
    base = os.path.basename(str(name or "").replace("\\", "/"))
    base = re.sub(r'[<>:"|?*\x00-\x1f]', "_", base).strip(" .")
    return base or "上传文件"


def _unique(path: str) -> str:
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    i = 2
    while os.path.exists("%s_%d%s" % (base, i, ext)):
        i += 1
    return "%s_%d%s" % (base, i, ext)


# ---------------------------------------------------------------------------
# 页面
# ---------------------------------------------------------------------------
@bp.route("/")
@login_required
def index():
    u = current_user()
    opts = _opts_of((store.load(_uid()) or {}).get("options"))
    return render_template("workcompare_index.html", user=u, opts=opts,
                           title="研发工时表对比与核对")


@bp.get("/api/health")
@login_required
def api_health():
    """给命令行验收用：模板在不在、内核能不能导入。"""
    try:
        from wccore import templates_lite
        tpls = {k: bool(v) for k, v in templates_lite.ensure_all().items()}
        return jsonify({"ok": True, "templates": tpls})
    except Exception as e:  # noqa: BLE001
        return jsonify({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}), 500


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------
@bp.post("/api/run")
@login_required
def api_run():
    uid = _uid()
    files = [f for f in request.files.getlist("files") if f and f.filename]
    if not files:
        return jsonify({"ok": False, "error": "没有收到文件"}), 400
    if len(files) > MAX_FILES:
        return jsonify({"ok": False,
                        "error": "一次最多 %d 个文件，现在 %d 个" % (MAX_FILES, len(files))}), 400

    try:
        opts = _opts_of(json.loads(request.form.get("opts") or "{}"))
    except Exception:  # noqa: BLE001
        opts = dict(DEFAULT_OPTS)

    saved: List[Tuple[str, str]] = []
    work = tempfile.mkdtemp(prefix="wc_")
    try:
        total = 0
        for i, f in enumerate(files, 1):
            name = _safe_name(f.filename)
            low = name.lower()
            if not (low.endswith(".docx") or low.endswith(".xlsx")):
                hint = ""
                if low.endswith(".doc"):
                    hint = "（请用 Word 另存为 .docx）"
                elif low.endswith(".xls"):
                    hint = "（请用 Excel 另存为 .xlsx）"
                return jsonify({"ok": False,
                                "error": "只支持 .docx / .xlsx：%s%s" % (name, hint)}), 400
            blob = f.read()
            mb = len(blob) / 1024.0 / 1024.0
            total += mb
            if mb > MAX_FILE_MB:
                return jsonify({"ok": False, "error": "%s 超过 %dMB" % (name, MAX_FILE_MB)}), 400
            if total > MAX_TOTAL_MB:
                return jsonify({"ok": False, "error": "文件合计超过 %dMB" % MAX_TOTAL_MB}), 400
            path = os.path.join(work, "%02d_%s" % (i, name))
            with open(path, "wb") as out:
                out.write(blob)
            saved.append((name, path))

        docs = [(n, p) for n, p in saved if p.lower().endswith(".docx")]
        xls = [(n, p) for n, p in saved if p.lower().endswith(".xlsx")]
        if len(docs) < 2 and len(xls) < 2:
            return jsonify({"ok": False,
                            "error": "至少 2 份 Word（对比生成），或同类型 2 份 Excel（批量核对）"}), 400

        out_dir = os.path.join(work, "out")
        os.makedirs(out_dir, exist_ok=True)
        started = time.time()
        if len(docs) >= 2:
            summary = _run_word([p for _n, p in docs], [p for _n, p in xls], opts, out_dir,
                                {n: p for n, p in saved})
        else:
            summary = _run_excel([p for _n, p in xls], opts, out_dir)
        summary["elapsed"] = round(time.time() - started, 1)
        summary["mode"] = "word" if len(docs) >= 2 else "excel"

        store.save(uid, dict(store.load(uid) or {}, options=opts))

        data, files_info = _zip_dir(out_dir)
        sid = uuid.uuid4().hex
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        with _CACHE_LOCK:
            _evict()
            _CACHE[sid] = {"user": uid, "data": data, "ts": time.time(),
                           "name": "工时对比结果_%s.zip" % stamp}
        summary["files"] = files_info
        summary["download"] = "api/download?sid=%s" % sid
        summary["zip_name"] = _CACHE[sid]["name"]
        return jsonify(summary)
    except Exception as e:  # noqa: BLE001
        log.error("对比失败：%s", traceback.format_exc())
        return jsonify({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}), 500
    finally:
        shutil.rmtree(work, ignore_errors=True)


def _evict() -> None:
    now = time.time()
    for sid in [k for k, v in _CACHE.items() if now - v["ts"] > CACHE_TTL]:
        _CACHE.pop(sid, None)
    while len(_CACHE) > MAX_CACHE:
        oldest = min(_CACHE.items(), key=lambda kv: kv[1]["ts"])[0]
        _CACHE.pop(oldest, None)


# ---------------------------------------------------------------------------
# Word 模式：对比 → 生成 → 核对
# ---------------------------------------------------------------------------
def _run_word(docx: List[str], xlsx: List[str], opts: Dict[str, bool],
              out_dir: str, named: Dict[str, str]) -> Dict[str, Any]:
    from wccore import core, projects, reconcile, templates_lite

    origin = {"alloc": "", "att": "", "proj": ""}
    xls_info = []
    for p in xlsx:
        k = classify.xlsx_kind(p)
        xls_info.append({"name": os.path.basename(p), "kind": k, "label": classify.label(k)})
        if k in origin and not origin[k]:
            origin[k] = p

    logs: List[str] = []

    def note(msg: str) -> None:
        logs.append(str(msg))
        if len(logs) > 160:
            del logs[:-160]

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    compare_out = _unique(os.path.join(out_dir, "对比结果_%s.xlsx" % stamp))

    make_alloc = bool(opts["alloc"] and templates_lite.get("alloc"))
    make_att = bool(opts["att"] and templates_lite.get("att"))

    info = core.compare_files(
        docx, compare_out,
        ignore_cols=("签字",) if opts["ignore_sign"] else (),
        make_alloc=make_alloc, make_att=make_att,
        make_recon=False, progress=note)

    summary: Dict[str, Any] = {
        "ok": True,
        "stopped": False,
        "headline": "",
        "stats": [],
        "details": [],
        "logs": logs[-40:],
        "inputs": xls_info,
    }
    stopped = bool(info["diff_cells"] or info.get("solo_groups"))
    summary["stats"] = [
        {"label": "Word 文件", "value": "%d 份" % info["docs"]},
        {"label": "工时表", "value": "%d 张" % info["groups"]},
        {"label": "差异", "value": "%d 处" % info["diff_cells"]},
    ]

    if stopped:
        summary["stopped"] = True
        why = []
        if info["diff_cells"]:
            why.append("%d 处差异" % info["diff_cells"])
        if info.get("solo_groups"):
            why.append("%d 张表只有一份文件有" % info["solo_groups"])
        summary["headline"] = "第一步未通过，已停止：" + "、".join(why)
        detail = [{"name": "对比结果", "total": info["groups"],
                   "bad": info["diff_cells"], "note": summary["headline"]}]
        summary["details"] = detail
        s = info.get("solo_samples") or []
        if s:
            summary["hint"] = "这些表在其余文件里没有同日期同项目的表：" + "、".join(s)
        if info.get("alloc_err") or info.get("attendance_err"):
            summary["hint"] = (summary.get("hint", "") + " " +
                               (info.get("alloc_err") or info.get("attendance_err"))).strip()
        return summary

    # 一致 → 生成项目管理表（人名取自 Word）
    proj_out = ""
    proj_cnt = 0
    if opts["proj"] and info.get("docs_data") and templates_lite.get("proj"):
        proj_out = _unique(os.path.join(out_dir, "项目管理表_%s.xlsx" % stamp))
        try:
            r = projects.build_from_word(info["docs_data"][0], proj_out,
                                         origin["proj"] or "", progress=note)
            proj_cnt = r.get("projects", 0)
            summary["stats"].append({"label": "项目数", "value": "%d 个" % proj_cnt})
            summary["stats"].append({"label": "研发人员", "value": "%d 人次" % r.get("people_total", 0)})
        except Exception as e:  # noqa: BLE001
            log.warning("项目管理表生成失败：%s", e)
            summary.setdefault("warnings", []).append(
                "项目管理表未生成：%s: %s" % (type(e).__name__, e))
            proj_out = ""

    # 三组核对 → 合并成一份报告
    items = []
    temps = []
    if proj_out and origin["proj"] and opts["rec_proj"]:
        tmp = os.path.join(out_dir, "~tmp_proj.xlsx")
        r = reconcile.build("", "", "", "", tmp, proj_made=proj_out,
                            proj_origin=origin["proj"], progress=note)
        items.append(("项目管理表 生成vs原版", tmp, r.get("proj") or {}))
        temps.append(tmp)

    if info.get("alloc") and origin["alloc"] and opts["rec_alloc"]:
        tmp = os.path.join(out_dir, "~tmp_alloc.xlsx")
        r = reconcile.build(info["alloc"]["out"], "", origin["alloc"], "", tmp, progress=note)
        items.append(("分摊表 生成vs原版", tmp, r.get("alloc") or {}))
        temps.append(tmp)

    if info.get("attendance") and origin["att"] and opts["rec_att"]:
        tmp = os.path.join(out_dir, "~tmp_att.xlsx")
        r = reconcile.build("", info["attendance"]["out"], "", origin["att"], tmp, progress=note)
        items.append(("考勤表 生成vs原版", tmp, r.get("att") or {}))
        temps.append(tmp)

    report_out = ""
    bad_total = 0
    if items:
        report_out = _unique(os.path.join(out_dir, "核对报告_%s.xlsx" % stamp))
        merged = reconcile.merge_reports(items, report_out)
        bad_total = merged.get("bad", 0)
        summary["stats"].append({"label": "核对", "value":
                                 "全部一致" if not bad_total else "%d 处对不上" % bad_total})
        for name, st in merged.get("items", []):
            summary["details"].append({
                "name": name,
                "total": st.get("total", 0),
                "bad": st.get("bad", 0),
                "same": st.get("same", 0),
            })
        for t in temps:
            try:
                os.remove(t)
            except OSError:
                pass

    missing = [n for n, f in (("分摊表", origin["alloc"]), ("考勤表", origin["att"]),
                              ("项目管理表", origin["proj"]))
               if f and not os.path.exists(f)]
    if missing:
        summary.setdefault("warnings", []).append(
            "这些原版文件读取失败，已跳过核对：" + "、".join(missing))

    made = []
    if info.get("alloc"):
        made.append("分摊表")
    if info.get("attendance"):
        made.append("考勤表")
    if proj_out:
        made.append("项目管理表")
    summary["headline"] = ("对比一致 ✔ 已生成 " + "、".join(made)) if made else "对比一致 ✔"
    if items:
        summary["headline"] += "；核对 " + ("全部一致 ✔" if not bad_total
                                          else "%d 处对不上" % bad_total)
    if not xlsx:
        summary["headline"] += "（没拖原版 Excel，未做核对）"
    return summary


# ---------------------------------------------------------------------------
# Excel 模式：批量核对，只出一份报告
# ---------------------------------------------------------------------------
def _run_excel(xlsx: List[str], opts: Dict[str, bool], out_dir: str) -> Dict[str, Any]:
    from wccore import reconcile

    groups: Dict[str, List[str]] = {}
    for p in xlsx:
        groups.setdefault(classify.xlsx_kind(p), []).append(p)
    groups.pop("doc", None)

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    items, temps, details = [], [], []
    for kind in ("alloc", "att", "proj", "query", "generic"):
        files = groups.get(kind) or []
        if len(files) < 2:
            continue
        base = files[0]
        label = {"alloc": "分摊表", "att": "考勤表", "proj": "项目管理表",
                 "query": "费用分配查询表", "generic": "通用表"}[kind]
        for i, other in enumerate(files[1:], 2):
            tmp = os.path.join(out_dir, "~tmp_%s_%d.xlsx" % (kind, i))
            if kind == "generic":
                info = reconcile.build_generic(other, base, tmp)
                st = info.get("generic") or {}
            elif kind == "query":
                info = reconcile.build_query(other, base, tmp)
                st = info.get("query") or {}
            elif kind == "alloc":
                info = reconcile.build(other, "", base, "", tmp)
                st = info.get("alloc") or {}
            elif kind == "att":
                info = reconcile.build("", other, "", base, tmp)
                st = info.get("att") or {}
            else:
                info = reconcile.build("", "", "", "", tmp,
                                       proj_made=other, proj_origin=base)
                st = info.get("proj") or {}
            name = "%s 原版vs第%d份" % (label, i)
            items.append((name, tmp, st))
            temps.append(tmp)
            details.append({"name": name, "total": st.get("total", 0),
                            "bad": st.get("bad", 0), "same": st.get("same", 0)})

    if not items:
        got = "、".join("%s %d 份" % (classify.label(k), len(v))
                       for k, v in groups.items() if v) or "无"
        raise ValueError("同类型至少要 2 份才能核对（第 1 份当原版）。现在识别到：" + got)

    report = _unique(os.path.join(out_dir, "核对报告_%s.xlsx" % stamp))
    merged = reconcile.merge_reports(items, report)
    for t in temps:
        try:
            os.remove(t)
        except OSError:
            pass

    bad = merged.get("bad", 0)
    total = merged.get("total", 0)
    return {
        "ok": True,
        "stopped": False,
        "headline": "批量核对完成：" + ("全部一致 ✔" if not bad else "合计 %d 处对不上" % bad),
        "stats": [
            {"label": "Excel 文件", "value": "%d 份" % len(xlsx)},
            {"label": "核对组数", "value": "%d 组" % len(items)},
            {"label": "核对条数", "value": "%d 条" % total},
            {"label": "不一致", "value": "%d 处" % bad},
        ],
        "details": details,
        "logs": ["第 1 份当原版，其余每份各与它比一次，结果合并成一个报告"],
        "inputs": [{"name": os.path.basename(p), "kind": classify.xlsx_kind(p),
                    "label": classify.label(p)} for p in xlsx],
    }


# ---------------------------------------------------------------------------
# 打包 / 下载
# ---------------------------------------------------------------------------
def _zip_dir(out_dir: str) -> Tuple[bytes, List[Dict[str, Any]]]:
    files = []
    for base, _dirs, names in os.walk(out_dir):
        for n in sorted(names):
            if n.startswith("~tmp_"):
                continue
            full = os.path.join(base, n)
            rel = os.path.relpath(full, out_dir).replace("\\", "/")
            files.append({"name": rel, "size_kb": round(os.path.getsize(full) / 1024.0, 1)})
    if not files:
        raise ValueError("没有生成任何文件")
    files.sort(key=lambda x: x["name"])
    bio = io.BytesIO()
    with zipfile.ZipFile(bio, "w", zipfile.ZIP_DEFLATED) as z:
        for f in files:
            z.write(os.path.join(out_dir, f["name"]), f["name"])
        z.writestr("结果清单.txt", _manifest(files).encode("utf-8-sig"))
    return bio.getvalue(), files


def _manifest(files: List[Dict[str, Any]]) -> str:
    lines = ["研发工时表对比与核对 · 结果清单", "生成时间：%s"
             % datetime.now().strftime("%Y-%m-%d %H:%M:%S"), ""]
    for f in files:
        lines.append("· %s（%.1f KB）" % (f["name"], f["size_kb"]))
    lines += ["", "核对报告结构：", "  汇总 —— 每组条数/一致/不同/仅原版有/仅新表有/结论",
              "  各明细页 —— 逐条差异，红底为对不上"]
    return "\n".join(lines)


@bp.get("/api/download")
@login_required
def api_download():
    sid = str(request.args.get("sid") or "").strip()
    uid = _uid()
    with _CACHE_LOCK:
        item = _CACHE.get(sid)
        if not item or item["user"] != uid:
            return jsonify({"ok": False,
                            "error": "结果已失效（服务重启或超过 1 小时），请重新运行"}), 404
        data, name = item["data"], item["name"]
    return send_file(io.BytesIO(data), as_attachment=True, download_name=name,
                     mimetype="application/zip")
