# -*- coding: utf-8 -*-
"""把当前版本发布到 GitHub Releases。

做的事：
  1. 读 plugin.json 的 version（发布版本号以它为准）
  2. 把插件目录打成 <key>/ 开头的安装包（zip 根就是插件目录，平台认这个结构）
  3. 仓库不存在就建（**公开**——平台用未认证请求读 GitHub，私有仓库读不到）
  4. 建 tag = v<version> 的 Release，把安装包作为附件上传（附件名纯 ASCII）
  5. 回读校验，打印 Release 链接

用法：
    python tools/publish_github.py                  # 建仓库(如需) + 打包 + Release + 上传
    python tools/publish_github.py --push           # 先把当前提交推到远端
    python tools/publish_github.py --notes "修了xx"  # 自定义 Release 说明
    python tools/publish_github.py --dry-run        # 只打包，不碰 GitHub

Token（按顺序找）：--token → 环境变量 GITHUB_TOKEN → tools/github_token.txt
"""
from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import urllib.error
import urllib.request
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)                      # 插件根目录（仓库根）
KEY = os.path.basename(ROOT)                      # workcompare
API = "https://api.github.com"
UPLOAD = "https://uploads.github.com"
TOKEN_FILE = os.path.join(HERE, "github_token.txt")
DEFAULT_REPO = "zt215/workcompare-plugin"
ASSET_STEM = "workcompare-plugin"
REPO_DESC = "平台插件：研发工时表对比与核对（Word 逐格对比 → 分摊表/考勤表/项目管理表 → 与原版 Excel 核对）"
UA = "workcompare-plugin-publisher"

SKIP_DIRS = {".git", "__pycache__", "tools", "dist", ".venv", "venv", ".idea", ".vscode"}
SKIP_FILES = {".gitignore", "github_token.txt"}


def read_version() -> str:
    with open(os.path.join(ROOT, "plugin.json"), encoding="utf-8") as f:
        return str(json.load(f)["version"]).strip()


def load_token(cli_token: str) -> str:
    if cli_token:
        return cli_token.strip()
    env = os.environ.get("GITHUB_TOKEN", "").strip()
    if env:
        return env
    if os.path.exists(TOKEN_FILE):
        with open(TOKEN_FILE, encoding="utf-8") as f:
            tok = f.read().strip()
            if tok:
                return tok
    print("[!] 没有 token。粘到 %s，或设环境变量 GITHUB_TOKEN。" % TOKEN_FILE)
    sys.exit(2)


def git(*args) -> str:
    return subprocess.run(["git", "-C", ROOT] + list(args), capture_output=True,
                          text=True, encoding="utf-8").stdout.strip()


def guess_repo() -> str:
    url = git("remote", "get-url", "origin")
    m = re.search(r"github\.com[:/]+([^/]+)/([^/.]+)", url or "")
    return "%s/%s" % (m.group(1), m.group(2)) if m else DEFAULT_REPO


def build_zip(version: str) -> str:
    out_dir = os.path.join(ROOT, "dist")
    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, "%s-v%s.zip" % (ASSET_STEM, version))
    if os.path.exists(path):
        os.remove(path)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for base, dirs, files in os.walk(ROOT):
            dirs[:] = [d for d in dirs if d not in SKIP_DIRS]
            for f in files:
                if f.endswith(".pyc") or f in SKIP_FILES:
                    continue
                full = os.path.join(base, f)
                rel = os.path.relpath(full, ROOT).replace("\\", "/")
                z.write(full, "%s/%s" % (KEY, rel))
    return path


def api(method: str, path: str, body=None, tok: str = "", base: str = API, raw=None):
    url = base + path
    data = raw if raw is not None else (
        json.dumps(body).encode("utf-8") if body is not None else None)
    req = urllib.request.Request(url, data=data, method=method, headers={
        "Authorization": "Bearer " + tok,
        "User-Agent": UA,
        "Accept": "application/vnd.github+json",
        "Content-Type": "application/zip" if raw is not None else "application/json",
    })
    try:
        with urllib.request.urlopen(req, timeout=180) as r:
            txt = r.read().decode("utf-8", "replace")
            return r.status, (json.loads(txt) if txt.strip().startswith(("{", "[")) else txt)
    except urllib.error.HTTPError as e:
        return e.code, e.read().decode("utf-8", "replace")[:400]


def ensure_repo(repo: str, tok: str) -> None:
    s, d = api("GET", "/repos/%s" % repo, None, tok)
    if s == 200:
        if isinstance(d, dict) and d.get("private"):
            print("[!] 仓库是私有的，平台读不到，请到 GitHub 改成 Public")
        return
    if s != 404:
        print("[!] 查仓库失败：%s %s" % (s, d))
    name = repo.split("/")[-1]
    s2, d2 = api("POST", "/user/repos",
                 {"name": name, "private": False, "description": REPO_DESC,
                  "has_issues": True, "has_wiki": False}, tok)
    if s2 not in (200, 201):
        print("建仓库失败：%s %s" % (s2, d2))
        sys.exit(1)
    print("已创建公开仓库：%s" % (d2.get("html_url") if isinstance(d2, dict) else repo))


def default_notes(tag: str, version: str) -> str:
    return (
        "研发工时表对比与核对 %s\n\n"
        "## 功能\n"
        "- 2 份以上 Word 工时表逐格对比；一致才生成月度分摊表 / 月考勤表 / 项目管理表\n"
        "- 生成后与原版 Excel 核对（分摊 / 考勤 / 项目表），多组结果合并成一份核对报告\n"
        "- 只拖 Excel 时批量核对：第 1 份当原版，其余各自与它比；支持分摊 / 考勤 / 项目表 / "
        "费用分配查询表 / 任意通用表\n"
        "- 第 1 步有差异立即停止，只出对比结果，不生成、不核对\n"
        "- 生成项与核对项可勾选，按登录账号保存\n\n"
        "## 安装\n"
        "平台 → 小工具 → 安装插件 → 上传本 zip（`%s/` 结构，含 plugin.json）\n\n"
        "## 说明\n"
        "- docx 用标准库解析，不依赖 python-docx；依赖仅 openpyxl / pymysql\n"
        "- 与桌面版同源的解析内核，同一份 Word 解析结果逐格一致\n" % (tag, version, KEY))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--repo", default=None)
    ap.add_argument("--token", default="")
    ap.add_argument("--notes", default="")
    ap.add_argument("--push", action="store_true")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--no-create", action="store_true", help="不自动建仓库")
    args = ap.parse_args()

    version = read_version()
    tag = "v" + version
    repo = args.repo or guess_repo()

    print("插件 %s  版本 %s  tag %s  仓库 %s" % (KEY, version, tag, repo))
    dirty = git("status", "--porcelain")
    if dirty:
        print("[!] 工作区有未提交的改动，发布出去的是提交里的版本：")
        print("   " + "\n   ".join(dirty.splitlines()[:8]))

    zp = build_zip(version)
    print("安装包：%s（%.0f KB）" % (zp, os.path.getsize(zp) / 1024))
    with zipfile.ZipFile(zp) as z:
        names = z.namelist()
    if names[0].split("/")[0] != KEY:
        print("[!] 包内顶层目录不是 %s，平台装不上" % KEY)
        sys.exit(1)
    print("包结构：%s/ 下 %d 个文件" % (KEY, len(names)))
    if args.dry_run:
        for n in names:
            print("   ", n)
        return

    tok = load_token(args.token)
    if not args.no_create:
        ensure_repo(repo, tok)

    if args.push:
        branch = git("rev-parse", "--abbrev-ref", "HEAD") or "main"
        print("推送到 %s %s …" % (repo, branch))
        r = subprocess.run(["git", "-C", ROOT, "push", "-u", "origin", branch],
                           capture_output=True, text=True, encoding="utf-8")
        print(r.stdout.strip() or r.stderr.strip())
        if r.returncode != 0:
            sys.exit(1)

    body = {
        "tag_name": tag,
        "target_commitish": git("rev-parse", "HEAD") or "main",
        "name": "%s 研发工时表对比与核对" % tag,
        "body": args.notes or default_notes(tag, version),
        "draft": False,
        "prerelease": False,
    }
    s, d = api("POST", "/repos/%s/releases" % repo, body, tok)
    if s == 422:
        s2, d = api("GET", "/repos/%s/releases/tags/%s" % (repo, tag), None, tok)
        if s2 != 200:
            print("建 Release 失败：%s %s" % (s, d))
            sys.exit(1)
        print("Release 已存在（tag %s），改为更新附件" % tag)
    elif s not in (200, 201):
        print("建 Release 失败：%s %s" % (s, d))
        sys.exit(1)

    rel_id = d["id"]
    asset_name = "%s-v%s.zip" % (ASSET_STEM, version)
    s3, assets = api("GET", "/repos/%s/releases/%d/assets" % (repo, rel_id), None, tok)
    if s3 == 200 and isinstance(assets, list):
        for a in assets:
            if a.get("name") == asset_name:
                api("DELETE", "/repos/%s/releases/assets/%d" % (repo, a["id"]), None, tok)
                print("已删除同名旧附件")

    with open(zp, "rb") as f:
        raw = f.read()
    s4, up = api("POST", "/repos/%s/releases/%d/assets?name=%s" % (repo, rel_id, asset_name),
                 None, tok, base=UPLOAD, raw=raw)
    if s4 not in (200, 201):
        print("上传附件失败：%s %s" % (s4, up))
        sys.exit(1)

    print("附件已上传：%s（%.0f KB）" % (up.get("name"), up.get("size", 0) / 1024))
    print("Release：%s" % d.get("html_url"))
    print("下载直链：%s" % up.get("browser_download_url"))


if __name__ == "__main__":
    main()
