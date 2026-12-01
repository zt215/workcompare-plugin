# -*- coding: utf-8 -*-
"""本地联调用：在没有平台的环境里把插件跑起来。

平台提供 `auth` 模块（current_user / login_required / get_db）和 `plugin_base.html`；
这里用假的顶上，让 views.py 原样加载，便于用 Flask test client 做端到端自检。

    python tools/dev_server.py            # 127.0.0.1:5099 起个页面手点
    python tools/selftest.py             # 直接跑接口自检
"""
from __future__ import annotations

import os
import sys
import types

PLUGIN = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BASE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "dev_base")


def _install_fake_auth():
    mod = types.ModuleType("auth")
    mod.current_user = lambda: {"id": 1, "name": "本地自检"}
    mod.login_required = lambda fn: fn

    def get_db():
        raise RuntimeError("本地联调无数据库")

    mod.get_db = get_db
    sys.modules["auth"] = mod


def make_app():
    if PLUGIN not in sys.path:
        sys.path.insert(0, PLUGIN)
    _install_fake_auth()
    from flask import Flask
    from jinja2 import ChoiceLoader, FileSystemLoader

    import views

    app = Flask(__name__, template_folder=os.path.join(PLUGIN, "templates"))
    app.jinja_loader = ChoiceLoader([
        FileSystemLoader(os.path.join(PLUGIN, "templates")),
        FileSystemLoader(BASE),
    ])
    app.register_blueprint(views.bp)
    return app


if __name__ == "__main__":
    make_app().run(host="127.0.0.1", port=int(os.environ.get("WC_PORT", "5099")), debug=False)
