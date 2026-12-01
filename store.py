# -*- coding: utf-8 -*-
"""按登录账号保存页面勾选项（生成哪些表、要不要核对）。

为什么不写文件：
  · 平台更新插件是整目录替换，写进插件目录的东西下次更新就没了；
  · 多人共用一个服务时文件只能存一份，A 的选项会盖掉 B 的。
落平台 MySQL（`from auth import get_db`），一人一行，读写都带 user_id。
数据库不可用时静默降级：不影响本次对比，只是下次要重新勾。
"""
from __future__ import annotations

import json
import logging
from datetime import datetime
from typing import Any, Dict

log = logging.getLogger(__name__)

TABLE = "plugin_workcompare_user_cfg"
_ENSURED = False


def _get_db():
    from auth import get_db
    return get_db()


def _ensure_table(cur) -> None:
    global _ENSURED
    if _ENSURED:
        return
    cur.execute(
        "CREATE TABLE IF NOT EXISTS `%s` (\n"
        "  user_id    INT        NOT NULL PRIMARY KEY,\n"
        "  cfg_json   MEDIUMTEXT,\n"
        "  updated_at DATETIME   NOT NULL\n"
        ") ENGINE=InnoDB DEFAULT CHARSET=utf8mb4" % TABLE
    )
    _ENSURED = True


def load(user_id: Any) -> Dict[str, Any]:
    try:
        uid = int(user_id or 0)
    except (TypeError, ValueError):
        return {}
    if uid <= 0:
        return {}
    try:
        db = _get_db()
        with db.cursor() as cur:
            _ensure_table(cur)
            cur.execute("SELECT cfg_json FROM `%s` WHERE user_id=%%s" % TABLE, (uid,))
            row = cur.fetchone()
        db.commit()
        if not row:
            return {}
        raw = row.get("cfg_json") if isinstance(row, dict) else row[0]
        data = json.loads(raw or "{}")
        return data if isinstance(data, dict) else {}
    except Exception as e:  # noqa: BLE001
        log.warning("读取选项失败 uid=%s: %s: %s", uid, type(e).__name__, e)
        return {}


def save(user_id: Any, cfg: Dict[str, Any]) -> bool:
    try:
        uid = int(user_id or 0)
    except (TypeError, ValueError):
        return False
    if uid <= 0 or not isinstance(cfg, dict):
        return False
    payload = json.dumps(cfg, ensure_ascii=False)
    now = datetime.now()
    try:
        db = _get_db()
        with db.cursor() as cur:
            _ensure_table(cur)
            cur.execute(
                "INSERT INTO `%s` (user_id, cfg_json, updated_at) VALUES (%%s, %%s, %%s)\n"
                "ON DUPLICATE KEY UPDATE cfg_json=%%s, updated_at=%%s" % TABLE,
                (uid, payload, now, payload, now))
        db.commit()
        return True
    except Exception as e:  # noqa: BLE001
        log.warning("保存选项失败 uid=%s: %s: %s", uid, type(e).__name__, e)
        return False
