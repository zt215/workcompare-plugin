# -*- coding: utf-8 -*-
"""开发期自检：插件内核（标准库 docx 解析）与桌面版（python-docx）结果是否一致。"""
import importlib.util
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
PLUGIN = os.path.dirname(HERE)
sys.path.insert(0, PLUGIN)

import wccore.core as pc  # noqa: E402


def load_desktop():
    path = os.path.join(r"C:\Users\周涛\Desktop\一合科技\数据对比工具\工时对比工具", "core.py")
    spec = importlib.util.spec_from_file_location("desktop_core", path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules["desktop_core"] = mod        # dataclass 需要模块已注册
    spec.loader.exec_module(mod)
    return mod


def main():
    dc = load_desktop()
    files = [
        os.path.join(r"C:\Users\周涛\Desktop\一合科技\数据对比工具",
                     "研发人员工时签字表_按日 (2).docx"),
        os.path.join(r"C:\Users\周涛\Desktop\一合科技\数据对比工具",
                     "研发人员工时签字表_按日 (3).docx"),
    ]
    ok = True
    for f in files:
        a = pc.parse_docx(f)
        b = dc.parse_docx(f)
        same_keys = set(a.blocks) == set(b.blocks)
        same_rows = all([r.values for r in a.blocks[k].rows] ==
                        [r.values for r in b.blocks[k].rows]
                        for k in set(a.blocks) & set(b.blocks))
        print(os.path.basename(f))
        print("  插件：表 %d 块 %d 行 %d" % (a.table_count, len(a.blocks), a.row_count))
        print("  桌面：表 %d 块 %d 行 %d" % (b.table_count, len(b.blocks), b.row_count))
        print("  键一致 %s / 行内容一致 %s" % (same_keys, same_rows))
        ok = ok and same_keys and same_rows and a.table_count == b.table_count
    print("\n结论：", "一致 ✔" if ok else "有差异 ✘")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
