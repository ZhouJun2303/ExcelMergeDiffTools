# -*- coding: utf-8 -*-
"""生成 Excel 合并冲突测试数据，并让当前仓库停留在冲突待解决状态。"""

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.stderr.write("缺少 Python 依赖 openpyxl，请先执行: python -m pip install openpyxl\n")
    sys.exit(1)

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

REPO_ROOT = Path(__file__).resolve().parent
GIT_DIR = REPO_ROOT / ".git"
STATE_FILE = GIT_DIR / "conflict-gen-state.json"
BACKUP_ROOT = GIT_DIR / "conflict-gen-backup"

BRANCH_BASE = "conflict-gen/base"
BRANCH_LOCAL = "conflict-gen/local"
BRANCH_REMOTE = "conflict-gen/remote"
OUR_BRANCHES = (BRANCH_BASE, BRANCH_LOCAL, BRANCH_REMOTE)

DEFAULT_DIR = "ConflictTest"
ATTR_FILE = ".gitattributes"
ATTR_CONTENT = "*.xlsx binary\n"

SELF_FILES = ("gen_conflict.py", "gen_conflict.bat")
DEFAULT_LARGE_ROWS = 100000
DEFAULT_LARGE_CONFLICTS = 500
MAX_EXTRA_ROWS = 200000

SCENARIO_ORDER = [
    "row",
    "col",
    "delrow",
    "delcol",
    "addrow-diff",
    "addrow-same",
    "addcol-diff",
    "addcol-same",
    "luban",
    "lang-addrow-diff",
    "lang-addrow-same",
    "cs",
    "large",
]

SCENARIOS = {
    "row": {
        "aliases": ["row", "row-conflict", "rowconflict", "行", "行冲突", "纯行冲突"],
        "file": "纯行冲突.xlsx",
        "title": "纯行冲突",
        "summary": "纯行冲突：两边修改同一行但改的是不同列，只触发行级修改冲突，不产生列冲突。",
        "details": [
            "k2：本地改“名称”，线上改“备注” → 行修改冲突",
            "k3：本地改“数值”，线上改“备注” → 行修改冲突",
            "k4：本地改“名称”，线上改“备注” → 行修改冲突",
            "k5：仅本地修改“名称” → 自动采用本地（非冲突）",
            "k6：仅线上修改“备注” → 自动采用线上（非冲突）",
            "k1 / k7：两侧均未修改（对照）",
        ],
        "versions": {
            "base": {
                "headers": ["Key", "名称", "数值", "备注"],
                "rows": [
                    ["k1", "苹果", "10", "基准"],
                    ["k2", "香蕉", "20", "基准"],
                    ["k3", "橙子", "30", "基准"],
                    ["k4", "葡萄", "40", "基准"],
                    ["k5", "西瓜", "50", "基准"],
                    ["k6", "草莓", "60", "基准"],
                    ["k7", "芒果", "70", "基准"],
                ],
            },
            "local": {
                "headers": ["Key", "名称", "数值", "备注"],
                "rows": [
                    ["k1", "苹果", "10", "基准"],
                    ["k2", "本地香蕉", "20", "基准"],
                    ["k3", "橙子", "330", "基准"],
                    ["k4", "本地葡萄", "40", "基准"],
                    ["k5", "本地西瓜", "50", "基准"],
                    ["k6", "草莓", "60", "基准"],
                    ["k7", "芒果", "70", "基准"],
                ],
            },
            "remote": {
                "headers": ["Key", "名称", "数值", "备注"],
                "rows": [
                    ["k1", "苹果", "10", "基准"],
                    ["k2", "香蕉", "20", "线上备注k2"],
                    ["k3", "橙子", "30", "线上备注k3"],
                    ["k4", "葡萄", "40", "线上备注k4"],
                    ["k5", "西瓜", "50", "基准"],
                    ["k6", "草莓", "60", "线上备注k6"],
                    ["k7", "芒果", "70", "基准"],
                ],
            },
        },
    },
    "col": {
        "aliases": ["col", "column", "column-conflict", "列", "列冲突"],
        "file": "列冲突.xlsx",
        "title": "列冲突",
        "summary": "列冲突：同一列被本地和线上分别在不同行修改，行本身没有双方同时改动。",
        "details": [
            "数值列：本地改 k1，线上改 k3 → 列冲突",
            "备注列：本地改 k1、k2，线上改 k4、k5 → 列冲突",
            "名称列：两侧均未修改",
            "各行均只有一侧修改，不产生行冲突",
        ],
        "versions": {
            "base": {
                "headers": ["Key", "名称", "数值", "备注"],
                "rows": [
                    ["k1", "苹果", "10", "基准A"],
                    ["k2", "香蕉", "20", "基准B"],
                    ["k3", "橙子", "30", "基准C"],
                    ["k4", "葡萄", "40", "基准D"],
                    ["k5", "西瓜", "50", "基准E"],
                ],
            },
            "local": {
                "headers": ["Key", "名称", "数值", "备注"],
                "rows": [
                    ["k1", "苹果", "101", "本地改A"],
                    ["k2", "香蕉", "20", "本地改B"],
                    ["k3", "橙子", "30", "基准C"],
                    ["k4", "葡萄", "40", "基准D"],
                    ["k5", "西瓜", "50", "基准E"],
                ],
            },
            "remote": {
                "headers": ["Key", "名称", "数值", "备注"],
                "rows": [
                    ["k1", "苹果", "10", "基准A"],
                    ["k2", "香蕉", "20", "基准B"],
                    ["k3", "橙子", "303", "基准C"],
                    ["k4", "葡萄", "40", "线上改D"],
                    ["k5", "西瓜", "50", "线上改E"],
                ],
            },
        },
    },
    "delrow": {
        "aliases": ["delrow", "del-row", "deleterow", "delete-row", "删除行", "删行"],
        "file": "删除行.xlsx",
        "title": "删除行",
        "summary": "删除行冲突：包含本地删行/线上改行、线上删行/本地改行，以及单侧删行（另一侧未改）四种情况。",
        "details": [
            "k1 / k6 / k7：两侧均未修改（对照）",
            "k2：本地删除，线上修改（数值=222、备注=线上改k2）→ 删除冲突（本地删）",
            "k3：线上删除，本地修改（名称=本地橙子、数值=330）→ 删除冲突（线上删）",
            "k4：本地删除，线上未修改 → 删除冲突（本地删）",
            "k5：线上删除，本地未修改 → 删除冲突（线上删）",
        ],
        "versions": {
            "base": {
                "headers": ["Key", "名称", "数值", "备注"],
                "rows": [
                    ["k1", "苹果", "10", "正常"],
                    ["k2", "香蕉", "20", "基准"],
                    ["k3", "橙子", "30", "基准"],
                    ["k4", "葡萄", "40", "基准"],
                    ["k5", "西瓜", "50", "基准"],
                    ["k6", "草莓", "60", "正常"],
                    ["k7", "芒果", "70", "正常"],
                ],
            },
            "local": {
                "headers": ["Key", "名称", "数值", "备注"],
                "rows": [
                    ["k1", "苹果", "10", "正常"],
                    ["k3", "本地橙子", "330", "基准"],
                    ["k5", "西瓜", "50", "基准"],
                    ["k6", "草莓", "60", "正常"],
                    ["k7", "芒果", "70", "正常"],
                ],
            },
            "remote": {
                "headers": ["Key", "名称", "数值", "备注"],
                "rows": [
                    ["k1", "苹果", "10", "正常"],
                    ["k2", "香蕉", "222", "线上改k2"],
                    ["k4", "葡萄", "40", "基准"],
                    ["k6", "草莓", "60", "正常"],
                    ["k7", "芒果", "70", "正常"],
                ],
            },
        },
    },
    "delcol": {
        "aliases": ["delcol", "del-col", "deletecol", "delete-col", "column-delete", "删除列", "删列"],
        "file": "删除列.xlsx",
        "title": "删除列",
        "summary": "删除列冲突：本地/线上各自删除不同列，并包含“一侧删列、另一侧修改该列”的情况。",
        "details": [
            "备注列：本地删除，线上修改（k1、k3）→ 删列 vs 改列",
            "单价列：本地删除，线上未改",
            "名称列：线上删除，本地未改",
            "总价列：线上删除，本地修改（k2=66、k4=176）→ 删列 vs 改列",
            "数值列：两侧均未改",
        ],
        "versions": {
            "base": {
                "headers": ["Key", "名称", "数值", "备注", "单价", "总价"],
                "rows": [
                    ["k1", "苹果", "10", "基准A", "2.5", "25"],
                    ["k2", "香蕉", "20", "基准B", "3", "60"],
                    ["k3", "橙子", "30", "基准C", "3.5", "105"],
                    ["k4", "葡萄", "40", "基准D", "4", "160"],
                ],
            },
            "local": {
                "headers": ["Key", "名称", "数值", "总价"],
                "rows": [
                    ["k1", "苹果", "10", "25"],
                    ["k2", "香蕉", "20", "66"],
                    ["k3", "橙子", "30", "105"],
                    ["k4", "葡萄", "40", "176"],
                ],
            },
            "remote": {
                "headers": ["Key", "数值", "备注", "单价"],
                "rows": [
                    ["k1", "10", "线上改A", "2.5"],
                    ["k2", "20", "基准B", "3"],
                    ["k3", "30", "线上改C", "3.5"],
                    ["k4", "40", "基准D", "4"],
                ],
            },
        },
    },
}


def _luban_sheet(name, rows):
    return {"name": name, "header_rows": 4, "rows": rows}


def _build_luban_scenario():
    item_headers = [
        ["道具ID", "道具名称", "道具品质", "道具类型", "出售价格", "堆叠上限", "描述"],
        ["int", "string", "enum(ItemQuality)", "enum(ItemType)", "int", "int", "string"],
        ["primary", None, None, None, None, None, None],
        ["Id", "Name", "Quality", "Type", "SellPrice", "MaxStack", "Desc"],
    ]
    item_base = [
        [1001, "苹果", 1, "Food", 10, 99, "基准"],
        [1002, "香蕉", 1, "Food", 12, 99, "基准"],
        [1003, "橙子", 1, "Food", 15, 99, "基准"],
        [1004, "葡萄", 2, "Food", 25, 99, "基准"],
        [1005, "西瓜", 2, "Food", 30, 99, "基准"],
        [1006, "草莓", 3, "Food", 40, 99, "基准"],
        [1007, "芒果", 3, "Food", 50, 99, "基准"],
    ]
    item_local = [
        [1001, "苹果", 1, "Food", 10, 99, "基准"],
        [1002, "本地香蕉", 1, "Food", 12, 99, "基准"],
        [1003, "橙子", 1, "Food", 15, 999, "基准"],
        [1004, "本地葡萄", 2, "Food", 25, 99, "基准"],
        [1005, "本地西瓜", 2, "Food", 30, 99, "基准"],
        [1006, "草莓", 3, "Food", 40, 99, "基准"],
        [1007, "芒果", 3, "Food", 50, 99, "基准"],
    ]
    item_remote = [
        [1001, "苹果", 1, "Food", 10, 99, "基准"],
        [1002, "香蕉", 1, "Food", 12, 99, "线上描述香蕉"],
        [1003, "橙子", 1, "Food", 150, 99, "基准"],
        [1004, "葡萄", 2, "Food", 25, 99, "线上描述葡萄"],
        [1005, "西瓜", 2, "Food", 30, 99, "基准"],
        [1006, "草莓", 3, "Food", 40, 99, "线上描述草莓"],
        [1007, "芒果", 3, "Food", 50, 99, "基准"],
    ]

    drop_headers = [
        ["掉落ID", "道具ID", "掉落数量", "权重", "备注"],
        ["int", "int", "int", "int", "string"],
        ["primary", None, None, None, None],
        ["DropId", "ItemId", "Count", "Weight", "Note"],
    ]
    drop_base = [
        [2001, 1001, 1, 100, "正常"],
        [2002, 1002, 2, 100, "基准"],
        [2003, 1003, 3, 100, "基准"],
        [2004, 1004, 4, 100, "基准"],
        [2005, 1005, 5, 100, "基准"],
        [2006, 1006, 6, 100, "正常"],
    ]
    drop_local = [
        [2001, 1001, 1, 100, "正常"],
        [2003, 1003, 33, 100, "本地改2003"],
        [2005, 1005, 5, 100, "基准"],
        [2006, 1006, 6, 100, "正常"],
    ]
    drop_remote = [
        [2001, 1001, 1, 100, "正常"],
        [2002, 1002, 2, 222, "线上改2002"],
        [2004, 1004, 4, 100, "基准"],
        [2006, 1006, 6, 100, "正常"],
    ]

    lang_headers = [
        ["引导ID", "简体中文", "繁体中文", "英语", "日语"],
        ["string", "string", "string", "string", "string"],
        ["num=1", None, None, None, None],
        ["Id", "ChineseSimplified", "ChineseTraditional", "English", "Japanese"],
    ]
    lang_base = [
        ["UILoading_0", "检查版本号...", "檢查版本號...", "Checking patch number...", "バージョンを確認しています…"],
        ["UILoading_1", "检查更新...", "檢查更新...", "Checking for patches...", "アップデートを確認しています…"],
        ["UILoading_2", "解压资源", "解壓資源", "Unpacking resources...", "リソースを解凍しています"],
        ["UILoading_3", "载入中", "載入中", "Loading...", "ロード中"],
        ["UILoading_4", "解锁内容", "解鎖內容", "Unlocking content...", "コンテンツを解放しています"],
    ]
    lang_local = [
        ["UILoading_0", "检查版本号...", "檢查版本號...", "Checking patch number...(Local)", "バージョンを確認しています…"],
        ["UILoading_1", "检查更新...", "檢查更新...", "Checking for patches...", "アップデートを確認しています…(Local)"],
        ["UILoading_2", "解压资源", "解壓資源", "Unpacking resources...", "リソースを解凍しています"],
        ["UILoading_3", "载入中", "載入中", "Loading...", "ロード中"],
        ["UILoading_4", "解锁内容", "解鎖內容", "Unlocking content...", "コンテンツを解放しています"],
    ]
    lang_remote = [
        ["UILoading_0", "检查版本号...", "檢查版本號...", "Checking patch number...", "バージョンを確認しています…"],
        ["UILoading_1", "检查更新...", "檢查更新...", "Checking for patches...", "アップデートを確認しています…"],
        ["UILoading_2", "解压资源", "解壓資源", "Unpacking resources...", "リソースを解凍しています"],
        ["UILoading_3", "载入中", "載入中", "Loading...(Remote)", "ロード中"],
        ["UILoading_4", "解锁内容", "解鎖內容", "Unlocking content...", "コンテンツを解放しています(Remote)"],
    ]

    aot_base_headers = [
        ["配置ID", "简体中文", "繁体中文", "英语", "日语", "备注"],
        ["string", "string", "string", "string", "string", "string"],
        ["num=1", None, None, None, None, None],
        ["Id", "ChineseSimplified", "ChineseTraditional", "English", "Japanese", "Remark"],
    ]
    aot_base = [
        ["0", "检查版本号...", "檢查版本號...", "Checking patch number...", "バージョンを確認しています…", "基准A"],
        ["1", "检查更新...", "檢查更新...", "Checking for patches...", "アップデートを確認しています…", "基准B"],
        ["2", "解压资源", "解壓資源", "Unpacking resources...", "リソースを解凍しています", "基准C"],
        ["3", "载入中", "載入中", "Loading...", "ロード中", "基准D"],
    ]
    aot_local_headers = [
        ["配置ID", "简体中文", "英语", "日语"],
        ["string", "string", "string", "string"],
        ["num=1", None, None, None],
        ["Id", "ChineseSimplified", "English", "Japanese"],
    ]
    aot_local = [
        ["0", "检查版本号...", "Checking patch number...", "バージョンを確認しています…"],
        ["1", "检查更新...", "Checking for patches...(Local)", "アップデートを確認しています…"],
        ["2", "解压资源", "Unpacking resources...", "リソースを解凍しています"],
        ["3", "载入中", "Loading...(Local)", "ロード中"],
    ]
    aot_remote_headers = [
        ["配置ID", "简体中文", "繁体中文", "备注"],
        ["string", "string", "string", "string"],
        ["num=1", None, None, None],
        ["Id", "ChineseSimplified", "ChineseTraditional", "Remark"],
    ]
    aot_remote = [
        ["0", "检查版本号...", "檢查版本號...", "线上改A"],
        ["1", "检查更新...", "檢查更新...", "基准B"],
        ["2", "解压资源", "解壓資源...", "线上改C"],
        ["3", "载入中", "載入中", "基准D"],
    ]

    return {
        "aliases": ["luban", "luban表", "luban配置表", "配置表", "鲁班"],
        "title": "Luban 配置表",
        "summary": "Luban 格式配置表（两张 xlsx）：4 行表头（中文、类型、约束、字段名），覆盖纯行冲突、删除行、列冲突、删除列。",
        "details": [
            "Luban_道具表.xlsx / TbItem：纯行冲突（1002/1003/1004 两侧改同行不同列；1005 仅本地改、1006 仅线上改）",
            "Luban_道具表.xlsx / TbItemDrop：删除行（2002 本地删/线上改；2003 线上删/本地改；2004 本地删；2005 线上删）",
            "Luban_语言表.xlsx / TbLanguage：列冲突（英语列两侧异行修改；日语列两侧异行修改）",
            "Luban_语言表.xlsx / TbLanguageAOT：删除列（本地删“繁体中文”“备注”，线上删“英语”“日语”，含删列 vs 改列）",
        ],
        "files": {
            "Luban_道具表.xlsx": {
                "base": {
                    "sheets": [
                        _luban_sheet("TbItem", item_headers + item_base),
                        _luban_sheet("TbItemDrop", drop_headers + drop_base),
                    ]
                },
                "local": {
                    "sheets": [
                        _luban_sheet("TbItem", item_headers + item_local),
                        _luban_sheet("TbItemDrop", drop_headers + drop_local),
                    ]
                },
                "remote": {
                    "sheets": [
                        _luban_sheet("TbItem", item_headers + item_remote),
                        _luban_sheet("TbItemDrop", drop_headers + drop_remote),
                    ]
                },
            },
            "Luban_语言表.xlsx": {
                "base": {
                    "sheets": [
                        _luban_sheet("TbLanguage", lang_headers + lang_base),
                        _luban_sheet("TbLanguageAOT", aot_base_headers + aot_base),
                    ]
                },
                "local": {
                    "sheets": [
                        _luban_sheet("TbLanguage", lang_headers + lang_local),
                        _luban_sheet("TbLanguageAOT", aot_local_headers + aot_local),
                    ]
                },
                "remote": {
                    "sheets": [
                        _luban_sheet("TbLanguage", lang_headers + lang_remote),
                        _luban_sheet("TbLanguageAOT", aot_remote_headers + aot_remote),
                    ]
                },
            },
        },
    }


SCENARIOS["luban"] = _build_luban_scenario()


def _build_lang_addrow_scenarios():
    lang_headers = [
        ["引导ID", "简体中文", "繁体中文", "英语", "日语"],
        ["string", "string", "string", "string", "string"],
        ["num=1", None, None, None, None],
        ["Id", "ChineseSimplified", "ChineseTraditional", "English", "Japanese"],
    ]
    base_rows = [
        ["UILoading_0", "检查版本号...", "檢查版本號...", "Checking patch number...", "バージョンを確認しています…"],
        ["UILoading_1", "检查更新...", "檢查更新...", "Checking for patches...", "アップデートを確認しています…"],
        ["UILoading_2", "解压资源", "解壓資源", "Unpacking resources...", "リソースを解凍しています"],
        ["UILoading_3", "载入中", "載入中", "Loading...", "ロード中"],
    ]

    diff_local_rows = [
        base_rows[0],
        ["UILoading_Local_1", "本地引导文案一", "本地引導文案一", "Local loading text 1", "ローカル案内1"],
        base_rows[1],
        base_rows[2],
        ["UILoading_Local_2", "本地引导文案二", "本地引導文案二", "Local loading text 2", "ローカル案内2"],
        base_rows[3],
    ]
    diff_remote_rows = [
        base_rows[0],
        base_rows[1],
        ["UILoading_Remote_1", "线上引导文案一", "線上引導文案一", "Remote loading text 1", "リモート案内1"],
        base_rows[2],
        base_rows[3],
        ["UILoading_Remote_2", "线上引导文案二", "線上引導文案二", "Remote loading text 2", "リモート案内2"],
    ]
    SCENARIOS["lang-addrow-diff"] = {
        "aliases": ["lang-addrow-diff", "langaddrowdiff", "lang-row-add-diff",
                    "语言表新增行不同行", "语言表-新增行-不同行", "语言表新增行-不同行", "语言表新增行不同"],
        "file": "Luban_语言表-新增行-不同行.xlsx",
        "title": "语言表-新增行（不同行）",
        "summary": "语言表新增行-不同行：Luban 语言表（4 行表头），本地与线上各自新增不同的行，key 与插入位置都不同，不应产生新增冲突。",
        "details": [
            "本地新增：UILoading_Local_1（插在 UILoading_0 后）、UILoading_Local_2（插在 UILoading_2 后）",
            "线上新增：UILoading_Remote_1（插在 UILoading_1 后）、UILoading_Remote_2（插在 UILoading_3 后）",
            "两侧新增行的 key 和位置都不同 → 不应产生新增冲突，合并结果应同时保留 4 行",
            "原 UILoading_0~UILoading_3 数据未修改",
        ],
        "versions": {
            "base": {"sheets": [_luban_sheet("TbLanguage", lang_headers + base_rows)]},
            "local": {"sheets": [_luban_sheet("TbLanguage", lang_headers + diff_local_rows)]},
            "remote": {"sheets": [_luban_sheet("TbLanguage", lang_headers + diff_remote_rows)]},
        },
    }

    same_local_rows = [
        base_rows[0],
        ["UILoading_New", "新增提示（本地）", "新增提示（本地）", "New tip (Local)", "新規ヒント（ローカル）"],
        base_rows[1],
        base_rows[2],
        ["UILoading_Same", "共同新增文案", "共同新增文案", "Shared new text", "共同追加テキスト"],
        base_rows[3],
    ]
    same_remote_rows = [
        base_rows[0],
        ["UILoading_New", "新增提示（线上）", "新增提示（線上）", "New tip (Remote)", "新規ヒント（リモート）"],
        base_rows[1],
        base_rows[2],
        ["UILoading_Same", "共同新增文案", "共同新增文案", "Shared new text", "共同追加テキスト"],
        base_rows[3],
    ]
    SCENARIOS["lang-addrow-same"] = {
        "aliases": ["lang-addrow-same", "langaddrowsame", "lang-row-add-same",
                    "语言表新增行同一行", "语言表-新增行-同一行", "语言表新增行-同一行", "语言表新增行同行", "语言表新增行相同"],
        "file": "Luban_语言表-新增行-同一行.xlsx",
        "title": "语言表-新增行（同一行）",
        "summary": "语言表新增行-同一行：Luban 语言表（4 行表头），两侧在同一位置新增同一 key，值不同为新增冲突，值相同为两边同增。",
        "details": [
            "UILoading_New：本地与线上都在 UILoading_0 后新增同一 key，但文案不同 → 新增冲突（行）",
            "UILoading_Same：本地与线上都在 UILoading_2 后新增同一 key 且文案相同 → 两边同增，无冲突",
            "原 UILoading_0~UILoading_3 数据未修改",
        ],
        "versions": {
            "base": {"sheets": [_luban_sheet("TbLanguage", lang_headers + base_rows)]},
            "local": {"sheets": [_luban_sheet("TbLanguage", lang_headers + same_local_rows)]},
            "remote": {"sheets": [_luban_sheet("TbLanguage", lang_headers + same_remote_rows)]},
        },
    }


_build_lang_addrow_scenarios()


def _build_cs_scenario():
    base_code = """\
// 冲突测试示例：.cs 文本文件
// 本地(conflict-gen/local) 与线上(conflict-gen/remote) 修改了相同代码行
using System;
using System.Collections.Generic;
using UnityEngine;

namespace Hlwd.AO
{
    public class GameLauncher : MonoBehaviour
    {
        public static GameLauncher Instance;

        private Fsm _fsm = new Fsm();
        private int _retryCount = 3;
        private readonly List<string> _loadedModules = new List<string>();

        private void Awake()
        {
            Instance = this;
            DontDestroyOnLoad(gameObject);
            InitFsm();
        }

        private void InitFsm()
        {
            _fsm.AddState(new ProcedureGetGBABTestParams(GameProcedureState.InitABTest, _fsm));
            _fsm.AddState(new ProcedureCheckHotfix(GameProcedureState.CheckHotfix, _fsm));
            _fsm.AddState(new ProcedureDownloadAssets(GameProcedureState.DownloadAssets, _fsm));
            _fsm.AddState(new ProcedureStartGame(GameProcedureState.StartGame, _fsm));
            _fsm.AddState(new ProcedureExitGame(GameProcedureState.ExitGame, _fsm));
            _fsm.StartFsm(GameProcedureState.Launch);
        }

        public int GetRetryCount()
        {
            return _retryCount;
        }

        public void SetRetryCount(int count)
        {
            _retryCount = Mathf.Max(0, count);
        }

        public bool IsModuleLoaded(string name)
        {
            return _loadedModules.Contains(name);
        }

        public void RegisterModule(string name)
        {
            if (!string.IsNullOrEmpty(name) && !_loadedModules.Contains(name))
            {
                _loadedModules.Add(name);
            }
        }

        public void OnApplicationQuit()
        {
            Debug.Log("GameLauncher quit");
            Instance = null;
        }
    }
}
"""
    local_code = """\
// 冲突测试示例：.cs 文本文件
// 本地(conflict-gen/local) 与线上(conflict-gen/remote) 修改了相同代码行
using System;
using System.Collections.Generic;
using UnityEngine;

namespace Hlwd.AO
{
    public class GameLauncher : MonoBehaviour
    {
        public static GameLauncher Instance;

        private Fsm _fsm = new Fsm();
        private int _retryCount = 5;
        private readonly List<string> _loadedModules = new List<string>();

        private void Awake()
        {
            Instance = this;
            DontDestroyOnLoad(gameObject);
            InitFsm();
        }

        private void InitFsm()
        {
            _fsm.AddState(new ProcedureGetGBABTestParams(GameProcedureState.InitABTest, _fsm));
            _fsm.AddState(new ProcedureCheckHotfix(GameProcedureState.CheckHotfix, _fsm, force: true));
            _fsm.AddState(new ProcedureDownloadAssets(GameProcedureState.DownloadAssets, _fsm, retry: 3));
            _fsm.AddState(new ProcedureStartGame(GameProcedureState.StartGame, _fsm));
            _fsm.AddState(new ProcedureExitGame(GameProcedureState.ExitGame, _fsm));
            _fsm.StartFsm(GameProcedureState.Launch);
        }

        public int GetRetryCount()
        {
            return Mathf.Max(0, _retryCount);
        }

        public void SetRetryCount(int count)
        {
            _retryCount = Mathf.Max(0, count);
        }

        public bool IsModuleLoaded(string name)
        {
            return !string.IsNullOrEmpty(name) && _loadedModules.Contains(name);
        }

        public void RegisterModule(string name)
        {
            if (!string.IsNullOrEmpty(name) && !_loadedModules.Contains(name))
            {
                _loadedModules.Add(name);
            }
        }

        public void OnApplicationQuit()
        {
            Debug.Log("GameLauncher quit (local)");
            Instance = null;
        }
    }
}
"""
    remote_code = """\
// 冲突测试示例：.cs 文本文件
// 本地(conflict-gen/local) 与线上(conflict-gen/remote) 修改了相同代码行
using System;
using System.Collections.Generic;
using UnityEngine;

namespace Hlwd.AO
{
    public class GameLauncher : MonoBehaviour
    {
        public static GameLauncher Instance;

        private Fsm _fsm = new Fsm();
        private int _retryCount = 1;
        private readonly List<string> _loadedModules = new List<string>();

        private void Awake()
        {
            Instance = this;
            DontDestroyOnLoad(gameObject);
            InitFsm();
        }

        private void InitFsm()
        {
            _fsm.AddState(new ProcedureGetGBABTestParams(GameProcedureState.InitABTest, _fsm));
            _fsm.AddState(new ProcedureCheckHotfix(GameProcedureState.CheckHotfix, _fsm, force: false));
            _fsm.AddState(new ProcedureDownloadAssets(GameProcedureState.DownloadAssets, _fsm, retry: 5));
            _fsm.AddState(new ProcedureStartGame(GameProcedureState.StartGame, _fsm));
            _fsm.AddState(new ProcedureExitGame(GameProcedureState.ExitGame, _fsm));
            _fsm.StartFsm(GameProcedureState.Launch);
        }

        public int GetRetryCount()
        {
            return _retryCount > 0 ? _retryCount : 1;
        }

        public void SetRetryCount(int count)
        {
            _retryCount = Mathf.Clamp(count, 0, 10);
        }

        public bool IsModuleLoaded(string name)
        {
            return _loadedModules.Contains(name);
        }

        public void RegisterModule(string name)
        {
            if (!string.IsNullOrEmpty(name) && !_loadedModules.Contains(name))
            {
                _loadedModules.Add(name);
            }
        }

        public void OnApplicationQuit()
        {
            Debug.Log("GameLauncher quit (remote)");
            Instance = null;
        }
    }
}
"""
    return {
        "aliases": ["cs", "csharp", "c#", ".cs", "cs冲突", "代码冲突"],
        "title": ".cs 文件冲突",
        "summary": "C# 文本文件冲突：本地与线上修改同一批代码行，合并时保留标准 <<<<<<< ======= >>>>>>> 冲突标记。",
        "details": [
            "ConflictTest/GameLauncher.cs：字段 _retryCount 初始值两侧不同 → 文本冲突",
            "InitFsm：CheckHotfix / DownloadAssets 两行参数两侧不同 → 文本冲突",
            "GetRetryCount：返回值实现两侧不同 → 文本冲突",
            "OnApplicationQuit：日志文案两侧不同 → 文本冲突",
            "IsModuleLoaded 仅本地修改，SetRetryCount 仅线上修改 → 非冲突改动（用于验证自动合并）",
        ],
        "files": {
            "GameLauncher.cs": {
                "base": {"text": base_code},
                "local": {"text": local_code},
                "remote": {"text": remote_code},
            }
        },
    }


SCENARIOS["cs"] = _build_cs_scenario()


def _register_add_scenarios():
    def make(aliases, filename, title, summary, details,
             base_headers, base_rows, local_headers, local_rows, remote_headers, remote_rows):
        return {
            "aliases": aliases,
            "file": filename,
            "title": title,
            "summary": summary,
            "details": details,
            "versions": {
                "base": {"headers": base_headers, "rows": base_rows},
                "local": {"headers": local_headers, "rows": local_rows},
                "remote": {"headers": remote_headers, "rows": remote_rows},
            },
        }

    base_headers = ["Key", "名称", "数值", "备注"]
    base_rows = [
        ["k1", "苹果", "10", "基准"],
        ["k2", "香蕉", "20", "基准"],
        ["k3", "橙子", "30", "基准"],
        ["k4", "葡萄", "40", "基准"],
        ["k5", "西瓜", "50", "基准"],
        ["k6", "草莓", "60", "基准"],
    ]

    SCENARIOS["addrow-diff"] = make(
        ["addrow-diff", "addrowdiff", "addrow_diff", "row-add-diff",
         "新增行不同行", "新增行-不同行", "行新增不同行", "新增行不同"],
        "新增行-不同行.xlsx",
        "新增行（不同行）",
        "新增行-不同行：本地与线上各自新增不同的行，key 与插入位置都不同，不应产生新增冲突。",
        [
            "本地新增：k1-local（插在 k1 后）、k4-local（插在 k4 后）",
            "线上新增：k3-remote（插在 k3 后）、k6-remote（插在 k6 后）",
            "两侧新增行的 key 和位置都不同 → 不应产生新增冲突，合并结果应同时保留 4 行",
            "原 k1~k6 数据未修改",
        ],
        base_headers, base_rows,
        base_headers,
        [
            ["k1", "苹果", "10", "基准"],
            ["k1-local", "本地新增1", "101", "本地新增"],
            ["k2", "香蕉", "20", "基准"],
            ["k3", "橙子", "30", "基准"],
            ["k4", "葡萄", "40", "基准"],
            ["k4-local", "本地新增2", "401", "本地新增"],
            ["k5", "西瓜", "50", "基准"],
            ["k6", "草莓", "60", "基准"],
        ],
        base_headers,
        [
            ["k1", "苹果", "10", "基准"],
            ["k2", "香蕉", "20", "基准"],
            ["k3", "橙子", "30", "基准"],
            ["k3-remote", "线上新增1", "301", "线上新增"],
            ["k4", "葡萄", "40", "基准"],
            ["k5", "西瓜", "50", "基准"],
            ["k6", "草莓", "60", "基准"],
            ["k6-remote", "线上新增2", "601", "线上新增"],
        ],
    )

    row_same_base = [
        ["k1", "苹果", "10", "基准"],
        ["k2", "香蕉", "20", "基准"],
        ["k3", "橙子", "30", "基准"],
        ["k4", "葡萄", "40", "基准"],
        ["k5", "西瓜", "50", "基准"],
    ]
    SCENARIOS["addrow-same"] = make(
        ["addrow-same", "addrowsame", "addrow_same", "row-add-same",
         "新增行同一行", "新增行-同一行", "新增行同行", "新增行相同"],
        "新增行-同一行.xlsx",
        "新增行（同一行）",
        "新增行-同一行：两侧在同一位置新增同一 key，值不同为新增冲突，值相同为两边同增。",
        [
            "k1-new：本地与线上都在 k1 后新增同一 key，但内容不同 → 新增冲突（行）",
            "k3-same：本地与线上都在 k3 后新增同一 key 且内容相同 → 两边同增，无冲突",
            "原 k1~k5 数据未修改",
        ],
        base_headers, row_same_base,
        base_headers,
        [
            ["k1", "苹果", "10", "基准"],
            ["k1-new", "本地新增", "100", "本地"],
            ["k2", "香蕉", "20", "基准"],
            ["k3", "橙子", "30", "基准"],
            ["k3-same", "共同新增", "300", "一致"],
            ["k4", "葡萄", "40", "基准"],
            ["k5", "西瓜", "50", "基准"],
        ],
        base_headers,
        [
            ["k1", "苹果", "10", "基准"],
            ["k1-new", "线上新增", "200", "线上"],
            ["k2", "香蕉", "20", "基准"],
            ["k3", "橙子", "30", "基准"],
            ["k3-same", "共同新增", "300", "一致"],
            ["k4", "葡萄", "40", "基准"],
            ["k5", "西瓜", "50", "基准"],
        ],
    )

    col_base_headers = ["Key", "名称", "数值", "备注"]
    col_base_rows = [
        ["k1", "苹果", "10", "基准"],
        ["k2", "香蕉", "20", "基准"],
        ["k3", "橙子", "30", "基准"],
        ["k4", "葡萄", "40", "基准"],
    ]
    SCENARIOS["addcol-diff"] = make(
        ["addcol-diff", "addcoldiff", "addcol_diff", "col-add-diff",
         "新增列不同列", "新增列-不同列", "新增列不同"],
        "新增列-不同列.xlsx",
        "新增列（不同列）",
        "新增列-不同列：本地与线上各自新增不同的列，列名与插入位置都不同，不应产生新增列冲突。",
        [
            "本地新增列：本地扩展（追加在“备注”后，第 5 列），值 本地L1~本地L4",
            "线上新增列：线上扩展（插入在“名称”后，第 3 列），值 线上R1~线上R4",
            "两侧新增列的表头名和位置都不同 → 不应产生新增列冲突，合并结果应同时保留两列",
            "原有 Key / 名称 / 数值 / 备注 未修改",
        ],
        col_base_headers, col_base_rows,
        ["Key", "名称", "数值", "备注", "本地扩展"],
        [
            ["k1", "苹果", "10", "基准", "本地L1"],
            ["k2", "香蕉", "20", "基准", "本地L2"],
            ["k3", "橙子", "30", "基准", "本地L3"],
            ["k4", "葡萄", "40", "基准", "本地L4"],
        ],
        ["Key", "名称", "线上扩展", "数值", "备注"],
        [
            ["k1", "苹果", "线上R1", "10", "基准"],
            ["k2", "香蕉", "线上R2", "20", "基准"],
            ["k3", "橙子", "线上R3", "30", "基准"],
            ["k4", "葡萄", "线上R4", "40", "基准"],
        ],
    )

    SCENARIOS["addcol-same"] = make(
        ["addcol-same", "addcolsame", "addcol_same", "col-add-same",
         "新增列同一列", "新增列统一列", "新增列-同一列", "新增列同列", "新增列相同"],
        "新增列-同一列.xlsx",
        "新增列（同一列）",
        "新增列-同一列：两侧在同一位置新增同名列，值不同为列冲突，值相同为两边同增。",
        [
            "活动加成：两侧都在第 4 列新增同名列，但值不同 → 新增列冲突",
            "备注：两侧都在第 5 列新增同名列且值相同 → 两边同增列，无冲突",
            "原有 Key / 名称 / 数值 未修改",
        ],
        ["Key", "名称", "数值"],
        [
            ["k1", "苹果", "10"],
            ["k2", "香蕉", "20"],
            ["k3", "橙子", "30"],
            ["k4", "葡萄", "40"],
        ],
        ["Key", "名称", "数值", "活动加成", "备注"],
        [
            ["k1", "苹果", "10", "本地A", "一致1"],
            ["k2", "香蕉", "20", "本地B", "一致2"],
            ["k3", "橙子", "30", "本地C", "一致3"],
            ["k4", "葡萄", "40", "本地D", "一致4"],
        ],
        ["Key", "名称", "数值", "活动加成", "备注"],
        [
            ["k1", "苹果", "10", "线上A", "一致1"],
            ["k2", "香蕉", "20", "线上B", "一致2"],
            ["k3", "橙子", "30", "线上C", "一致3"],
            ["k4", "葡萄", "40", "线上D", "一致4"],
        ],
    )


_register_add_scenarios()


LARGE_HEADERS = ["Key", "名称", "数值", "备注", "类型", "权重", "描述", "标签"]
LARGE_ADDCOL_HEADERS = ["Key", "名称", "数值", "备注", "类型", "权重"]
LARGE_COL_CONFLICT_COLUMNS = (2, 3, 5, 6)
LARGE_FILE_KINDS = [
    ("大文件-行冲突.xlsx", "row"),
    ("大文件-列冲突.xlsx", "col"),
    ("大文件-新增行-不同行.xlsx", "addrow-diff"),
    ("大文件-新增行-同一行.xlsx", "addrow-same"),
    ("大文件-新增列-不同列.xlsx", "addcol-diff"),
    ("大文件-新增列-同一列.xlsx", "addcol-same"),
    ("大文件-删除行.xlsx", "delrow"),
    ("大文件-删除列.xlsx", "delcol"),
]
LARGE_FILES = [name for name, _ in LARGE_FILE_KINDS]
LARGE_KIND_BY_FILE = dict(LARGE_FILE_KINDS)


def _build_large_scenario():
    return {
        "aliases": ["large", "big", "bigfile", "big-file", "excel大文件", "大文件", "大表", "性能", "性能测试", "perf"],
        "title": "Excel 大文件",
        "summary": "Excel 大文件（性能测试）：8 张大表，覆盖行冲突/列冲突/新增行/新增列/删除行/删除列，冲突均匀分布全表、从上到下贯穿整张表。",
        "details": [
            "大文件-行冲突.xlsx：冲突行从上到下均匀分布，同一行本地改“名称”、线上改“备注” → 行冲突",
            "大文件-列冲突.xlsx：冲突行从上到下均匀分布，数值/备注/权重/描述 4 列上本地与线上交替修改不同行 → 列冲突",
            "大文件-新增行-不同行.xlsx：本地/线上在全表不同位置各自新增不同 key 的行 → 无新增冲突",
            "大文件-新增行-同一行.xlsx：两侧在相同位置新增同 key 行，%d 行值不同 → 新增冲突；另 %d 行值相同 → 两边同增" % (DEFAULT_LARGE_CONFLICTS, DEFAULT_LARGE_CONFLICTS),
            "大文件-新增列-不同列.xlsx：本地末尾新增“本地扩展”，线上在“名称”后新增“线上扩展”，整列填满全部行 → 无新增列冲突",
            "大文件-新增列-同一列.xlsx：两侧新增“活动加成”（冲突行值不同）和“共同备注”（值相同）→ 新增列冲突 / 两边同增",
            "大文件-删除行.xlsx：删除冲突从上到下均匀分布，一半本地删/线上改，一半线上删/本地改",
            "大文件-删除列.xlsx：本地删“扩展A”“扩展C”，线上删“扩展B”“扩展D”，并在对方保留列上从上到下改值 → 删列冲突",
            "每张表默认 %d 行数据、%d 行冲突（均匀分布全表），可用 -n/--extra-rows、-r/--conflict-rows 调整（冲突行数不超过数据行数的一半）"
            % (DEFAULT_LARGE_ROWS, DEFAULT_LARGE_CONFLICTS),
        ],
        "files": {name: None for name in LARGE_FILES},
    }


SCENARIOS["large"] = _build_large_scenario()


def _spread_indices(total, count):
    if count <= 0 or total <= 0:
        return []
    count = min(count, total)
    return [int((i + 0.5) * total / count) for i in range(count)]


def _large_row(i):
    return [
        "x%d" % i,
        "道具%d" % i,
        str(i),
        "备注%d" % i,
        "Food" if i % 2 else "Material",
        str((i * 7) % 1000),
        "描述%d" % i,
        "标签%d" % (i % 10),
    ]


def build_large_version(filename, version, rows_count, conflicts):
    kind = LARGE_KIND_BY_FILE.get(filename)
    if kind is None:
        fatal("未知大文件: %s" % filename)

    if kind == "row":
        rows = [_large_row(i) for i in range(1, rows_count + 1)]
        if version != "base":
            col = 1 if version == "local" else 3
            fmt = "本地改名称%d" if version == "local" else "线上改备注%d"
            for n, pos in enumerate(_spread_indices(rows_count, conflicts)):
                rows[pos][col] = fmt % (n + 1)
        return {"headers": LARGE_HEADERS, "rows": rows}

    if kind == "col":
        rows = [_large_row(i) for i in range(1, rows_count + 1)]
        if version != "base":
            for n, pos in enumerate(_spread_indices(rows_count, conflicts)):
                if (n % 2 == 0) != (version == "local"):
                    continue
                col = LARGE_COL_CONFLICT_COLUMNS[(n // 2) % len(LARGE_COL_CONFLICT_COLUMNS)]
                rows[pos][col] = ("本地改%d" if version == "local" else "线上改%d") % (n + 1)
        return {"headers": LARGE_HEADERS, "rows": rows}

    if kind == "addrow-diff":
        base = [_large_row(i) for i in range(1, rows_count + 1)]
        if version == "base":
            return {"headers": LARGE_HEADERS, "rows": base}
        positions = _spread_indices(rows_count, conflicts * 2)
        my_positions = positions[0::2] if version == "local" else positions[1::2]
        label = "本地新增" if version == "local" else "线上新增"
        tag = "L" if version == "local" else "R"
        insert_after = {pos: n for n, pos in enumerate(my_positions)}
        rows = []
        for idx, row in enumerate(base):
            rows.append(row)
            n = insert_after.get(idx)
            if n is not None:
                rows.append([
                    "x-%s-%d" % (tag, n + 1),
                    "%s%d" % (label, n + 1),
                    str(900000 + n),
                    "新增",
                    "Food",
                    str((n * 11) % 1000),
                    "新增描述%d" % (n + 1),
                    "新增标签",
                ])
        return {"headers": LARGE_HEADERS, "rows": rows}

    if kind == "addrow-same":
        base = [_large_row(i) for i in range(1, rows_count + 1)]
        if version == "base":
            return {"headers": LARGE_HEADERS, "rows": base}
        insert_after = {pos: n for n, pos in enumerate(_spread_indices(rows_count, conflicts * 2))}
        rows = []
        for idx, row in enumerate(base):
            rows.append(row)
            n = insert_after.get(idx)
            if n is not None:
                if n >= conflicts:
                    value = "一致新增%d" % (n + 1)
                else:
                    value = ("本地新增%d" if version == "local" else "线上新增%d") % (n + 1)
                rows.append([
                    "x-add-%d" % (n + 1),
                    value,
                    str(800000 + n),
                    "新增",
                    "Food",
                    str((n * 13) % 1000),
                    "新增描述%d" % (n + 1),
                    "新增标签",
                ])
        return {"headers": LARGE_HEADERS, "rows": rows}

    if kind == "addcol-diff":
        base_rows = [_large_row(i)[:6] for i in range(1, rows_count + 1)]
        if version == "base":
            return {"headers": LARGE_ADDCOL_HEADERS, "rows": base_rows}
        if version == "local":
            headers = LARGE_ADDCOL_HEADERS + ["本地扩展"]
            rows = [row + ["本地L%d" % i] for i, row in enumerate(base_rows, 1)]
        else:
            headers = ["Key", "名称", "线上扩展", "数值", "备注", "类型", "权重"]
            rows = [row[:2] + ["线上R%d" % i] + row[2:] for i, row in enumerate(base_rows, 1)]
        return {"headers": headers, "rows": rows}

    if kind == "addcol-same":
        base_rows = [_large_row(i)[:6] for i in range(1, rows_count + 1)]
        if version == "base":
            return {"headers": LARGE_ADDCOL_HEADERS, "rows": base_rows}
        headers = LARGE_ADDCOL_HEADERS + ["活动加成", "共同备注"]
        conflict_positions = set(_spread_indices(rows_count, conflicts))
        rows = []
        for i, row in enumerate(base_rows, 1):
            if (i - 1) in conflict_positions:
                bonus = ("本地A%d" if version == "local" else "线上A%d") % i
            else:
                bonus = "加成%d" % (i % 5)
            rows.append(row + [bonus, "一致%d" % (i % 100)])
        return {"headers": headers, "rows": rows}

    if kind == "delrow":
        base = [_large_row(i) for i in range(1, rows_count + 1)]
        if version == "base":
            return {"headers": LARGE_HEADERS, "rows": base}
        pos_map = {pos: n for n, pos in enumerate(_spread_indices(rows_count, conflicts))}
        rows = []
        for idx, row in enumerate(base):
            n = pos_map.get(idx)
            if n is None:
                rows.append(row)
            elif n % 2 == 0:
                if version == "remote":
                    modified = row[:]
                    modified[2] = "9%s" % row[2]
                    modified[3] = "线上改%d" % (n + 1)
                    rows.append(modified)
            else:
                if version == "local":
                    modified = row[:]
                    modified[1] = "本地改名%d" % (n + 1)
                    modified[2] = "8%s" % row[2]
                    rows.append(modified)
        return {"headers": LARGE_HEADERS, "rows": rows}

    if kind == "delcol":
        if version == "base":
            headers = LARGE_HEADERS + ["扩展A", "扩展B", "扩展C", "扩展D"]
            rows = []
            for i in range(1, rows_count + 1):
                rows.append(_large_row(i) + ["A%d" % i, "B%d" % i, "C%d" % i, "D%d" % i])
            return {"headers": headers, "rows": rows}
        conflict_positions = set(_spread_indices(rows_count, conflicts))
        if version == "local":
            headers = LARGE_HEADERS + ["扩展B", "扩展D"]
            rows = []
            for i in range(1, rows_count + 1):
                b_val = ("本地改B%d" % i) if (i - 1) in conflict_positions else ("B%d" % i)
                rows.append(_large_row(i) + [b_val, "D%d" % i])
        else:
            headers = LARGE_HEADERS + ["扩展A", "扩展C"]
            rows = []
            for i in range(1, rows_count + 1):
                a_val = ("线上改A%d" % i) if (i - 1) in conflict_positions else ("A%d" % i)
                rows.append(_large_row(i) + [a_val, "C%d" % i])
        return {"headers": headers, "rows": rows}

    fatal("未知大文件类型: %s" % kind)


class ScriptError(RuntimeError):
    pass


def fatal(message):
    raise ScriptError(message)


def run_git(*args, check=False):
    proc = subprocess.run(
        ["git", "-c", "core.quotepath=false", *args],
        cwd=str(REPO_ROOT),
        capture_output=True,
    )
    out = proc.stdout.decode("utf-8", errors="replace")
    err = proc.stderr.decode("utf-8", errors="replace")
    if check and proc.returncode != 0:
        detail = (err.strip() or out.strip() or f"exit={proc.returncode}")
        fatal("git %s 失败:\n%s" % (" ".join(args), detail))
    return proc.returncode, out, err


def run_git_bytes(*args):
    proc = subprocess.run(
        ["git", "-c", "core.quotepath=false", *args],
        cwd=str(REPO_ROOT),
        capture_output=True,
    )
    return proc.returncode, proc.stdout, proc.stderr


def require_repo():
    if not GIT_DIR.exists():
        fatal("当前目录不是 Git 仓库: %s" % REPO_ROOT)
    code, top, err = run_git("rev-parse", "--show-toplevel")
    if code != 0:
        fatal("无法定位 Git 仓库根目录:\n%s" % err.strip())
    top_path = Path(top.strip()).resolve()
    if os.path.normcase(str(top_path)) != os.path.normcase(str(REPO_ROOT.resolve())):
        fatal("脚本必须放在 Git 仓库根目录（检测到仓库根=%s）" % top_path)


def current_branch():
    code, out, _ = run_git("symbolic-ref", "--short", "-q", "HEAD")
    if code == 0 and out.strip():
        return out.strip()
    return None


def branch_exists(name):
    code, _, _ = run_git("show-ref", "--verify", "--quiet", "refs/heads/%s" % name)
    return code == 0


def default_base_branch():
    if branch_exists("main"):
        return "main"
    branch = current_branch()
    if branch and branch not in OUR_BRANCHES:
        return branch
    fatal("无法确定基准分支（没有 main 分支且当前不在普通分支上）")


def determine_base_branch(state):
    if state and state.get("base_branch") and branch_exists(state["base_branch"]):
        return state["base_branch"]
    return default_base_branch()


def in_progress_kind():
    if (GIT_DIR / "MERGE_HEAD").exists():
        return "merge"
    for name in ("rebase-merge", "rebase-apply"):
        if (GIT_DIR / name).exists():
            return "rebase"
    if (GIT_DIR / "CHERRY_PICK_HEAD").exists():
        return "cherry-pick"
    if (GIT_DIR / "REVERT_HEAD").exists():
        return "revert"
    return None


def merge_is_ours():
    if not (GIT_DIR / "MERGE_HEAD").exists():
        return False
    if current_branch() in OUR_BRANCHES:
        return True
    if branch_exists(BRANCH_REMOTE):
        code1, mh, _ = run_git("rev-parse", "MERGE_HEAD")
        code2, remote, _ = run_git("rev-parse", "refs/heads/%s" % BRANCH_REMOTE)
        if code1 == 0 and code2 == 0 and mh.strip() == remote.strip():
            return True
    return False


def load_state():
    if not STATE_FILE.exists():
        return None
    try:
        return json.loads(STATE_FILE.read_text(encoding="utf-8"))
    except Exception:
        return None


def save_state(state):
    STATE_FILE.write_text(
        json.dumps(state, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )


def git_status_entries():
    code, out, _ = run_git("status", "--porcelain=v1", "-z")
    if code != 0:
        return []
    tokens = out.split("\0")
    entries = []
    i = 0
    while i < len(tokens):
        token = tokens[i]
        if not token:
            i += 1
            continue
        status = token[:2]
        path = token[3:]
        orig = None
        i += 1
        if (status[0] in ("R", "C") or status[1] in ("R", "C")) and i < len(tokens) and tokens[i]:
            orig = tokens[i]
            i += 1
        entries.append({"status": status, "path": path, "orig": orig})
    return entries


def generated_paths(state):
    paths = set()
    if state:
        for item in state.get("files") or []:
            paths.add(str(item).replace("\\", "/"))
        out_dir = state.get("out_dir")
        if out_dir:
            paths.add(str(out_dir).rstrip("/") + "/" + ATTR_FILE)
    return paths


def unrelated_dirty(entries, state):
    ours = generated_paths(state)
    fallback_ours = not ours and (
        current_branch() in OUR_BRANCHES or (GIT_DIR / "MERGE_HEAD").exists()
    )
    result = []
    for entry in entries:
        if entry["status"] in ("??", "!!"):
            continue
        path = entry["path"].replace("\\", "/")
        if path in ours:
            continue
        if fallback_ours and (
            path.startswith(DEFAULT_DIR + "/") or path == DEFAULT_DIR + "/" + ATTR_FILE
        ):
            continue
        result.append(entry)
    return result


def unmerged_stages():
    code, out, _ = run_git("ls-files", "-u", "-z")
    result = {}
    if code != 0:
        return result
    for record in out.split("\0"):
        if not record.strip():
            continue
        meta, sep, path = record.partition("\t")
        if not sep:
            continue
        parts = meta.split()
        if len(parts) < 3:
            continue
        try:
            stage = int(parts[2])
        except ValueError:
            continue
        result.setdefault(path, set()).add(stage)
    return result


def new_backup_dir():
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate = BACKUP_ROOT / stamp
    suffix = 1
    while candidate.exists():
        candidate = BACKUP_ROOT / ("%s_%d" % (stamp, suffix))
        suffix += 1
    candidate.mkdir(parents=True, exist_ok=False)
    return candidate


def backup_single_file(rel_path, reason):
    src = REPO_ROOT / rel_path
    if not src.exists() or not src.is_file():
        return None
    dest = new_backup_dir()
    (dest / "status.txt").write_text(
        "# %s\n%s\n" % (reason, rel_path), encoding="utf-8"
    )
    target = dest / "files" / rel_path
    target.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(str(src), str(target))
    return dest


def backup_entries(entries, reason):
    dest = new_backup_dir()
    (dest / "files").mkdir(parents=True, exist_ok=True)
    code, status_text, _ = run_git("status", "-sb")
    (dest / "status.txt").write_text(
        "# %s\n%s" % (reason, status_text), encoding="utf-8"
    )
    code, unmerged_text, _ = run_git("ls-files", "-u")
    (dest / "unmerged.txt").write_text(unmerged_text, encoding="utf-8")
    for filename, args in (
        ("diff_worktree.patch", ("diff", "--binary")),
        ("diff_cached.patch", ("diff", "--cached", "--binary")),
        ("diff_head.patch", ("diff", "HEAD", "--binary")),
    ):
        code, data, _ = run_git_bytes(*args)
        (dest / filename).write_bytes(data)

    for entry in entries:
        if entry["status"] in ("??", "!!"):
            continue
        for rel in (entry["path"], entry.get("orig")):
            if not rel:
                continue
            src = (REPO_ROOT / rel)
            try:
                src_resolved = src.resolve()
                src_resolved.relative_to(REPO_ROOT.resolve())
            except Exception:
                continue
            if src_resolved.is_file():
                target = dest / "files" / rel
                target.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(str(src_resolved), str(target))

    code, out, _ = run_git("ls-files", "-u", "-z")
    for record in out.split("\0"):
        if not record.strip():
            continue
        meta, sep, rel = record.partition("\t")
        if not sep:
            continue
        parts = meta.split()
        if len(parts) != 3:
            continue
        sha, stage = parts[1], parts[2]
        code_blob, blob, _ = run_git_bytes("cat-file", "blob", sha)
        if code_blob == 0:
            target = dest / "stages" / ("stage%s" % stage) / rel
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(blob)

    return dest


def dirty_message(others):
    lines = ["  %s %s" % (e["status"], e["path"]) for e in others[:20]]
    if len(others) > 20:
        lines.append("  ... 共 %d 项" % len(others))
    return (
        "检测到非本脚本产生的未提交改动，为避免丢失已停止：\n"
        + "\n".join(lines)
        + "\n请先提交/暂存这些改动，或添加 --force 让脚本自动备份后清理。"
    )


def clear_merge_state_files():
    for name in ("MERGE_HEAD", "MERGE_MSG", "MERGE_MODE", "AUTO_MERGE"):
        path = GIT_DIR / name
        if path.exists():
            try:
                path.unlink()
            except OSError:
                pass


def snapshot_self_edits(entries):
    snapshot = {}
    for entry in entries:
        if entry["status"] in ("??", "!!"):
            continue
        rel = entry["path"].replace("\\", "/")
        if rel not in SELF_FILES:
            continue
        src = REPO_ROOT / rel
        if src.is_file():
            snapshot[rel] = src.read_bytes()
    return snapshot


def restore_self_edits(snapshot):
    for rel, data in snapshot.items():
        try:
            (REPO_ROOT / rel).write_bytes(data)
        except OSError:
            pass


def prepare_clean(force, state):
    base_branch = determine_base_branch(state)
    changed = False

    kind = in_progress_kind()
    if kind in ("rebase", "cherry-pick", "revert"):
        fatal(
            "检测到仓库正处于 %s 状态（不是本脚本产生的），无法安全清理。请先手动完成或中止。"
            % kind
        )

    entries = git_status_entries()
    # 脚本自身未提交的改动不算脏改动，清理/切分支后要恢复，避免被 checkout -f 丢掉
    self_edits = snapshot_self_edits(entries)
    others = [
        e for e in unrelated_dirty(entries, state)
        if e["path"].replace("\\", "/") not in SELF_FILES
    ]

    if kind == "merge":
        ours = merge_is_ours()
        if not ours and not force:
            fatal(
                "检测到仓库中存在不是本脚本启动的合并冲突。\n"
                "为避免破坏你的工作，未做任何修改；如确认可清理，请加 --force（会先自动备份）。"
            )
        if others and not force:
            fatal(dirty_message(others))
        if (others or not ours) and force:
            dest = backup_entries(entries, "清理合并冲突前自动备份")
            print("[备份] 未提交改动已备份到: %s" % dest)
        code, out, err = run_git("merge", "--abort")
        if code != 0:
            code2, out2, err2 = run_git("reset", "--hard", "HEAD")
            if code2 != 0:
                fatal("中止合并失败:\n%s%s" % (err.strip(), err2.strip()))
            clear_merge_state_files()
        print("[清理] 已中止上一次的合并冲突")
        changed = True
    elif others:
        if not force:
            fatal(dirty_message(others))
        dest = backup_entries(entries, "清理未提交改动前自动备份")
        print("[备份] 未提交改动已备份到: %s" % dest)
        code, out, err = run_git("reset", "--hard", "HEAD")
        if code != 0:
            fatal("清理未提交改动失败:\n%s" % (err.strip() or out.strip()))
        changed = True

    branch = current_branch()
    if branch != base_branch:
        if branch in OUR_BRANCHES or branch is None or force:
            code, out, err = run_git("checkout", "-f", base_branch)
            if code != 0:
                fatal("切换回分支 %s 失败:\n%s" % (base_branch, err.strip() or out.strip()))
            changed = True
        else:
            fatal(
                "当前在分支 %s，不是基准分支 %s。请先切回 %s 后再运行。"
                % (branch, base_branch, base_branch)
            )

    for name in (BRANCH_LOCAL, BRANCH_REMOTE, BRANCH_BASE):
        if branch_exists(name):
            code, _, _ = run_git("branch", "-D", name)
            if code == 0:
                changed = True

    if STATE_FILE.exists():
        try:
            STATE_FILE.unlink()
            changed = True
        except OSError:
            pass

    if state and state.get("out_dir"):
        out_dir = REPO_ROOT / str(state["out_dir"])
        try:
            if out_dir.is_dir() and not any(out_dir.iterdir()):
                out_dir.rmdir()
        except OSError:
            pass

    restore_self_edits(self_edits)
    return base_branch, changed


def normalize_dir(raw):
    text = (raw or DEFAULT_DIR).strip().replace("\\", "/").rstrip("/")
    if not text:
        fatal("--dir 不能为空")
    if text.startswith("/") or re.match(r"^[A-Za-z]:", text):
        fatal("--dir 必须是仓库内的相对目录，例如 ConflictTest")
    parts = [p for p in text.split("/") if p not in ("", ".")]
    if not parts or any(p == ".." for p in parts) or parts[0] == ".git":
        fatal("--dir 路径无效（不能是仓库根目录、.git 或包含 ..）")
    target = REPO_ROOT / "/".join(parts)
    if target.exists() and not target.is_dir():
        fatal("--dir 指向的是已有文件而不是目录: %s" % target)
    return "/".join(parts)


def resolve_scenarios(tokens):
    alias_map = {}
    for key in SCENARIO_ORDER:
        alias_map[key.lower()] = key
        for alias in SCENARIOS[key]["aliases"]:
            alias_map[alias.lower()] = key

    group_map = {
        "addrow": ["addrow-diff", "addrow-same"],
        "addrows": ["addrow-diff", "addrow-same"],
        "新增行": ["addrow-diff", "addrow-same"],
        "addcol": ["addcol-diff", "addcol-same"],
        "addcols": ["addcol-diff", "addcol-same"],
        "新增列": ["addcol-diff", "addcol-same"],
        "add": ["addrow-diff", "addrow-same", "addcol-diff", "addcol-same"],
        "新增": ["addrow-diff", "addrow-same", "addcol-diff", "addcol-same"],
    }

    selected = []
    for raw in tokens:
        for token in re.split(r"[,+]", raw):
            token = token.strip()
            if not token:
                continue
            low = token.lower()
            if low in ("all", "全部", "*"):
                keys = list(SCENARIO_ORDER)
            elif low in group_map:
                keys = group_map[low]
            elif low in alias_map:
                keys = [alias_map[low]]
            else:
                fatal(
                    "未知场景: %s\n可用场景: %s（或 all）"
                    % (token, ", ".join(SCENARIO_ORDER))
                )
            for key in keys:
                if key not in selected:
                    selected.append(key)
    if not selected:
        fatal("请至少指定一个场景")
    return selected


def display_width(value):
    text = "" if value is None else str(value)
    return sum(2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1 for ch in text)


def _width_sample_rows(total_rows):
    if total_rows <= 2000:
        return range(1, total_rows + 1)
    sample = list(range(1, 31))
    sample.append(total_rows // 2)
    sample.append(total_rows)
    return sample


def style_sheet(ws, styled_rows=None):
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="4472C4")
    header_font = Font(bold=True, color="FFFFFF")
    bold_font = Font(bold=True)
    total_rows = ws.max_row
    max_col = ws.max_column
    if styled_rows is None or styled_rows > total_rows:
        styled_rows = total_rows
    styled_rows = max(1, styled_rows)
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for row in ws.iter_rows(min_row=1, max_row=styled_rows, max_col=max_col):
        for cell in row:
            cell.border = border
    for row_index in range(2, styled_rows + 1):
        ws.cell(row=row_index, column=1).font = bold_font
    ws.freeze_panes = "A2"
    sample_rows = _width_sample_rows(total_rows)
    for col_index in range(1, max_col + 1):
        width = max(
            display_width(ws.cell(row=r, column=col_index).value)
            for r in sample_rows
        )
        ws.column_dimensions[get_column_letter(col_index)].width = min(44, max(10, width + 2))


def scenario_file_specs(scenario_key):
    scenario = SCENARIOS[scenario_key]
    if "files" in scenario:
        return list(scenario["files"].items())
    return [(scenario["file"], scenario["versions"])]


def scenario_rel_files(out_dir_rel, scenario_keys):
    result = []
    for key in scenario_keys:
        for filename, _ in scenario_file_specs(key):
            result.append(out_dir_rel + "/" + filename)
    return result


def style_luban_sheet(ws, header_rows, styled_rows=None):
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    fills = ["4472C4", "D9E2F3", "F2F2F2", "E2EFDA"]
    total_rows = ws.max_row
    max_col = ws.max_column
    if styled_rows is None or styled_rows > total_rows:
        styled_rows = total_rows
    styled_rows = max(1, styled_rows)
    last_header = min(header_rows, styled_rows)
    for r in range(1, last_header + 1):
        fill = PatternFill("solid", fgColor=fills[(r - 1) % len(fills)])
        for cell in ws[r]:
            cell.fill = fill
            cell.border = border
            cell.alignment = Alignment(vertical="center")
            if r == 1:
                cell.font = Font(bold=True, color="FFFFFF")
            elif r == header_rows:
                cell.font = Font(bold=True)
            else:
                cell.font = Font(color="404040")
    if styled_rows > header_rows:
        for row in ws.iter_rows(min_row=header_rows + 1, max_row=styled_rows, max_col=max_col):
            for cell in row:
                cell.border = border
        bold_font = Font(bold=True)
        for row_index in range(header_rows + 1, styled_rows + 1):
            ws.cell(row=row_index, column=1).font = bold_font
    ws.freeze_panes = "A%d" % (header_rows + 1)
    sample_rows = _width_sample_rows(total_rows)
    for col_index in range(1, max_col + 1):
        width = max(
            display_width(ws.cell(row=r, column=col_index).value)
            for r in sample_rows
        )
        ws.column_dimensions[get_column_letter(col_index)].width = min(44, max(10, width + 2))


def filler_rows(count, width):
    rows = []
    for i in range(1, count + 1):
        row = ["x%d" % i, "填充%d" % i, str(i)] + ["填充"] * max(0, width - 3)
        rows.append(row[:width])
    return rows


def write_workbook(path, scenario_key, filename, version_spec, extra_rows,
                   styled_rows=None, info_extra=None):
    scenario = SCENARIOS[scenario_key]
    wb = Workbook()
    wb.remove(wb.active)

    if "sheets" in version_spec:
        for sheet in version_spec["sheets"]:
            ws = wb.create_sheet(sheet["name"])
            for row in sheet["rows"]:
                ws.append(list(row))
            if extra_rows > 0:
                width = len(sheet["rows"][0]) if sheet["rows"] else 1
                for filler in filler_rows(extra_rows, width):
                    ws.append(filler)
            limit = len(sheet["rows"])
            if styled_rows is not None:
                limit = min(limit, styled_rows)
            style_luban_sheet(ws, int(sheet.get("header_rows", 4)), limit)
    else:
        headers = version_spec["headers"]
        ws = wb.create_sheet("Data")
        ws.append(headers)
        for row in version_spec["rows"]:
            ws.append(row)
        if extra_rows > 0:
            for filler in filler_rows(extra_rows, len(headers)):
                ws.append(filler)
        limit = 1 + len(version_spec["rows"])
        if styled_rows is not None:
            limit = min(limit, styled_rows)
        style_sheet(ws, limit)

    info = wb.create_sheet("#说明")
    info.append(["项目", "内容"])
    info.append(["场景", "%s（%s）" % (scenario["title"], scenario_key)])
    info.append(["文件", filename])
    info.append(["预期冲突", scenario["summary"]])
    for detail in scenario["details"]:
        info.append(["明细", detail])
    info.append(
        [
            "分支",
            "本地(ours)=%s，基准(base)=%s，线上(theirs)=%s"
            % (BRANCH_LOCAL, BRANCH_BASE, BRANCH_REMOTE),
        ]
    )
    if extra_rows > 0:
        info.append(["额外填充行", str(extra_rows)])
    if info_extra:
        for label, value in info_extra:
            info.append([label, value])
    info.append(["提示", "以 # 开头的 Sheet 会被合并/对比工具自动跳过，仅作说明。"])
    style_sheet(info)

    wb.properties.title = "ConflictFixture-%s" % scenario_key
    wb.properties.creator = "gen_conflict"
    try:
        wb.properties.created = datetime(2026, 1, 1, 0, 0, 0)
        wb.properties.modified = datetime(2026, 1, 1, 0, 0, 0)
    except Exception:
        pass

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(path))


def scenario_extra_rows(scenario_key, extra_rows):
    if extra_rows is not None:
        return extra_rows
    return DEFAULT_LARGE_ROWS if scenario_key == "large" else 0


def scenario_conflict_rows(scenario_key, conflict_rows):
    if scenario_key != "large":
        return 0
    return DEFAULT_LARGE_CONFLICTS if conflict_rows is None else conflict_rows


def write_version_files(out_dir_rel, scenario_keys, version, extra_rows, conflict_rows):
    for key in scenario_keys:
        if key == "large":
            rows_count = scenario_extra_rows(key, extra_rows)
            conflicts = scenario_conflict_rows(key, conflict_rows)
            for filename in LARGE_FILES:
                print("  [生成] %s (%s，%d 行，%d 冲突)" % (filename, version, rows_count, conflicts))
                spec = build_large_version(filename, version, rows_count, conflicts)
                target = REPO_ROOT / out_dir_rel / filename
                write_workbook(
                    target, key, filename, spec, 0,
                    styled_rows=1,
                    info_extra=[["数据行数", str(rows_count)], ["冲突行数", str(conflicts)]],
                )
            continue
        rows = scenario_extra_rows(key, extra_rows)
        for filename, versions in scenario_file_specs(key):
            spec = versions[version]
            target = REPO_ROOT / out_dir_rel / filename
            if "text" in spec:
                target.parent.mkdir(parents=True, exist_ok=True)
                with open(str(target), "w", encoding="utf-8", newline="\n") as text_file:
                    text_file.write(spec["text"])
            else:
                write_workbook(target, key, filename, spec, rows)


def check_base_dir_empty(base_branch, out_dir_rel):
    code, out, _ = run_git("ls-tree", "-r", "--name-only", base_branch, "--", out_dir_rel)
    tracked = [line.strip() for line in out.splitlines() if line.strip()]
    if code == 0 and tracked:
        fatal(
            "输出目录 %s 在分支 %s 中已有受版本控制的文件，请换一个专用目录，例如 --dir ConflictTest\n%s"
            % (out_dir_rel, base_branch, "\n".join("  - " + p for p in tracked[:10]))
        )


def clean_existing_targets(out_dir_rel, scenario_keys):
    targets = [out_dir_rel + "/" + ATTR_FILE]
    targets += scenario_rel_files(out_dir_rel, scenario_keys)
    for rel in targets:
        path = REPO_ROOT / rel
        if path.is_dir():
            fatal("目标路径是目录，无法写入文件: %s" % path)
        if path.exists():
            dest = backup_single_file(rel, "生成前发现同名文件，自动备份")
            if dest:
                print("[备份] 同名文件已备份到: %s" % dest)
            try:
                path.unlink()
            except OSError as exc:
                fatal("无法移除同名文件 %s: %s" % (path, exc))


def do_generate(args, scenario_keys):
    out_dir_rel = normalize_dir(args.out_dir)
    extra_rows = args.extra_rows
    conflict_rows = args.conflict_rows
    if extra_rows is not None:
        if extra_rows < 0:
            fatal("--extra-rows 不能为负数")
        if extra_rows > MAX_EXTRA_ROWS:
            fatal("--extra-rows 过大（最多 %d）" % MAX_EXTRA_ROWS)
    if conflict_rows is not None and conflict_rows < 0:
        fatal("--conflict-rows 不能为负数")
    if "large" in scenario_keys:
        large_rows = scenario_extra_rows("large", extra_rows)
        large_conflicts = scenario_conflict_rows("large", conflict_rows)
        if large_rows < 1:
            fatal("large 场景数据行数至少为 1")
        if large_conflicts < 1:
            fatal("--conflict-rows 至少为 1")
        if large_conflicts * 2 > large_rows:
            fatal(
                "--conflict-rows 过大：冲突行数不能超过数据行数的一半（当前数据行数 %d）"
                % large_rows
            )

    state = load_state()
    base_branch = determine_base_branch(state)
    check_base_dir_empty(base_branch, out_dir_rel)

    base_branch, _ = prepare_clean(args.force, state)

    clean_existing_targets(out_dir_rel, scenario_keys)
    out_dir = REPO_ROOT / out_dir_rel
    out_dir.mkdir(parents=True, exist_ok=True)

    files = scenario_rel_files(out_dir_rel, scenario_keys)
    attr_rel = out_dir_rel + "/" + ATTR_FILE
    label = " + ".join(SCENARIOS[k]["title"] for k in scenario_keys)

    # 基准提交
    run_git("checkout", "-B", BRANCH_BASE, base_branch, check=True)
    with open(str(REPO_ROOT / attr_rel), "w", encoding="utf-8", newline="\n") as attr_file:
        attr_file.write(ATTR_CONTENT)
    write_version_files(out_dir_rel, scenario_keys, "base", extra_rows, conflict_rows)
    run_git("add", "--", attr_rel, *files, check=True)
    run_git("commit", "-m", "test: conflict-gen %s 基准(base)" % label, check=True)

    # 本地分支提交
    run_git("checkout", "-B", BRANCH_LOCAL, BRANCH_BASE, check=True)
    write_version_files(out_dir_rel, scenario_keys, "local", extra_rows, conflict_rows)
    run_git("add", "--", *files, check=True)
    run_git("commit", "-m", "test: conflict-gen %s 本地(local)" % label, check=True)

    # 线上分支提交
    run_git("checkout", "-B", BRANCH_REMOTE, BRANCH_BASE, check=True)
    write_version_files(out_dir_rel, scenario_keys, "remote", extra_rows, conflict_rows)
    run_git("add", "--", *files, check=True)
    run_git("commit", "-m", "test: conflict-gen %s 线上(remote)" % label, check=True)

    # 在本地分支合并线上分支，保留冲突
    run_git("checkout", BRANCH_LOCAL, check=True)
    code, out, err = run_git(
        "merge",
        "--no-ff",
        "--no-edit",
        "-m",
        "test: conflict-gen 合并 %s（待解决）" % label,
        BRANCH_REMOTE,
    )
    if code == 0:
        fatal(
            "合并没有产生冲突（可能被 git merge driver 自动处理了）。\n"
            "当前保留在分支 %s，请检查 git 配置。" % current_branch()
        )

    stages = unmerged_stages()
    missing = []
    for rel in files:
        if stages.get(rel, set()) != {1, 2, 3}:
            missing.append("%s (stages=%s)" % (rel, sorted(stages.get(rel, set()))))
    if missing:
        fatal(
            "未生成预期的未合并状态:\n  %s\n%s%s"
            % ("\n  ".join(missing), err.strip(), out.strip() and ("\n" + out.strip()))
        )

    code, out, _ = run_git("status", "--porcelain=v1", "-z")
    entries = git_status_entries()
    unmerged = [e["path"] for e in entries if e["status"][0] in "UAD" or e["status"][1] in "UAD"]
    if any(rel not in unmerged for rel in files):
        fatal("git 状态中缺少未合并文件，生成失败。")

    state = {
        "version": 1,
        "base_branch": base_branch,
        "branches": {
            "base": BRANCH_BASE,
            "local": BRANCH_LOCAL,
            "remote": BRANCH_REMOTE,
        },
        "scenarios": scenario_keys,
        "files": files,
        "out_dir": out_dir_rel,
        "extra_rows": {key: scenario_extra_rows(key, extra_rows) for key in scenario_keys},
        "conflict_rows": {key: scenario_conflict_rows(key, conflict_rows) for key in scenario_keys},
        "created_at": datetime.now().isoformat(timespec="seconds"),
    }
    save_state(state)
    print_generated_summary(state)


def print_generated_summary(state):
    print("=" * 66)
    print("已生成冲突场景: %s" % "、".join(SCENARIOS[k]["title"] for k in state["scenarios"]))
    print("输出目录: %s" % (REPO_ROOT / state["out_dir"]))
    print("仓库状态: 合并冲突待解决（未合并文件可在 AweGit / Fork 中直接打开处理）")
    print("  本地 local / ours  : %s" % BRANCH_LOCAL)
    print("  基准 base          : %s" % BRANCH_BASE)
    print("  线上 remote / theirs: %s" % BRANCH_REMOTE)
    extra_map = state.get("extra_rows")
    conflict_map = state.get("conflict_rows")
    for key in state["scenarios"]:
        scenario = SCENARIOS[key]
        print("")
        for filename, _ in scenario_file_specs(key):
            print("[%s] %s/%s" % (scenario["title"], state["out_dir"], filename))
        if isinstance(extra_map, dict):
            rows = extra_map.get(key, 0)
        else:
            rows = extra_map or 0
        if key == "large":
            conflicts = conflict_map.get(key, 0) if isinstance(conflict_map, dict) else 0
            print("  数据行数: %d，冲突行数: %d" % (rows, conflicts))
        elif rows:
            print("  额外填充行: %d" % rows)
        print("  %s" % scenario["summary"])
        for detail in scenario["details"]:
            print("  - %s" % detail)
    print("")
    print("当前未合并文件:")
    for rel in state["files"]:
        print("  UU %s" % rel)
    print("")
    print("后续操作:")
    print("  - 重复测试：直接再次运行 gen_conflict.bat <场景>（会自动清理上一次冲突）")
    print("  - 恢复干净：gen_conflict.bat --clean")
    print("  - 查看状态：gen_conflict.bat --status")


def show_status():
    print("仓库: %s" % REPO_ROOT)
    branch = current_branch()
    print("当前分支: %s" % (branch or "(detached HEAD)"))
    state = load_state()
    if state:
        print("上次生成: %s" % state.get("created_at", "?"))
        print("场景: %s" % "、".join(SCENARIOS.get(k, {}).get("title", k) for k in state.get("scenarios", [])))
        for rel in state.get("files", []):
            print("  - %s" % rel)
    kind = in_progress_kind()
    stages = unmerged_stages()
    if kind == "merge":
        print("合并状态: 冲突待解决（MERGE_HEAD 存在）")
        if (GIT_DIR / "MERGE_MSG").exists():
            try:
                first = (GIT_DIR / "MERGE_MSG").read_text(encoding="utf-8", errors="replace").strip().splitlines()
                if first:
                    print("合并信息: %s" % first[0])
            except Exception:
                pass
        if stages:
            print("未合并文件:")
            for rel in sorted(stages):
                print("  %s  (stages: %s)" % (rel, ", ".join(str(s) for s in sorted(stages[rel]))))
        else:
            print("未合并文件: 无")
    else:
        print("合并状态: 无")
    code, out, _ = run_git("status", "--short")
    lines = [line for line in out.splitlines() if line.strip()]
    if lines:
        print("")
        print("git status --short:")
        for line in lines:
            print("  " + line)
    elif kind != "merge":
        print("工作区: 干净")


def print_help():
    lines = [
        "用法: gen_conflict.bat [场景...] [选项]",
        "",
        "场景（可组合多个，例如 row col；all 表示全部）:",
        "  row      纯行冲突：同行不同列修改",
        "  col      列冲突：同列不同行修改",
        "  delrow   删除行：本地删/线上改、线上删/本地改、单侧删行",
        "  delcol   删除列：本地删列/线上改列、线上删列/本地改列、单侧删列",
        "  addrow-diff  新增行-不同行：两侧新增不同的行（key 与位置都不同），无新增冲突",
        "  addrow-same  新增行-同一行：两侧同位置新增同一 key（异值冲突，同值同增）",
        "  addcol-diff  新增列-不同列：两侧新增不同的列（列名与位置都不同），无新增列冲突",
        "  addcol-same  新增列-同一列：两侧同位置新增同名列（异值冲突，同值同增）",
        "  addrow / addcol / add  快捷组合（addrow=前两个，addcol=后两个，add=四个）",
        "  luban    Luban 格式配置表（两张 xlsx，4 行表头）：覆盖行/列/删除行/删除列冲突",
        "  lang-addrow-diff  语言表-新增行-不同行：Luban 语言表，两侧新增不同 key/位置的行，无新增冲突",
        "  lang-addrow-same  语言表-新增行-同一行：Luban 语言表，同位置同 key 新增（异值冲突，同值同增）",
        "  cs       .cs 文件冲突：标准文本冲突标记（<<<<<<< ======= >>>>>>>）",
        "  large    Excel 大文件：8 张大表（行/列/新增行/新增列/删除行/删除列），默认每张 %d 行、%d 行冲突，冲突从上到下均匀分布" % (DEFAULT_LARGE_ROWS, DEFAULT_LARGE_CONFLICTS),
        "  all      生成以上全部场景（含 Luban 配置表、语言表新增行、.cs 文件和 large 大文件）",
        "",
        "选项:",
        "  -d, --dir <目录>         生成目录（仓库内相对路径，默认 ConflictTest）",
        "  -n, --extra-rows <数量>  其他场景：额外附加 N 行填充数据（默认 0）；large 场景：每张表的数据行数（默认 %d，最多 %d）"
        % (DEFAULT_LARGE_ROWS, MAX_EXTRA_ROWS),
        "  -r, --conflict-rows <数量>  large 场景每张表的冲突行数（默认 %d，不能超过数据行数的一半）" % DEFAULT_LARGE_CONFLICTS,
        "  -f, --force              清理前自动备份非本脚本产生的改动",
        "  -c, --clean              中止冲突并恢复干净工作区",
        "  -s, --status             查看当前冲突状态",
        "  -l, --list               列出所有场景",
        "  -h, --help               显示本帮助",
        "",
        "示例:",
        "  gen_conflict.bat row",
        "  gen_conflict.bat col --extra-rows 100",
        "  gen_conflict.bat delrow delcol",
        "  gen_conflict.bat addrow-diff",
        "  gen_conflict.bat addrow-same",
        "  gen_conflict.bat addcol-diff addcol-same",
        "  gen_conflict.bat luban",
        "  gen_conflict.bat lang-addrow-diff",
        "  gen_conflict.bat lang-addrow-same",
        "  gen_conflict.bat cs",
        "  gen_conflict.bat large",
        "  gen_conflict.bat large -n 200000 -r 1000",
        "  gen_conflict.bat all",
        "  gen_conflict.bat --status",
        "  gen_conflict.bat --clean",
    ]
    print("\n".join(lines))


def list_scenarios():
    lines = ["可用场景:"]
    for key in SCENARIO_ORDER:
        scenario = SCENARIOS[key]
        lines.append("")
        file_names = "、".join(filename for filename, _ in scenario_file_specs(key))
        lines.append("  %-7s %s  ->  %s/%s" % (key, scenario["title"], DEFAULT_DIR, file_names))
        lines.append("          %s" % scenario["summary"])
        for detail in scenario["details"]:
            lines.append("          - %s" % detail)
    print("\n".join(lines))


def build_parser():
    parser = argparse.ArgumentParser(prog="gen_conflict.bat", add_help=False)
    parser.add_argument("scenarios", nargs="*")
    parser.add_argument("-d", "--dir", dest="out_dir", default=DEFAULT_DIR)
    parser.add_argument("-n", "--extra-rows", dest="extra_rows", type=int, default=None)
    parser.add_argument("-r", "--conflict-rows", dest="conflict_rows", type=int, default=None)
    parser.add_argument("-f", "--force", action="store_true")
    parser.add_argument("-c", "--clean", action="store_true")
    parser.add_argument("-s", "--status", action="store_true")
    parser.add_argument("-l", "--list", action="store_true")
    parser.add_argument("-h", "--help", action="store_true")
    return parser


def main(argv):
    args = build_parser().parse_args(argv)
    if args.help:
        print_help()
        return 0
    if args.list:
        list_scenarios()
        return 0
    require_repo()
    if args.status:
        show_status()
        return 0
    if args.clean and not args.scenarios:
        state = load_state()
        base_branch, changed = prepare_clean(args.force, state)
        if changed:
            print("已清理：当前在分支 %s，工作区已恢复干净。" % base_branch)
        else:
            print("仓库已经是干净状态，无需清理。")
        return 0
    if not args.scenarios:
        print_help()
        return 1
    scenario_keys = resolve_scenarios(args.scenarios)
    do_generate(args, scenario_keys)
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main(sys.argv[1:]))
    except ScriptError as exc:
        sys.stderr.write("[错误] %s\n" % exc)
        sys.exit(2)
    except KeyboardInterrupt:
        sys.stderr.write("\n已取消。\n")
        sys.exit(130)
