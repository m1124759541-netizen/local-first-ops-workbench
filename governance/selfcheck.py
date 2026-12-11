#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""AI-Ops Camp工作区 · 脚本登记层最小回归自检（全程只读）

用法：
    python3 governance/selfcheck.py              # 常规自检
    python3 governance/selfcheck.py --deep       # 追加 Swift 语法解析（较慢）
    python3 governance/selfcheck.py --selftest   # 自检的自检：验证检查项确实能报错

退出码：0 = 无 ERROR；1 = 有 ERROR（应阻断交付）。
设计边界：
  1. 只读。不执行任何业务脚本、不生成/覆盖任何产物、不写数据文件。
  2. Swift 只做静态解析（--deep 时 swiftc -frontend -parse），不渲染、不出图。
  3. Python 只做 ast.parse，不 import、不执行。
  4. 不裁决业务口径。冲突项登记在 registry 的 known_issues，不自行择一。
  5. 备份顶层白名单（备份区已于 2026-12-06 冷存移出工作区，有 `.git` 时自动豁免）：若存在 `_backup/` 则顶层只允许 5 类目录与 README（原规则见 `~/Desktop/_备份/原_backup_README.md`）。
"""
from __future__ import annotations

import argparse
import ast
import datetime
import json
import os
import re
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
REGISTRY = HERE / "registry.json"

BACKUP = ROOT / "_backup"
BACKUP_TOP_ALLOWED = (
    "01_核心表格历史备份", "02_SOP手册与纪要备份", "03_汇报PPT与案例备份",
    "04_脚本与配置快照", "05_成员交付物与模板备份",
)
# 允许但非必需：备份留痕日志目录（2026-11-24 由 日志/ 迁入，原规则见 ~/Desktop/_备份/原_backup_README.md 第一、四节）
BACKUP_TOP_OPTIONAL = ("日志",)
BACKUP_TOP_FILES = {"README.md", ".DS_Store"}

LEVELS = {"ERROR": 0, "WARN": 1, "INFO": 2}


class Report:
    def __init__(self) -> None:
        self.items: list[tuple[str, str, str]] = []

    def add(self, level: str, code: str, msg: str) -> None:
        self.items.append((level, code, msg))

    def count(self, level: str) -> int:
        return sum(1 for l, _, _ in self.items if l == level)

    def render(self) -> str:
        out = ["=" * 68, "脚本登记层 · 回归自检", f"工作区：{ROOT}", "=" * 68]
        order = {"ERROR": 0, "WARN": 1, "INFO": 2}
        for lvl, code, msg in sorted(self.items, key=lambda x: (order[x[0]], x[1])):
            out.append(f"[{lvl:5s}] {code:8s} {msg}")
        out.append("-" * 68)
        out.append(f"ERROR {self.count('ERROR')} | WARN {self.count('WARN')} | INFO {self.count('INFO')}")
        out.append("结论：" + ("阻断，需修复" if self.count("ERROR") else "通过，可交付"))
        return "\n".join(out)


def check_registry(rep: Report) -> dict | None:
    if not REGISTRY.exists():
        rep.add("ERROR", "REG-000", "registry.json 不存在")
        return None
    try:
        reg = json.loads(REGISTRY.read_text(encoding="utf-8"))
    except json.JSONDecodeError as e:
        rep.add("ERROR", "REG-001", f"registry.json 不是合法 JSON：{e}")
        return None
    for key in ("meta", "scripts", "shared_params", "data_sources", "readme_coverage"):
        if key not in reg:
            rep.add("ERROR", "REG-002", f"缺少顶层字段 {key}")
    ids = [s.get("id") for s in reg.get("scripts", [])]
    if len(ids) != len(set(ids)):
        rep.add("ERROR", "REG-003", "脚本 id 有重复")
    rep.add("INFO", "REG-100", f"登记脚本 {len(reg.get('scripts', []))} 个，已知问题 {len(reg.get('known_issues', []))} 项")
    return reg


def check_unregistered_scripts(reg: dict, rep: Report) -> None:
    """REG-004 未登记脚本自动发现（排除备份、归档、旧目录、复盘会与 _工具台 本身）。"""
    registered = {s.get("path", "") for s in reg.get("scripts", []) if s.get("path")}
    skip_dirs = {"_backup", "_工具台", ".ai-assistant", ".git", "_归档", "旧时代内容", "99 项目沉淀", "__pycache__", "复盘会", "sandbox", "exchange"}
    found_unreg = []
    for root, dirs, files in os.walk(ROOT):
        cur = Path(root)
        rel = cur.relative_to(ROOT)
        if rel.parts and any(p in skip_dirs for p in rel.parts):
            dirs[:] = []
            continue
        dirs[:] = [d for d in dirs if d not in skip_dirs]
        for fn in files:
            if fn.endswith((".py", ".swift")):
                rel_p = (rel / fn).as_posix()
                if rel_p not in registered:
                    found_unreg.append(rel_p)
    for rel_p in sorted(found_unreg):
        rep.add("WARN", "REG-004", f"未登记脚本：{rel_p}（请登记到 registry.json 或归档至 _backup/）")
    if not found_unreg:
        rep.add("INFO", "REG-104", f"无未登记脚本：工作区活跃 .py/.swift 与 registry.json ({len(registered)} 个) 完全对齐")


VALID_LANGS = {"python3", "swift", "bash"}
RETIRED_PATH_PREFIXES = (
    "samples/_断言",
    "02 课程",
    "03 成员档案",
    "04 数据",
    "05 数据",
    "_工具台",
    "_模板数据",
    "prod/知识库",
)


def check_scripts(reg: dict, rep: Report, deep: bool) -> None:
    for s in reg.get("scripts", []):
        sid, rel = s.get("id", "?"), s.get("path", "")

        # 登记元数据校验：lang 枚举（防 "py" 静默跳过 AST 语法检查）& 退役旧路径扫描
        lang = s.get("lang", "")
        if lang not in VALID_LANGS:
            rep.add("ERROR", f"{sid}-005", f"registry.json lang 非法：{lang!r}（仅允许 {sorted(VALID_LANGS)}）")
        meta_texts = [s.get("entry", ""), s.get("purpose", "")]
        meta_texts.extend(s.get("inputs", []) if isinstance(s.get("inputs"), list) else [])
        meta_texts.extend(s.get("outputs", []) if isinstance(s.get("outputs"), list) else [])
        for mt in meta_texts:
            if not isinstance(mt, str):
                continue
            for bad in RETIRED_PATH_PREFIXES:
                if bad in mt:
                    rep.add("WARN", f"{sid}-011", f"registry.json 含已退役路径前缀「{bad}」：{mt[:90]}")
                    break

        # README 覆盖：独立于脚本文件是否存在，避免 continue 把这一项吞掉
        rp = ROOT / s.get("readme", "")
        if not rp.exists():
            rep.add("ERROR", f"{sid}-020", f"缺少 README：{s.get('readme')}")
        elif Path(rel).name not in rp.read_text(errors="replace"):
            rep.add("WARN", f"{sid}-021", f"README 未点名脚本 {Path(rel).name}")

        p = ROOT / rel
        if not p.exists():
            rep.add("ERROR", f"{sid}-001", f"脚本不存在：{rel}")
            continue
        if p.stat().st_size == 0:
            rep.add("ERROR", f"{sid}-002", f"脚本为空：{rel}")
            continue
        text = p.read_text(errors="replace")

        # 语法：Python 用 AST；Swift 仅 --deep 时做前端解析
        if s.get("lang") == "python3":
            try:
                ast.parse(text, filename=rel)
            except SyntaxError as e:
                rep.add("ERROR", f"{sid}-003", f"Python 语法错误 line {e.lineno}: {e.msg}")
        elif s.get("lang") == "swift" and deep:
            try:
                r = subprocess.run(
                    ["swiftc", "-frontend", "-parse", str(p)],
                    capture_output=True, text=True, timeout=60,
                )
                if r.returncode != 0:
                    rep.add("ERROR", f"{sid}-004", f"Swift 解析失败：{r.stderr.strip()[:160]}")
            except (subprocess.TimeoutExpired, OSError) as e:
                rep.add("WARN", f"{sid}-004", f"Swift 解析未完成（{type(e).__name__}），跳过")

        # 参数漂移：登记的字面值必须仍出现在脚本里
        for key, literal in s.get("params", {}).items():
            if literal not in text:
                rep.add("WARN", f"{sid}-010", f"参数 {key} 与登记值不符：{literal}")


PKG_TO_IMPORT = {
    "pyyaml": "yaml",
    "python-pptx": "pptx",
    "pillow": "PIL",
}


def _safe_exists(path: str | Path) -> bool | None:
    """安全检测路径存在性；沙盒环境遇 PermissionError 返回 None 而非崩溃。"""
    try:
        return Path(path).exists()
    except PermissionError:
        return None


def _parse_requirements(req_path: Path) -> list[str]:
    mods: list[str] = []
    for raw in req_path.read_text(encoding="utf-8").splitlines():
        line = raw.split("#", 1)[0].strip()
        if not line:
            continue
        pkg = re.split(r"[<>=!~;\s\[]", line, maxsplit=1)[0].strip().lower()
        if not pkg:
            continue
        mods.append(PKG_TO_IMPORT.get(pkg, pkg.replace("-", "_")))
    return mods


def check_deps(reg: dict, rep: Report) -> None:
    req_path = ROOT / "requirements.txt"
    needed: set[str] = set()
    if req_path.exists():
        needed.update(_parse_requirements(req_path))
    else:
        rep.add("WARN", "DEP-000", "缺少 requirements.txt，回退按 registry.json 检查依赖")
        for s in reg.get("scripts", []):
            for d in s.get("deps", []):
                if d in ("openpyxl", "PIL", "yaml", "pptx", "zipfile", "xml", "json"):
                    needed.add(d)
    for m in sorted(needed):
        try:
            __import__(m)
        except ImportError:
            rep.add("ERROR", "DEP-001", f"依赖缺失：{m}（当前解释器 {sys.executable}；请先安装项目依赖：pip install -r requirements.txt）")
    tools = {"swift": "/usr/bin/swift", "swiftc": "/usr/bin/swiftc"}
    for name, path in tools.items():
        if _safe_exists(path) is False:
            rep.add("WARN", "DEP-002", f"工具缺失：{name}")
    chrome = reg.get("shared_params", {}).get("chrome", "")
    if chrome:
        c_ok = _safe_exists(chrome)
        if c_ok is False:
            rep.add("WARN", "DEP-003", "Google Chrome 未在登记路径，排期图与踩坑图渲染会失败")
        elif c_ok is None:
            rep.add("INFO", "DEP-103", "当前沙盒无权访问 /Applications，跳过 Google Chrome 路径检测")
    font = reg.get("shared_params", {}).get("font_pingfang", "")
    if font:
        f_ok = _safe_exists(font)
        if f_ok is False:
            rep.add("WARN", "DEP-004", "苹方字体未在登记路径，出图需重新定位")
        elif f_ok is None:
            rep.add("INFO", "DEP-104", "当前沙盒无权访问系统字体目录，跳过苹方字体路径检测")


SHEET_CONTRACTS = {
    "体验测评记录表": ["体验与跟单中枢", "课程包与体验参数表"],
    "成员实训台账": [
        "成员交付台账", "排期与用量流水", "复盘追踪", "月度看板",
        "参数字典", "实训导师管理台账", "实训导师结算表",
    ],
}


def _xlsx_sheet_names(xlsx_path: Path) -> list[str] | None:
    try:
        with zipfile.ZipFile(xlsx_path, "r") as z:
            root = ET.fromstring(z.read("xl/workbook.xml"))
            ns = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
            return [el.attrib.get("name", "") for el in root.findall(".//s:sheet", ns)]
    except Exception:
        return None


def check_data_sources(reg: dict, rep: Report) -> None:
    checked_contracts = 0
    for name, rel in reg.get("data_sources", {}).items():
        p = ROOT / rel
        if not p.exists():
            rep.add("ERROR", "SRC-001", f"数据源不存在：{name} -> {rel}")
            continue
        if rel.endswith(".xlsx"):
            expected = list(SHEET_CONTRACTS.get(name, []))
            if not expected and "周度报告" in name:
                m = re.match(r"(\d+)月周度报告", name)
                if m:
                    expected = [f"{m.group(1)}月全校周度报告总览", "华东区域简报", "华南区域简报", "实训单价核算表"]
            if expected:
                actual = _xlsx_sheet_names(p)
                checked_contracts += 1
                if actual is None:
                    rep.add("ERROR", "SRC-002", f"数据源无法读取工作簿结构：{name} -> {rel}")
                else:
                    miss = [s for s in expected if s not in actual]
                    if miss:
                        rep.add("ERROR", "SRC-002", f"{name} 缺少契约页签：{'、'.join(miss)}（将导致看板或排期脚本失效）")
    if checked_contracts:
        rep.add("INFO", "SRC-100", f"核心表格 Sheet 契约校验完成（{checked_contracts} 张表）")
    for i in reg.get("known_issues", []):
        rep.add("INFO", f"{i.get('id', 'KI')}", f"已知问题已登记：{i.get('script', '')[:60]}")


def check_backup_layout(rep: Report, base: Path | None = None) -> None:
    """_backup 顶层白名单：只允许 5 个备份类目 + 可选日志目录 + README/.DS_Store。

    违规目录报 ERROR（阻断），缺备份类目或非白名单文件报 WARN；日志目录可缺省。
    base 供 selftest 用临时目录复现，默认检查真实 _backup。
    """
    d = base or BACKUP
    if not d.exists():
        if base is None:
            rep.add("INFO", "BAK-100", "独立开源仓库模式（无 _backup 目录），跳过本地备份结构校验")
        else:
            rep.add("ERROR", "BAK-000", "_backup 目录不存在")
        return
    dirs = {p.name for p in d.iterdir() if p.is_dir()}
    files = {p.name for p in d.iterdir() if p.is_file()}
    extra_dirs = dirs - set(BACKUP_TOP_ALLOWED) - set(BACKUP_TOP_OPTIONAL)
    missing = set(BACKUP_TOP_ALLOWED) - dirs
    for n in sorted(extra_dirs):
        rep.add("ERROR", "BAK-001", f"备份顶层违规目录：_backup/{n}（只允许 5 类 + 日志，原规则见 ~/Desktop/_备份/原_backup_README.md）")
    for n in sorted(missing):
        rep.add("WARN", "BAK-002", f"备份顶层缺类目：_backup/{n}")
    for n in sorted(files - BACKUP_TOP_FILES):
        rep.add("WARN", "BAK-003", f"备份顶层非白名单文件：_backup/{n}")
    if not extra_dirs and not missing:
        rep.add("INFO", "BAK-100", "备份顶层合规：5 类目录齐备，无散落")


def check_stray_backups(rep: Report) -> None:
    """业务目录内不得自设备份夹：发现 `_backup` / `backup` 子目录报 WARN。

    2026-11-20 定：`_backup/` 是工作区唯一备份区，各业务目录内不再设二级备份夹。
    历史遗留的散落备份已归并 6 处；此项防止再长出来。
    """
    skip_top = {"_backup", "_工具台", ".ai-assistant", ".git"}
    hits: list[Path] = []
    for root, dirs, _files in os.walk(ROOT):
        cur = Path(root)
        rel = cur.relative_to(ROOT)
        if rel.parts and rel.parts[0] in skip_top:
            dirs[:] = []
            continue
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for d in list(dirs):
            if not rel.parts and d in skip_top:   # 顶层白名单目录本身不算散落
                continue
            if d.lower() in ("_backup", "backup"):
                hits.append(rel / d)
                dirs.remove(d)
    for p in sorted(hits):
        rep.add("WARN", "BAK-004",
                f"业务目录内自设备份夹：{p}（应归并至 ~/Desktop/_备份/，原规则见 ~/Desktop/_备份/原_backup_README.md）")
    if not hits:
        rep.add("INFO", "BAK-104", "无散落备份夹：_backup/ 为唯一备份区")

    # 检查业务目录内遗留的 _改前 / _bak 备份脚本
    stray_files: list[Path] = []
    for root, dirs, files in os.walk(ROOT):
        cur = Path(root)
        rel = cur.relative_to(ROOT)
        if rel.parts and rel.parts[0] in skip_top:
            dirs[:] = []
            continue
        dirs[:] = [d for d in dirs if d not in ("__pycache__", "_归档", "旧时代内容", "99 项目沉淀")]
        for fn in files:
            if fn.endswith((".py", ".swift")) and ("改前" in fn or "_bak" in fn.lower()):
                stray_files.append(rel / fn)
    for p in sorted(stray_files):
        rep.add("WARN", "BAK-005", f"业务目录内遗留备份脚本：{p}（应移入 ~/Desktop/_备份/ 或纳入 Git 归档）")


def check_ssot_drift(rep: Report) -> None:
    """检查生产脚本兜底课程包/档位是否与 rules.yaml（唯一机器源）发生漂移。"""
    rules_path = ROOT / "." / "workbench" / "_断言" / "rules.yaml"
    if not rules_path.exists():
        return
    try:
        import yaml
        cfg = yaml.safe_load(rules_path.read_text(encoding="utf-8")) or {}
    except Exception:
        return
    la = cfg.get("logic_assertions", {})
    wbooks = {k: int(v["words"]) for k, v in (la.get("word_books") or {}).items()
              if not str(k).startswith("_") and isinstance(v, dict) and "words" in v}
    stiers = {int(t["max_min"]): int(t["words_per_lesson"])
              for t in (la.get("speed_tiers") or {}).get("tiers", [])}

    card_swift = ROOT / "." / "workbench" / "scripts" / "档案" / "生成实操诊断卡.swift"
    if card_swift.exists():
        txt = card_swift.read_text(encoding="utf-8", errors="replace")
        for m, w in re.findall(r"(\d+):\s*SpeedTier\([^)]*?wordsPerLesson:\s*(\d+)", txt):
            mm, ww = int(m), int(w)
            if mm in stiers and stiers[mm] != ww:
                rep.add("WARN", "SSOT-001", f"生成实操诊断卡.swift {mm}分钟档 {ww} ≠ rules.yaml {stiers[mm]}")
        for code, tw in re.findall(r'"([A-Za-z0-9+]+)":\s*BookPreset\([^)]*?totalWords:\s*(\d+)', txt, re.S):
            if code in wbooks and wbooks[code] != int(tw):
                rep.add("WARN", "SSOT-002", f"生成实操诊断卡.swift {code} 单元数 {tw} ≠ rules.yaml {wbooks[code]}")

    arch_py = ROOT / "." / "workbench" / "scripts" / "看板" / "build_member_archive_html.py"
    if arch_py.exists():
        atxt = arch_py.read_text(encoding="utf-8", errors="replace")
        if "DB_JSON_PATH" not in atxt or "window.__AIOPS_MEMBERS_DB__" not in atxt:
            rep.add("WARN", "SSOT-003", "build_member_archive_html.py 缺少 members_db.json / .js 真源输出")
    rep.add("INFO", "SSOT-100", "单一事实源漂移检查完成（Swift 兜底课程包/档位与工作台数据桥对齐）")


def check_skill_index(rep: Report) -> None:
    """skill 索引存在性与时效：缺失或超过 60 天未更新报 WARN。"""
    idx = HERE / "skill索引.md"
    if not idx.exists():
        rep.add("WARN", "SKL-000", "skill索引.md 不存在，运行 python3 governance/gen_skill_index.py 生成")
        return
    text = idx.read_text(encoding="utf-8", errors="replace")
    m = re.search(r"生成：(\d{4}-\d{2}-\d{2})", text)
    if not m:
        rep.add("WARN", "SKL-001", "skill索引.md 缺生成日期，无法判断时效")
        return
    age = (datetime.date.today() - datetime.date.fromisoformat(m.group(1))).days
    if age > 60:
        rep.add("WARN", "SKL-002", f"skill 索引已 {age} 天未更新，跑 python3 governance/gen_skill_index.py 刷新")
    else:
        rep.add("INFO", "SKL-100", f"skill 索引时效正常（{age} 天前生成）")


SHEET_HARDCODE_RE = re.compile(r"xl/worksheets/sheet(?:\d+|\{)[^\"'\n]*\.xml")


def check_sheet_hardcoding(rep: Report, scan_dir: Path | None = None) -> None:
    """规则 A：禁止生产脚本硬编码物理 xl/worksheets/sheetN.xml（应按 workbook.xml 表名解析）。"""
    base = scan_dir or (ROOT / "." / "workbench")
    hits = 0
    for p in sorted(base.rglob("*.py")):
        if "__pycache__" in p.parts or p.resolve() == Path(__file__).resolve():
            continue
        txt = p.read_text(encoding="utf-8", errors="replace")
        for lineno, line in enumerate(txt.splitlines(), 1):
            stripped = line.lstrip()
            if stripped.startswith("#"):
                continue
            if SHEET_HARDCODE_RE.search(line):
                rel = p.relative_to(ROOT) if str(p).startswith(str(ROOT)) else p.name
                rep.add("ERROR", "SHEET-001", f"禁止物理 sheetN.xml 硬编码：{rel}:{lineno}（应按 workbook.xml 表名解析）")
                hits += 1
    if hits == 0 and scan_dir is None:
        rep.add("INFO", "SHEET-100", "无物理 sheetN.xml 硬编码：全部脚本均按表名解析工作表")


def selftest(rep: Report) -> None:
    """自检的自检：注入已知缺陷与业务边界用例，确认门禁与断言确实有效。"""
    import tempfile
    fake = {
        "meta": {}, "shared_params": {}, "data_sources": {},
        "known_issues": [],
        "scripts": [
            {"id": "T1", "path": "__definitely_missing__.py", "lang": "python3",
             "params": {}, "readme": "__missing_readme__.md", "deps": []},
            {"id": "T2", "path": "governance/selfcheck.py", "lang": "python3",
             "params": {"k": "__no" + "_such_literal__"}, "readme": "governance/registry.json", "deps": []},
            {"id": "T3", "path": "governance/selfcheck.py", "lang": "py",
             "entry": "cd samples/_断言", "params": {}, "readme": "governance/README.md", "deps": []},
        ],
    }
    probe = Report()
    check_scripts(fake, probe, deep=False)
    codes = {c for _, c, _ in probe.items}
    expect = {"T1-001", "T1-020", "T2-010", "T3-005", "T3-011"}
    missing = expect - codes
    if missing:
        rep.add("ERROR", "SELF-001", f"自检失效：未捕获注入缺陷 {sorted(missing)}")
    else:
        rep.add("INFO", "SELF-100", "复现测试通过：缺文件 / 缺 README / 参数漂移 / 非法 lang / 退役路径 均被捕获")
    bad = Report()
    try:
        json.loads("{not json")
    except json.JSONDecodeError:
        bad.add("ERROR", "REG-001", "simulated")
    if bad.count("ERROR") != 1:
        rep.add("ERROR", "SELF-002", "报告分级器异常")

    # 备份顶层白名单 & 物理 sheetN.xml 硬编码复现测试
    with tempfile.TemporaryDirectory() as td:
        fake_b = Path(td) / "_backup"
        fake_b.mkdir()
        for n in BACKUP_TOP_ALLOWED:
            (fake_b / n).mkdir()
        (fake_b / "2026-01-01_违规日期夹").mkdir()
        probe2 = Report()
        check_backup_layout(probe2, fake_b)
        if "BAK-001" not in {c for _, c, _ in probe2.items}:
            rep.add("ERROR", "SELF-003", "自检失效：未捕获备份顶层违规目录")
        else:
            rep.add("INFO", "SELF-101", "复现测试通过：备份顶层违规目录被捕获")

        fake_s = Path(td) / "bad_sheet.py"
        fake_s.write_text('x = z.read("xl/worksheets/sheet6.xml")\n', encoding="utf-8")
        probe3 = Report()
        check_sheet_hardcoding(probe3, Path(td))
        if "SHEET-001" not in {c for _, c, _ in probe3.items}:
            rep.add("ERROR", "SELF-004", "自检失效：未捕获物理 sheetN.xml 硬编码")
        else:
            rep.add("INFO", "SELF-102", "复现测试通过：物理 sheetN.xml 硬编码被捕获")

    # 业务口径边界回归测试（需 openpyxl + yaml；缺依赖时留 INFO 跳过）
    try:
        import openpyxl
        import yaml  # noqa: F401
        assert_dir = str(ROOT / "." / "workbench" / "_断言")
        if assert_dir not in sys.path:
            sys.path.insert(0, assert_dir)
        from loader import SheetData
        from schema_checks import Checker
        import logic_checks
        import cross_checks

        # 边界 1：M-09 须剔除外校支援，并以体验成功人数为分母（1/2 = 50.0%，而非 1/3 或 1/4）
        exp_sd = SheetData(
            file="selftest.xlsx",
            sheet="体验与跟单中枢",
            header_row=6,
            headers=["成员姓名", "分部", "生源归属", "SOP体验成功", "是否成交"],
            rows=[
                {"成员姓名": "甲", "分部": "华东分部", "生源归属": "本校", "SOP体验成功": "✅ 是", "是否成交": "是"},
                {"成员姓名": "乙", "分部": "华东分部", "生源归属": "本校", "SOP体验成功": "✅ 是", "是否成交": "否"},
                {"成员姓名": "丙", "分部": "南区", "生源归属": "外校支援", "SOP体验成功": "✅ 是", "是否成交": "否"},
                {"成员姓名": "丁", "分部": "华东分部", "生源归属": "本校", "SOP体验成功": "❌ 否", "是否成交": "否"},
            ],
            row_nums=[7, 8, 9, 10],
            missing_cache=set(),
        )
        c1 = Checker("selftest")
        logic_checks.check_operational_health(c1, exp_sd, None, None, None, {"rules": [], "logic_assertions": {}})
        m09_ok = any("M-09体验成交 1/2(50.0%)" in i.message for i in c1.issues)

        # 边界 2：AIOPS-201 同名成员同时存在常规交付行与模块三C阶段复盘行时，不可互相覆盖
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.cell(17, 1, "模块三 常规交付")
        ws.cell(17, 2, "① 示例人员60 (高阶档·L3) 课时h")
        ws.cell(25, 1, "模块三C 已结课阶段复盘")
        ws.cell(25, 2, "① 示例人员60 (高阶档·L3·阶段复盘) 课时h")
        srows = cross_checks._member_rows(ws)
        retrain_ok = srows == [("示例人员60", 17, False), ("示例人员60", 25, True)]

        if m09_ok and retrain_ok:
            rep.add("INFO", "SELF-103", "边界回归通过：M-09 外校剔除+成功分母 & AIOPS-201 常规/阶段复盘行隔离 均正常")
        else:
            rep.add("ERROR", "SELF-005", f"边界回归失败：m09_ok={m09_ok}, retrain_ok={retrain_ok}")
    except ImportError:
        rep.add("INFO", "SELF-103", "边界回归已跳过（当前 Python 缺 openpyxl/yaml，请用 AI Assistant Python 运行）")


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--deep", action="store_true", help="追加 Swift 静态解析")
    ap.add_argument("--selftest", action="store_true", help="运行自检的复现测试")
    args = ap.parse_args()

    rep = Report()
    reg = check_registry(rep)
    if reg:
        check_scripts(reg, rep, args.deep)
        check_unregistered_scripts(reg, rep)
        check_deps(reg, rep)
        check_data_sources(reg, rep)
    check_backup_layout(rep)
    check_stray_backups(rep)
    check_sheet_hardcoding(rep)
    check_ssot_drift(rep)
    check_skill_index(rep)
    if args.selftest:
        selftest(rep)
    print(rep.render())
    return 1 if rep.count("ERROR") else 0


if __name__ == "__main__":
    sys.exit(main())
