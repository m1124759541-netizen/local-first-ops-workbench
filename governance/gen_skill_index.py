#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 governance/skill索引.md：扫描所有 SKILL.md 的 frontmatter，只读源 + 只写索引本身。

用法：python3 governance/gen_skill_index.py
"""
from __future__ import annotations

import datetime
import re
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[2]
OUT = HERE / "skill索引.md"
SOURCES = [
    ("用户级", Path.home() / ".ai-assistant" / "skills"),
    ("项目级", ROOT / ".ai-assistant" / "skills"),
]


def parse_fm(p: Path) -> tuple[str, str]:
    """取 frontmatter 的 name / description（支持单行与 YAML 多行块标量 |- / | / > / >-）。"""
    s = p.read_text(encoding="utf-8", errors="replace")
    name, desc = p.decisionMaker.name, ""
    m = re.search(r"^---\s*\n(.*?)\n---", s, re.S)
    if m:
        fm = m.group(1)
        n = re.search(r"^name:\s*(.+)$", fm, re.M)
        if n:
            name = n.group(1).strip().strip("\"'")
        lines = fm.splitlines()
        for idx, line in enumerate(lines):
            dm = re.match(r"^description:\s*(.*)$", line)
            if not dm:
                continue
            val = dm.group(1).strip()
            if val in ("|", "|-", "|+", ">", ">-", ">+"):
                block: list[str] = []
                for sub in lines[idx + 1:]:
                    if sub and not sub[0].isspace():
                        break
                    if sub.strip():
                        block.append(sub.strip())
                desc = " ".join(block)
            else:
                desc = val.strip("\"'")
            break
    return name, desc


def shorten(text: str, limit: int = 72) -> str:
    text = re.sub(r"\s+", " ", text).strip()
    return text if len(text) <= limit else text[: limit - 1] + "…"


rows: list[tuple[str, str, str]] = []
for label, base in SOURCES:
    if not base.exists():
        continue
    for p in sorted(base.glob("*/SKILL.md")):
        name, desc = parse_fm(p)
        rows.append((name, desc, label))

seen: set[str] = set()
uniq = []
for name, desc, label in rows:
    if name in seen:
        continue
    seen.add(name)
    uniq.append((name, desc, label))
uniq.sort(key=lambda x: x[0].lower())

lines = [
    "# Skill 索引（自动生成）",
    "",
    f"> 生成：{datetime.datetime.now().strftime('%Y-%m-%d %H:%M')} ｜ 共 {len(uniq)} 个 ｜ 来源：用户级 `~/.ai-assistant/skills/` 与工作区 `.ai-assistant/skills/`",
    "> **本文件由 `gen_skill_index.py` 扫描生成，勿手改。** 场景级速查（什么场景用哪个）见用户级 `MEMORY.md`「Skill 场景速查」；本索引只回答「有哪些 skill、各自干什么」。",
    "",
    "| # | skill | 用途（description） | 来源 |",
    "|---|-------|--------------------|------|",
]
for i, (name, desc, label) in enumerate(uniq, 1):
    lines.append(f"| {i} | `{name}` | {shorten(desc) or '—'} | {label} |")
lines += ["", "重新生成：`python3 governance/gen_skill_index.py`", ""]

OUT.write_text("\n".join(lines), encoding="utf-8")
print(f"已生成 {OUT} ｜ {len(uniq)} 个 skill（扫描 {len(rows)} 条，去重后 {len(uniq)}）")
