#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
实战工作台轻量数据体检门禁（S27 · 100% 标准库，不依赖 openpyxl）
每次同步后自动拦截 4 类硬错误：
  1. 课程包口径漂移：rules.yaml vs《成员实训台账·参数字典》vs《实战工作台_v3.0.html》LIB_META
  2. 成员档案真源纯净度：members_db.json 合法性、零污染/零重号、AA 列 100% 镜像、与《成员档案与成绩库》关键字段一致（规则 B）
  3. 经营大盘真源与桥接完整性：数据桥齐全、分分部复盘率数学自洽、部门实收与档案库一致、HTML 前端字段契约匹配（规则 C）
  4. 体验表结构健康度：体验测评记录表.xlsx 顶栏 AB3:AE4 完整、无 AE46:AE55 悬空无框线垃圾行
"""
import datetime
import json
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path("${WORKSPACE_ROOT}")
NS_S = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _read_xlsx_sheet_xml(z, sheet_name):
    """按 workbook.xml + rels 工作表名称定位 XML，严禁硬编码物理 sheetN.xml。"""
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    rmap = {r.attrib["Id"]: r.attrib["Target"] for r in rels}
    for sh in wb.findall(".//s:sheet", NS_S):
        if sh.attrib.get("name") == sheet_name:
            rid = sh.attrib[f"{{{NS_REL}}}id"]
            t = rmap[rid].lstrip("/")
            target = t if t.startswith("xl/") else f"xl/{t}"
            return ET.fromstring(z.read(target))
    return None


def _read_shared_strings(z):
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    sr = ET.fromstring(z.read("xl/sharedStrings.xml"))
    return ["".join(t.text or "" for t in si.findall(".//s:t", NS_S)) for si in sr.findall("s:si", NS_S)]


def _serial_to_date(val):
    try:
        n = int(float(val))
        if 40000 < n < 60000:
            return (datetime.date(1899, 12, 30) + datetime.timedelta(days=n)).isoformat()
    except Exception:
        pass
    return str(val or "").strip()

errors = []
warnings = []


def ok(msg):
    print(f"  ✅ {msg}")


def fail(msg):
    errors.append(msg)
    print(f"  ❌ {msg}")


def warn(msg):
    warnings.append(msg)
    print(f"  ⚠️  {msg}")


def parse_rules_word_books():
    txt = (ROOT / "_断言/rules.yaml").read_text(encoding="utf-8")
    m = re.search(r"  word_books:\n(.*?)(?:\n  \w|\Z)", txt, re.S)
    books = {}
    if not m:
        return books
    cur = None
    for line in m.group(1).splitlines():
        mk = re.match(r"^    ([A-Za-z0-9+]+):\s*$", line)
        if mk:
            cur = mk.group(1)
            books[cur] = {}
            continue
        if cur:
            mv = re.match(r"^      (words|days|price):\s*(\d+)", line)
            if mv:
                books[cur][mv.group(1)] = int(mv.group(2))
    return books


def check_word_books():
    print("▶ [体检 1/4] 课程包口径一致性（rules.yaml ↔ 上课表参数字典 ↔ 实战工作台）")
    rules_books = parse_rules_word_books()
    if not rules_books or "A" not in rules_books:
        fail("无法从 rules.yaml 解析 word_books")
        return

    xs_path = ROOT / "samples/成员实训台账.xlsx"
    with zipfile.ZipFile(xs_path) as z:
        ss = []
        if "xl/sharedStrings.xml" in z.namelist():
            sr = ET.fromstring(z.read("xl/sharedStrings.xml"))
            ss = ["".join(t.text or "" for t in si.findall(".//s:t", NS_S)) for si in sr.findall("s:si", NS_S)]
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rmap = {r.attrib["Id"]: r.attrib["Target"] for r in rels}
        target = None
        for sh in wb.findall(".//s:sheet", NS_S):
            if sh.attrib.get("name") == "参数字典":
                rid = sh.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
                t = rmap[rid].lstrip("/")
                target = t if t.startswith("xl/") else f"xl/{t}"
                break
        if not target:
            fail("成员实训台账.xlsx 缺少「参数字典」Sheet")
            return
        sxml = ET.fromstring(z.read(target))
        xs_books = {}
        for row in sxml.findall(".//s:row", NS_S):
            vals = {}
            for c in row.findall("s:c", NS_S):
                col = "".join(ch for ch in c.attrib["r"] if ch.isalpha())
                if col not in ("J", "K", "L", "Q"):
                    continue
                v = c.find("s:v", NS_S)
                t = c.attrib.get("t", "")
                if v is not None and v.text is not None:
                    vals[col] = ss[int(v.text)] if (t == "s" and v.text.isdigit()) else v.text
            code = str(vals.get("J", "")).strip()
            if code in rules_books:
                xs_books[code] = {
                    "words": int(float(vals["K"])) if "K" in vals else None,
                    "price": int(float(vals["L"])) if "L" in vals else None,
                    "days": int(float(vals["Q"])) if "Q" in vals else None,
                }

    mismatches = []
    for code, ref in rules_books.items():
        if code not in xs_books:
            continue
        got = xs_books[code]
        for k in ("words", "days", "price"):
            if ref.get(k) is not None and got.get(k) is not None and ref[k] != got[k]:
                mismatches.append(f"上课表参数字典 {code}.{k}={got[k]} ≠ rules.yaml({ref[k]})")

    wb_html = (ROOT / "实战工作台_v3.0.html").read_text(encoding="utf-8")
    for code, ref in rules_books.items():
        m = re.search(rf'"{re.escape(code)}"\s*:\s*\{{[^\n]*?words:(\d+),\s*price:(\d+),\s*stdDays:(\d+)', wb_html)
        if m:
            w, pr, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
            if ref.get("words") and w != ref["words"]:
                mismatches.append(f"工作台 LIB_META.{code}.words={w} ≠ rules.yaml({ref['words']})")
            if ref.get("days") and d != ref["days"]:
                mismatches.append(f"工作台 LIB_META.{code}.stdDays={d} ≠ rules.yaml({ref['days']})")
            if ref.get("price") and pr and pr != ref["price"]:
                mismatches.append(f"工作台 LIB_META.{code}.price={pr} ≠ rules.yaml({ref['price']})")

    if mismatches:
        for mm in mismatches:
            fail(mm)
    else:
        ok(f"课程包口径 100% 一致（含 A 课程包 {rules_books['A']['words']}词 / {rules_books['A']['days']}天 / ¥{rules_books['A']['price']}）")


def check_members_db():
    print("▶ [体检 2/4] 成员档案真源纯净度（members_db.json 方案 B 校验）")
    p = ROOT / "_assets/_core/members_db.json"
    if not p.exists():
        fail("缺少 members_db.json")
        return
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
    except Exception as e:
        fail(f"members_db.json 解析失败：{e}")
        return
    stus = data.get("members") or []
    if len(stus) < 10:
        fail(f"members_db.json 成员数异常：{len(stus)}")
        return

    ids = set()
    dup_ids, tag_leaks, dup_notes = [], [], []
    for s in stus:
        sid = s.get("id") or ""
        nm = (s.get("meta") or {}).get("name") or "未命名"
        if sid:
            if sid in ids:
                dup_ids.append(f"{sid}({nm})")
            ids.add(sid)
        note = ((s.get("decisionMaker") or {}).get("note") or "").strip()
        if "【中枢最新备注】" in note:
            tag_leaks.append(nm)
        paras = [x.strip() for x in note.splitlines() if x.strip()]
        if len(paras) != len(set(paras)):
            dup_notes.append(nm)

    if dup_ids:
        fail(f"存在重复档案编号：{', '.join(dup_ids)}")
    if tag_leaks:
        fail(f"decisionMaker.note 出现【中枢最新备注】污染：{', '.join(tag_leaks)}")
    if dup_notes:
        fail(f"decisionMaker.note 存在重复段落：{', '.join(dup_notes)}")
    # 同步核对体验表 AA 列与 decisionMaker.aaNote 是否 100% 镜像一致
    aa_drift = []
    ty_path = ROOT / "samples/体验测评记录表.xlsx"
    if ty_path.exists():
        with zipfile.ZipFile(ty_path) as z:
            ss = _read_shared_strings(z)
            s1 = _read_xlsx_sheet_xml(z, "体验与跟单中枢")
            ty_aa = {}
            if s1 is not None:
                for row in s1.findall(".//s:row", NS_S):
                    if int(row.attrib["r"]) < 7:
                        continue
                    nm = aa = ""
                    for c in row.findall("s:c", NS_S):
                        col = "".join(ch for ch in c.attrib["r"] if ch.isalpha())
                        if col not in ("F", "AA"):
                            continue
                        v = c.find("s:v", NS_S)
                        t = c.attrib.get("t", "")
                        val = ss[int(v.text)] if (v is not None and v.text and t == "s" and v.text.isdigit()) else (v.text if v is not None else "")
                        if col == "F":
                            nm = str(val).strip()
                        elif col == "AA":
                            aa = str(val).strip()
                    if nm and nm not in {"示例排除A", "示例排除B"}:
                        ty_aa[nm] = aa
        for s in stus:
            nm = (s.get("meta") or {}).get("name") or ""
            if nm in ty_aa and str((s.get("decisionMaker") or {}).get("aaNote") or "").strip() != ty_aa[nm]:
                aa_drift.append(nm)
    if aa_drift:
        fail(f"decisionMaker.aaNote 与体验表 AA 列不一致：{', '.join(aa_drift)}")

    # 规则 B：核对 members_db.json 与《成员档案与成绩库》关键字段一致，并拦截 exp.level 纯数字错表污染
    stu_by_name = {(s.get("meta") or {}).get("name"): s for s in stus if (s.get("meta") or {}).get("name")}
    level_polluted = [
        nm for nm, s in stu_by_name.items()
        if re.fullmatch(r"\d+(?:\.\d+)?", str((s.get("exp") or {}).get("level") or "").strip())
    ]
    if level_polluted:
        fail(f"exp.level 疑似错表数字污染：{', '.join(level_polluted)}")

    archive_drift = []
    xs_path = ROOT / "samples/成员实训台账.xlsx"
    if xs_path.exists():
        with zipfile.ZipFile(xs_path) as z:
            ss = _read_shared_strings(z)
            s_da = _read_xlsx_sheet_xml(z, "成员档案与成绩库")
            if s_da is not None:
                for row in s_da.findall(".//s:row", NS_S):
                    if int(row.attrib["r"]) < 6:
                        continue
                    vals = {}
                    for c in row.findall("s:c", NS_S):
                        col = "".join(ch for ch in c.attrib["r"] if ch.isalpha())
                        if col not in ("C", "D", "F", "H", "J"):
                            continue
                        v = c.find("s:v", NS_S)
                        t = c.attrib.get("t", "")
                        if v is not None and v.text is not None:
                            vals[col] = ss[int(v.text)] if (t == "s" and v.text.isdigit()) else v.text
                    nm = str(vals.get("C", "")).strip()
                    if not nm or nm not in stu_by_name:
                        continue
                    rec = stu_by_name[nm]
                    da_dt = _serial_to_date(vals.get("D", ""))
                    if da_dt and (rec.get("contract") or {}).get("signDate") != da_dt:
                        archive_drift.append(f"{nm}.signDate({(rec.get('contract') or {}).get('signDate')}≠{da_dt})")
                    if vals.get("J"):
                        da_amt = int(float(vals["J"]))
                        if int((rec.get("contract") or {}).get("amount") or 0) != da_amt:
                            archive_drift.append(f"{nm}.amount({(rec.get('contract') or {}).get('amount')}≠{da_amt})")
                    da_sch = str(vals.get("H", "")).strip()
                    if da_sch and not str((rec.get("basic") or {}).get("school") or "").strip():
                        archive_drift.append(f"{nm}.school(缺失，档案库={da_sch})")
    if archive_drift:
        fail(f"members_db.json 与《成员档案与成绩库》不一致：{', '.join(archive_drift[:8])}")

    if not (dup_ids or tag_leaks or dup_notes or aa_drift or level_polluted or archive_drift):
        ok(f"members_db.json 健康（{len(stus)} 人，0 重号，0 备注套娃，AA 列与《成员档案与成绩库》100% 对齐）")


def check_bridges():
    print("▶ [体检 3/4] 工作台 3 条离线数据桥完整性与大盘契约自洽")
    req = [
        ("_assets/_core/dashboard_data.json", 5000),
        ("_assets/_core/dashboard_data.js", 5000),
        ("_assets/_core/members_db.js", 10000),
        ("_assets/_core/sop_index.js", 50000),
    ]
    all_ok = True
    for rel, min_b in req:
        p = ROOT / rel
        if not p.exists() or p.stat().st_size < min_b:
            fail(f"数据桥缺失或异常偏小：{rel}")
            all_ok = False
    if not all_ok:
        return

    dj = json.loads((ROOT / "_assets/_core/dashboard_data.json").read_text(encoding="utf-8"))
    # 规则 C1：分分部复盘率与全校复盘率数学自洽（全校须位于 [min, max] 区间内，防分项漏剔结课成员）
    sm = dj.get("summary") or {}
    r_all = (sm.get("all") or {}).get("daka_rate_nov")
    r_wz = (sm.get("华东分部") or {}).get("daka_rate_nov")
    r_24 = (sm.get("华南分部") or {}).get("daka_rate_nov")
    c_ok = True
    if all(isinstance(x, (int, float)) and x > 0 for x in (r_all, r_wz, r_24)):
        lo, hi = min(r_wz, r_24) - 0.5, max(r_wz, r_24) + 0.5
        if not (lo <= r_all <= hi):
            fail(f"dashboard_data 复盘率口径矛盾：全校 {r_all}% 不在 [华东分部 {r_wz}%, 华南分部 {r_24}%] 之间")
            c_ok = False

    # 规则 C2：dept_matrix 实收总额与《成员档案与成绩库》动态对齐
    xs_path = ROOT / "samples/成员实训台账.xlsx"
    if xs_path.exists():
        with zipfile.ZipFile(xs_path) as z:
            ss = _read_shared_strings(z)
            s_da = _read_xlsx_sheet_xml(z, "成员档案与成绩库")
            if s_da is not None:
                da_rev = 0.0
                for row in s_da.findall(".//s:row", NS_S):
                    if int(row.attrib["r"]) < 6:
                        continue
                    vals = {}
                    for c in row.findall("s:c", NS_S):
                        col = "".join(ch for ch in c.attrib["r"] if ch.isalpha())
                        if col not in ("B", "C", "E", "J"):
                            continue
                        v = c.find("s:v", NS_S)
                        t = c.attrib.get("t", "")
                        if v is not None and v.text is not None:
                            vals[col] = ss[int(v.text)] if (t == "s" and v.text.isdigit()) else v.text
                    if vals.get("C") and vals.get("B") in ("华东分部", "华南分部") and vals.get("E") in ("班主任部", "咨询部") and vals.get("J"):
                        da_rev += float(vals["J"])
                dm_rev = sum(float(x.get("revenue") or 0) for x in (dj.get("dept_matrix") or []))
                if da_rev > 0 and abs(dm_rev - da_rev) > 1.0:
                    fail(f"dashboard_data.dept_matrix 实收合计 ¥{dm_rev:,.0f} ≠ 《成员档案与成绩库》¥{da_rev:,.0f}")
                    c_ok = False

    # 规则 C3：前后端核心字段契约核对（防后端改名/前端读 undefined）
    stus = dj.get("members") or []
    wb_html = (ROOT / "实战工作台_v3.0.html").read_text(encoding="utf-8")
    if stus:
        for fk in ("review_rate", "diagnosis"):
            if fk not in stus[0]:
                fail(f"dashboard_data.members 缺少核心字段：{fk}")
                c_ok = False
            elif f"s.{fk}" not in wb_html:
                fail(f"实战工作台_v3.0.html 未读取大盘核心字段：s.{fk}")
                c_ok = False

    if c_ok:
        ok(f"全部数据桥齐全且口径/契约自洽（大盘同步时间：{dj.get('updated_at', '—')}）")


def check_tiyan_sheet():
    print("▶ [体检 4/4] 体验测评记录表结构健康度")
    p = ROOT / "samples/体验测评记录表.xlsx"
    with zipfile.ZipFile(p) as z:
        s1 = _read_xlsx_sheet_xml(z, "体验与跟单中枢")
        if s1 is None:
            fail("体验测评记录表.xlsx 缺少「体验与跟单中枢」Sheet")
            return
        mcs = {m.attrib["ref"] for m in s1.findall(".//s:mergeCell", NS_S)}
        if "AB3:AE3" not in mcs or "AB4:AE4" not in mcs:
            warn("体验表顶部 AB3:AE4 KPI 横幅未合并")
        stray = 0
        for row in s1.findall(".//s:row", NS_S):
            rn = int(row.attrib["r"])
            if rn >= 46:
                cs = row.findall("s:c", NS_S)
                if len(cs) == 1 and cs[0].attrib["r"].startswith("AE") and cs[0].find("s:v", NS_S) is None:
                    stray += 1
        if stray:
            warn(f"体验表 AE46+ 发现 {stray} 行悬空空白样式行")
        else:
            ok("体验测评记录表顶栏横幅与底部收口正常")


def main():
    check_word_books()
    check_members_db()
    check_bridges()
    check_tiyan_sheet()
    print("")
    if errors:
        print(f"🚨 体检未通过：发现 {len(errors)} 项硬错误（{len(warnings)} 项提醒），请处理后再用工作台！")
        sys.exit(1)
    print(f"🟢 体检全部通过（0 错误，{len(warnings)} 提醒）")


if __name__ == "__main__":
    main()
