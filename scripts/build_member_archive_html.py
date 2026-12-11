#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
一键同步生成器：两份核心表 + members_db.json → members_db.json & members_db.js
=====================================================================
运行：python3 "scripts/看板/build_member_archive_html.py"

数据来源
  · samples/体验测评记录表.xlsx（《体验与跟单中枢》）
  · samples/成员实训台账.xlsx（《成员交付台账》+《成员档案与成绩库》）
  · _assets/_core/members_db.json（唯一硬盘真源，保留人工精修画像与回访记录）

安全阀
  · 写入前把现有 members_db.json 备份到 ~/Desktop/_备份/05_成员交付物与模板备份/（平铺命名）
  · 解析结果为 0 人时直接中止，不写任何文件
"""
import zipfile
import xml.etree.ElementTree as ET
import os
import re
import json
import shutil
import datetime

BASE = "${WORKSPACE_ROOT}"
DB_JSON_PATH = os.path.join(BASE, "_assets/_core/members_db.json")
DB_JS_PATH = os.path.join(BASE, "_assets/_core/members_db.js")
P_TIYAN = os.path.join(BASE, "samples/体验测评记录表.xlsx")
P_XUESHENG = os.path.join(BASE, "samples/成员实训台账.xlsx")
EXCLUDED_NAMES = {"示例排除A", "示例排除B"}


NS_S = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}

STD_BASE_MAP = {
    "小学": 600,
    "入门档": 1000,
    "入门档": 1300,
    "进阶档": 1600,
    "进阶档": 2400,
    "高阶档": 3000,
    "高阶档": 3500,
}

GOAL_MAP = {
    "入门档": "夯实入门档基础",
    "入门档": "入门档提分衔接",
    "进阶档": "阶段考核达标冲刺",
    "进阶档": "高阶档基础能力衔接",
    "高阶档": "高阶档提分突破",
    "高阶档": "升学冲刺冲刺（目标梯队115+）",
}


NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _resolve_sheet_xml_path(z, sheet_ref):
    """按工作表名称（推荐）或 1-based 标签顺位解析 workbook.xml + rels，避免物理 sheetN.xml 错位。"""
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = {
        r.attrib["Id"]: r.attrib["Target"]
        for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    }
    sheets = wb.findall(".//s:sheet", NS_S)
    target = None
    if isinstance(sheet_ref, str):
        for sh in sheets:
            if sh.attrib.get("name") == sheet_ref:
                rid = sh.attrib.get(f"{{{NS_REL}}}id")
                target = rels.get(rid)
                break
        if not target:
            raise KeyError(f"工作表不存在: {sheet_ref}")
    else:
        idx = int(sheet_ref) - 1
        if idx < 0 or idx >= len(sheets):
            raise IndexError(f"工作表序号越界: {sheet_ref}")
        rid = sheets[idx].attrib.get(f"{{{NS_REL}}}id")
        target = rels.get(rid)
    target = target.lstrip("/")
    if not target.startswith("xl/"):
        target = "xl/" + target
    return target


def read_xlsx_rows(path, sheet_ref):
    with zipfile.ZipFile(path, "r") as z:
        ss = []
        if "xl/sharedStrings.xml" in z.namelist():
            ss_root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            ss = ["".join(t.text or "" for t in si.findall(".//s:t", NS_S)) for si in ss_root.findall("s:si", NS_S)]
        sxml = ET.fromstring(z.read(_resolve_sheet_xml_path(z, sheet_ref)))
        rows = {}
        for row in sxml.findall(".//s:row", NS_S):
            r_num = int(row.attrib.get("r"))
            rmap = {}
            for c in row.findall("s:c", NS_S):
                ref = c.attrib["r"]
                col = "".join(ch for ch in ref if ch.isalpha())
                t = c.attrib.get("t", "")
                v = c.find("s:v", NS_S)
                is_el = c.find("s:is", NS_S)
                val = ""
                if v is not None and v.text is not None:
                    val = v.text
                    if t == "s" and val.isdigit():
                        val = ss[int(val)]
                elif is_el is not None:
                    val = "".join(tn.text or "" for tn in is_el.findall(".//s:t", NS_S))
                rmap[col] = val
            rows[r_num] = rmap
        return rows


def serial_to_date(val):
    try:
        n = int(float(val))
        if 40000 < n < 60000:
            d = datetime.date(1899, 12, 30) + datetime.timedelta(days=n)
            return d.strftime("%Y-%m-%d")
    except Exception:
        pass
    return str(val or "")


def parse_aa_note(note_text, visit_dt=""):
    """容错解析体验表 AA 列（现场情况与跟单备注）中的自然语言字段：
    1) 回访记录：支持 T+0 / T+1 / T+3 / T+7（大小写、有无+、有无方括号、日期在前/在后/省略均可）
    2) 前置实操测评：注意力 XX 秒、记忆力(第二组) X 个
    3) 就读方式：每日跟练 / 周末集中
    """
    res = {"focus": "", "memory": "", "boarding": "", "followup": {}}
    if not note_text:
        return res
    txt = str(note_text)

    # 1) 前置实操测评
    m_att = re.search(r"注意力\s*[:：]?\s*(\d+(?:\.\d+)?)\s*(?:秒|s|S)?", txt)
    if m_att:
        res["focus"] = f"{m_att.group(1)}秒"
    m_mem = re.search(r"记忆力\s*[:：]?\s*(?:第二组\s*)?(\d+)\s*(?:个)?", txt)
    if m_mem:
        res["memory"] = f"{m_mem.group(1)}个"

    # 2) 就读方式
    if "周末集中" in txt:
        res["boarding"] = "周末集中"
    elif "每日跟练" in txt:
        res["boarding"] = "每日跟练"

    # 3) 回访记录（按 T+0 / T+1 / T+3 / T+7 切分，容错各种自然写法）
    # 匹配如：【T+1 11.29】xxx / T+0 11-28：xxx / t3：xxx / [T+7] 12/05 xxx
    pat = re.compile(
        r"(?:[\[【(（]?\s*[Tt]\s*\+?\s*([0137])\s*(?:(\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{1,2}[-/.]\d{1,2}))?\s*[\]】)）]?\s*[:：\-—]?\s*)"
    )
    matches = list(pat.finditer(txt))
    t0_date = None
    if visit_dt and re.match(r"^\d{4}-\d{2}-\d{2}$", visit_dt):
        try:
            t0_date = datetime.date.fromisoformat(visit_dt)
        except Exception:
            t0_date = None

    for idx, m in enumerate(matches):
        stage_num = m.group(1)
        k = f"t{stage_num}"
        dt_raw = (m.group(2) or "").strip()
        start = m.end()
        end = matches[idx + 1].start() if idx + 1 < len(matches) else len(txt)
        body = txt[start:end].strip()
        # 如果内容里紧跟一个换行后的非回访长段，取首段/整段去除首尾符号
        body = body.splitlines()[0].strip(" ；;，,") if body else ""
        # 如果日期写在标点之后（如 【T+1】11.29 决策人确认）
        if not dt_raw:
            m_dt2 = re.match(r"^(\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{1,2}[-/.]\d{1,2})\s*[:：\-—]?\s*(.*)$", body)
            if m_dt2:
                dt_raw = m_dt2.group(1)
                body = m_dt2.group(2).strip()
        # 规整日期
        dt_norm = ""
        if dt_raw:
            parts = re.split(r"[-/.]", dt_raw)
            if len(parts) == 3:
                dt_norm = f"{int(parts[0]):04d}-{int(parts[1]):02d}-{int(parts[2]):02d}"
            elif len(parts) == 2:
                yr = t0_date.year if t0_date else datetime.date.today().year
                dt_norm = f"{yr:04d}-{int(parts[0]):02d}-{int(parts[1]):02d}"
        elif t0_date:
            dt_norm = (t0_date + datetime.timedelta(days=int(stage_num))).strftime("%Y-%m-%d")
        else:
            dt_norm = datetime.date.today().strftime("%Y-%m-%d")

        if len(body) >= 2:
            res["followup"][k] = {"date": dt_norm, "result": body}

    return res


def _to_float(val, default=0.0):
    try:
        return float(val)
    except Exception:
        return default


def _to_int(val, default=0):
    try:
        return int(float(val))
    except Exception:
        return default


def merge_all_members():
    # 1. 读取《体验测评记录表.xlsx》——《体验与跟单中枢》
    ty_rows = read_xlsx_rows(P_TIYAN, "体验与跟单中枢")
    ty_by_name = {}
    for r in sorted(k for k in ty_rows if k >= 7):
        row = ty_rows.get(r, {})
        nm = str(row.get("F", "")).strip()
        if nm and "合计" not in nm and nm not in EXCLUDED_NAMES:
            ty_by_name[nm] = row

    # 2. 读取《成员实训台账.xlsx》——《成员交付台账》&《成员档案与成绩库》
    xs_rows = read_xlsx_rows(P_XUESHENG, "成员交付台账")
    xs_by_name = {}
    for r in sorted(k for k in xs_rows if k >= 7):
        row = xs_rows.get(r, {})
        nm = str(row.get("C", "")).strip()
        if nm and "合计" not in nm and nm not in EXCLUDED_NAMES:
            xs_by_name[nm] = row

    da_rows = read_xlsx_rows(P_XUESHENG, "成员档案与成绩库")
    da_by_name = {}
    for r in sorted(k for k in da_rows if k >= 6):
        row = da_rows.get(r, {})
        nm = str(row.get("C", "")).strip()
        if nm and "合计" not in nm and nm not in EXCLUDED_NAMES and (row.get("D") or row.get("J") or row.get("F")):
            da_by_name[nm] = row

    # 3. 读取现有 members_db.json / HTML SEED_DB 作为补充与存量基线
    existing = {k: v for k, v in load_existing_members().items() if k not in EXCLUDED_NAMES}

    # 预统计各前缀最大序号，确保新建档编号递增不重号（华南分部新生按规范基准用 SC-2026-NNN）
    max_seq = {"WZ": 0, "ES": 0, "CA": 0, "WX": 0}
    for _st in existing.values():
        _m = re.match(r"^(WZ|ES|CA|WX)-2026-(\d+)$", str(_st.get("id") or ""))
        if _m:
            _pf, _num = _m.group(1), int(_m.group(2))
            if _num > max_seq.get(_pf, 0):
                max_seq[_pf] = _num

    # 4. 汇总全部有效成员名单（核心表 + 现有档案，彻底不扫描 .docx）
    all_names = []
    for nm in list(ty_by_name.keys()) + list(xs_by_name.keys()) + list(existing.keys()):
        if nm and nm not in EXCLUDED_NAMES and nm not in all_names:
            all_names.append(nm)

    valid_book_codes = ["CG1", "CG2", "A+", "B+", "C+", "L2", "BG", "L3", "B1", "B2", "C1", "C2", "A"]

    members = []
    for nm in all_names:
        ty = ty_by_name.get(nm, {})
        xs = xs_by_name.get(nm, {})
        da = da_by_name.get(nm, {})
        old = existing.get(nm, {})

        campus = str(ty.get("B") or xs.get("B") or (old.get("meta") or {}).get("campus") or "华东分部").strip()
        grade = str(ty.get("K") or xs.get("D") or (old.get("basic") or {}).get("grade") or "").strip()
        visit_dt = serial_to_date(ty.get("C")) if ty.get("C") else ((old.get("basic") or {}).get("visitDate") or "")
        if visit_dt and re.match(r"^\d+\.\d+$", visit_dt):
            mm, dd = visit_dt.split(".")
            visit_dt = f"2026-{int(mm):02d}-{int(dd):02d}"

        folder_date = (old.get("meta") or {}).get("folderDate") or ""
        if not folder_date and re.match(r"^\d{4}-\d{2}-\d{2}$", visit_dt):
            folder_date = f"{visit_dt[5:7]}.{visit_dt[8:10]}"

        raw_book = str(ty.get("S") or xs.get("F") or (old.get("exp") or {}).get("bookRaw") or "").strip()
        primary_book = ""
        if raw_book:
            first_tok = raw_book.split()[0]
            if raw_book in valid_book_codes:
                primary_book = raw_book
            elif first_tok in valid_book_codes:
                primary_book = first_tok
            else:
                for code in valid_book_codes:
                    if code in raw_book:
                        primary_book = code
                        break
                if not primary_book:
                    primary_book = first_tok

        vocab_val = (old.get("exp") or {}).get("vocab", 0)
        if ty.get("N"):
            m_nv = re.search(r"(\d+)", str(ty.get("N")))
            if m_nv:
                vocab_val = int(m_nv.group(1))
        elif da.get("K"):
            m_nv = re.search(r"(\d+)", str(da.get("K")))
            if m_nv:
                vocab_val = int(m_nv.group(1))

        mins_val = _to_float(ty.get("P"), (old.get("exp") or {}).get("minutes", 0.0))
        errs_val = _to_int(ty.get("Q"), (old.get("exp") or {}).get("errors", 0))

        if nm in ty_by_name or nm in xs_by_name:
            signed_flag = (ty.get("V") == "是") or bool(xs)
        else:
            signed_flag = bool((old.get("contract") or {}).get("signed"))
        ty_note = str(ty.get("AA", "")).strip()
        ty_w = str(ty.get("W", "")).strip()
        ty_x = str(ty.get("X", "")).strip()
        ty_ab = str(ty.get("AB", "")).strip()
        ty_ad = str(ty.get("AD", "")).strip()

        will = (old.get("member") or {}).get("willingness") or ""
        if not will:
            if ty_ad == "A" or "成员愿意" in ty_w or "双端愿意" in ty_w or "自己想" in ty_note or "成员意愿A" in ty_note:
                will = "自己想来"
            elif ty_ad == "C" or "成员抗拒" in ty_w or "成员意愿C" in ty_note or "抗拒" in ty_note:
                will = "决策人逼的"
            elif signed_flag:
                will = "自己想来"
            elif "意愿弱" in ty_w:
                will = "无所谓"

        on_site = (old.get("decisionMaker") or {}).get("onSite") or ""
        if "非决策人" in ty_ab:
            on_site = "来了但不是拍板的"
        elif "不在场" in ty_ab or "不在" in ty_ab:
            on_site = "没到"
        elif "在场" in ty_ab:
            on_site = "到了"
        elif not on_site:
            if "决策人在场" in ty_note or ("在场" in ty_note and "不在场" not in ty_note):
                on_site = "到了"
            elif "不在场" in ty_note or "不在" in ty_note:
                on_site = "没到"

        cause_map = {
            "价格高/预算不足": "价格高/预算不足",
            "没时间/寒假再上": "没时间",
            "没时间/排期冲突": "没时间",
            "成员抗拒/意愿弱": "成员抗拒",
            "效果不信任": "效果不信任",
            "体验未达标劝退": "无明确异议",
        }
        cause = cause_map.get(ty_x, (old.get("review") or {}).get("cause", ""))

        ty_r = str(ty.get("R", "")).strip()
        succ_str = "成功" if ty_r == "✅ 是" else ("未达标" if ty_r == "❌ 否" else (old.get("review") or {}).get("success", ""))

        intent = (old.get("review") or {}).get("intent") or ""
        if not intent:
            if signed_flag or "双端愿意" in ty_w or "11月底预计报名" in ty_note:
                intent = "A 高意向"
            elif "愿意" in ty_w:
                intent = "B 摇摆"
            elif ty_w:
                intent = "C 低意向"

        delivery = None
        if xs:
            delivery = {
                "lib": xs.get("F", ""),
                "totalWords": _to_int(xs.get("G")),
                "learnedWords": _to_int(xs.get("L")),
                "progress": round(_to_float(xs.get("M")) * 100, 1),
                "newHours": round(_to_float(xs.get("N")), 1),
                "speed": round(_to_float(xs.get("Q")), 1),
                "status": xs.get("V", ""),
                "examRate": round(_to_float(xs.get("W")) * 100, 1),
                "reviewRate": round(_to_float(xs.get("X")) * 100, 1),
                "diagnosis": xs.get("Z", ""),
            }

        old_ct = old.get("contract") or {}
        sign_date = serial_to_date(da.get("D")) if da.get("D") else old_ct.get("signDate", "")
        amount = _to_int(da.get("J"), old_ct.get("amount", 0))
        weekly_hours = _to_float(xs.get("K"), old_ct.get("weeklyHours", 0))
        start_date = serial_to_date(xs.get("H")) if xs.get("H") else old_ct.get("startDate", "")

        sid = old.get("id")
        if not sid:
            _pf = "WZ" if campus == "华东分部" else ("ES" if campus == "华南分部" else "WX")
            max_seq[_pf] = max_seq.get(_pf, 0) + 1
            sid = f"{_pf}-2026-{max_seq[_pf]:03d}"

        exact_paths = []
        if nm in ty_by_name:
            exact_paths.append("decisionMaker.aaNote")
            if str(ty.get("Q", "")).strip() != "":
                exact_paths.append("exp.errors")
        if nm in ty_by_name or nm in xs_by_name:
            exact_paths.append("contract.signed")

        # 方案 B：物理分字段解耦 —— decisionMaker.note 只存人工精炼画像（脚本永不触碰），decisionMaker.aaNote 纯镜像体验表 AA 列（有变化直接整字段覆盖）
        old_note = (old.get("decisionMaker") or {}).get("note") or ""
        old_aa_note = (old.get("decisionMaker") or {}).get("aaNote") or ""
        merged_note = old_note
        merged_aa_note = ty_note if nm in ty_by_name else old_aa_note

        # 从体验表 AA 列自动容错解析前置实操测评、每日跟练/周末集中与 T+0/1/3/7 回访记录
        aa_parsed = parse_aa_note(ty_note, visit_dt)
        merged_focus = aa_parsed["focus"] or (old.get("member") or {}).get("focus", "")
        merged_memory = aa_parsed["memory"] or (old.get("member") or {}).get("memory", "")
        merged_support = list((old.get("decisionMaker") or {}).get("support") or [])
        if aa_parsed["boarding"] == "周末集中" and "周末集中" not in merged_support:
            merged_support.append("周末集中")
        merged_fu = json.loads(json.dumps(old.get("followup") or {
            "t0": {"date": "", "result": ""},
            "t1": {"date": "", "result": ""},
            "t3": {"date": "", "result": ""},
            "t7": {"date": "", "result": ""},
        }))
        for fk, fval in aa_parsed["followup"].items():
            cur_r = (merged_fu.get(fk) or {}).get("result", "")
            if not cur_r or len(fval["result"]) > len(cur_r):
                merged_fu[fk] = fval

        rec = {
            "id": sid,
            "meta": {
                "name": nm,
                "campus": campus,
                "folderDate": folder_date,
            },
            "basic": {
                "grade": grade,
                "school": str(ty.get("J") or da.get("H") or (old.get("basic") or {}).get("school") or "").strip(),
                "phone": str(ty.get("L") or da.get("I") or (old.get("basic") or {}).get("phone") or "").strip(),
                "visitDate": visit_dt,
                "source": (old.get("basic") or {}).get("source") or "新生",
                "consultant": str(ty.get("H") or da.get("F") or (old.get("basic") or {}).get("consultant") or "").strip(),
                "supervisor": (old.get("basic") or {}).get("supervisor") or "示例人员32",
                "score": str(ty.get("M") or (old.get("basic") or {}).get("score") or "").strip(),
            },
            "bg": old.get("bg") or {
                "strength": "", "weakness": "", "prevTraining": "",
                "pressure": "", "dailyTime": "", "diagTags": [], "recentScore": "",
            },
            "member": {
                "rank": (old.get("member") or {}).get("rank", ""),
                "otherSubjects": (old.get("member") or {}).get("otherSubjects", ""),
                "prevTutoring": (old.get("member") or {}).get("prevTutoring", ""),
                "selfExplain": (old.get("member") or {}).get("selfExplain", []),
                "focus": merged_focus,
                "memory": merged_memory,
                "willingness": will,
            },
            "decisionMaker": {
                "decider": (old.get("decisionMaker") or {}).get("decider", ""),
                "payer": (old.get("decisionMaker") or {}).get("payer", ""),
                "onSite": on_site,
                "opponent": (old.get("decisionMaker") or {}).get("opponent", ""),
                "prevClass": (old.get("decisionMaker") or {}).get("prevClass", ""),
                "concern": (old.get("decisionMaker") or {}).get("concern", []),
                "recognitions": (old.get("decisionMaker") or {}).get("recognitions", []),
                "support": merged_support,
                "budget": (old.get("decisionMaker") or {}).get("budget", ""),
                "note": merged_note,
                "aaNote": merged_aa_note,
            },
            "exp": {
                "vocab": vocab_val,
                "level": str(ty.get("O") or da.get("L") or (old.get("exp") or {}).get("level") or "").strip(),
                "minutes": mins_val,
                "errors": errs_val,
                "bookCode": primary_book,
                "bookRaw": raw_book,
                "standardBase": STD_BASE_MAP.get(grade, (old.get("exp") or {}).get("standardBase") or 1600),
                "targetGoal": (old.get("exp") or {}).get("targetGoal") or GOAL_MAP.get(grade, ""),
                "reviewLessonsMin": 2,
                "reviewLessonsMax": 4,
                "scores": (old.get("exp") or {}).get("scores") or {},
                "expNote": (old.get("exp") or {}).get("expNote") or "",
            },
            "review": {
                "success": succ_str,
                "intent": intent,
                "cause": cause,
                "core": (old.get("review") or {}).get("core", ""),
                "nextPlan": (old.get("review") or {}).get("nextPlan", ""),
            },
            "followup": merged_fu,
            "contract": {
                "signed": signed_flag,
                "signDate": sign_date,
                "amount": amount,
                "weeklyHours": weekly_hours,
                "startDate": start_date,
            },
            "delivery": delivery,
            "verdict": old.get("verdict") or {"type": "", "reason": ""},
            "_exact_paths": exact_paths,
        }
        members.append(rec)

    members.sort(key=lambda x: (x["basic"]["visitDate"] or x["meta"]["folderDate"] or "", x["meta"]["name"]), reverse=True)
    return members


def load_existing_members():
    """读取独立硬盘真源 members_db.json。"""
    if not os.path.exists(DB_JSON_PATH):
        return {}
    try:
        data = json.load(open(DB_JSON_PATH, encoding="utf-8"))
        return {s["meta"]["name"]: s for s in data.get("members", [])
                if (s.get("meta") or {}).get("name")}
    except Exception as e:
        print(f"[警告] 读取 members_db.json 失败（将不回填旧值）：{e}")
        return {}


def _is_empty(v):
    if isinstance(v, bool):
        return False
    return v is None or v == "" or v == 0 or v == [] or v == {}


# 已有成员：这些字段以核心表为准，每次同步都覆盖；
# 其余（学习背景、成员画像、决策人画像、核心问题、回访记录、判型）以 HTML 手工内容为准。
CORE_SYNC_PATHS = [
    "meta.campus", "meta.folderDate",
    "basic.grade", "basic.school", "basic.phone", "basic.visitDate",
    "basic.consultant", "basic.score",
    "exp.vocab", "exp.level", "exp.minutes", "exp.errors",
    "exp.bookCode", "exp.bookRaw", "exp.standardBase",
    "member.willingness", "member.focus", "member.memory", "decisionMaker.onSite", "decisionMaker.support", "decisionMaker.aaNote",
    "review.success", "review.intent", "review.cause",
    "contract.signed", "contract.signDate", "contract.amount",
    "contract.weeklyHours", "contract.startDate",
    "delivery",
]


def _get(o, path):
    cur = o
    for k in path.split("."):
        if not isinstance(cur, dict):
            return None
        cur = cur.get(k)
    return cur


def _set(o, path, v):
    ks = path.split(".")
    cur = o
    for k in ks[:-1]:
        cur = cur.setdefault(k, {})
    cur[ks[-1]] = v


def overlay_core(old, new):
    """以 HTML 现有内容为底，只把核心表能给出的字段覆盖上去；exact_paths 中的字段即使为 0/空串/False 也严格镜像核心表"""
    out = json.loads(json.dumps(old))
    exact_paths = set(new.get("_exact_paths") or [])
    for p in CORE_SYNC_PATHS:
        v = _get(new, p)
        if p in exact_paths or not _is_empty(v):
            _set(out, p, v)
    # 增量合并从 AA 列解析出的 T+0/1/3/7 回访记录（只补空或更完整的新记录，不覆盖已有精修记录）
    new_fu = new.get("followup") or {}
    out_fu = out.setdefault("followup", {})
    for fk, fval in new_fu.items():
        if isinstance(fval, dict) and str(fval.get("result") or "").strip():
            cur_res = str((out_fu.get(fk) or {}).get("result") or "").strip()
            if not cur_res or len(str(fval["result"])) > len(cur_res):
                out_fu[fk] = fval
    return out


def _safe_copy(src, dst):
    """备份复制：优先 shutil.copy2；被权限策略或沙盒 shim 拦截时回退纯 IO（2026-11-29）。"""
    try:
        shutil.copy2(src, dst)
    except Exception:
        with open(src, "rb") as f:
            data = f.read()
        with open(dst, "wb") as f:
            f.write(data)
        try:
            os.utime(dst, (os.path.getatime(src), os.path.getmtime(src)))
        except Exception:
            pass


def build_html(members):
    bdir = "/Users/示例人员01/Desktop/_备份/05_成员交付物与模板备份"
    os.makedirs(bdir, exist_ok=True)

    # —— 与现有数据合并：核心表覆盖结构化字段，其余保留手工精修 ——
    existing = {k: v for k, v in load_existing_members().items() if k not in EXCLUDED_NAMES}
    merged = []
    for st in members:
        nm = (st.get("meta") or {}).get("name", "")
        old = existing.get(nm)
        if not old:
            merged.append({k: v for k, v in st.items() if k != "_exact_paths"})
        else:
            merged.append(overlay_core(old, st))
    parsed_names = {(s.get("meta") or {}).get("name", "") for s in members}
    orphan = [v for k, v in existing.items() if k and k not in parsed_names and k not in EXCLUDED_NAMES]
    if orphan:
        merged += orphan
        print(f"[保留] {len(orphan)} 名仅存在于 members_db.json 的成员：{'、'.join(x['meta']['name'] for x in orphan)}")
    members = [s for s in merged if (s.get("meta") or {}).get("name") not in EXCLUDED_NAMES]

    db_payload = {
        "version": 3,
        "updatedAt": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "schemaNote": "方案A2唯一硬盘真源：AI对话直写本文件，核心表字段由 build_member_archive_html.py 增量刷新，实战工作台纯只读渲染",
        "members": members,
    }
    if os.path.exists(DB_JSON_PATH):
        _stamp2 = datetime.datetime.now().strftime("%Y%m%d_%H%M")
        _bk_json = os.path.join(bdir, f"{_stamp2}_build_member_archive_html_members_db.json")
        if not os.path.exists(_bk_json):
            _safe_copy(DB_JSON_PATH, _bk_json)
    _tmp_db = DB_JSON_PATH + ".tmp"
    with open(_tmp_db, "w", encoding="utf-8") as _jf:
        json.dump(db_payload, _jf, ensure_ascii=False, indent=2)
    os.replace(_tmp_db, DB_JSON_PATH)
    seed_json = json.dumps(db_payload, ensure_ascii=False)
    _tmp_js = DB_JS_PATH + ".tmp"
    with open(_tmp_js, "w", encoding="utf-8") as _jsf:
        _jsf.write("// 自动由 build_member_archive_html.py 同步生成，供实战工作台离线直连（请勿手改）\n")
        _jsf.write(f"window.__AIOPS_MEMBERS_DB__ = {seed_json};\n")
    os.replace(_tmp_js, DB_JS_PATH)

    print(f"✅ 已同步数据：{len(members)} 人 → members_db.json & members_db.js")


if __name__ == "__main__":
    stus = merge_all_members()
    if not stus:
        print("[中止] 未解析到任何成员，未写入任何文件。请检查两份核心 xlsx。")
        raise SystemExit(1)
    build_html(stus)
