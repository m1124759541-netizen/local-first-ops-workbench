import atexit
import zipfile
import xml.etree.ElementTree as ET
import json
import os
import re
import shutil
import subprocess
import tempfile
import datetime
from collections import Counter, defaultdict

SOFFICE = "/Applications/LibreOffice.app/Contents/MacOS/soffice"

BASE_DIR = "${WORKSPACE_ROOT}"

P_TIYAN = os.path.join(BASE_DIR, "samples/体验测评记录表.xlsx")
P_XUESHENG = os.path.join(BASE_DIR, "samples/成员实训台账.xlsx")
P_ZHUJIAO = os.path.join(BASE_DIR, "samples/实训导师管理台账.xlsx")
P_ZHOUBAO = os.path.join(BASE_DIR, "samples/11月周度报告.xlsx")
P_ZHOUBAO_12 = os.path.join(BASE_DIR, "samples/12月周度报告.xlsx")
P_MEMBERS_DB = os.path.join(BASE_DIR, "_assets/_core/members_db.json")

NS = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _resolve_sheet_xml_path(z, sheet_ref):
    """按工作表名称（推荐）或 1-based 标签顺位解析 workbook.xml + rels，避免物理 sheetN.xml 错位。"""
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = {
        r.attrib["Id"]: r.attrib["Target"]
        for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    }
    sheets = wb.findall(".//s:sheet", NS)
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


def read_sheet_rows(xlsx_path, sheet_ref):
    with zipfile.ZipFile(xlsx_path, "r") as z:
        ss = []
        if "xl/sharedStrings.xml" in z.namelist():
            ss_root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            ss = ["".join(t.text or "" for t in si.findall(".//s:t", NS)) for si in ss_root.findall("s:si", NS)]
        sxml = ET.fromstring(z.read(_resolve_sheet_xml_path(z, sheet_ref)))
        rows = {}
        for row in sxml.findall(".//s:row", NS):
            r_num = int(row.attrib.get("r"))
            rmap = {}
            for c in row.findall("s:c", NS):
                ref = c.attrib["r"]
                col = "".join(ch for ch in ref if ch.isalpha())
                t = c.attrib.get("t", "")
                v = c.find("s:v", NS)
                is_el = c.find("s:is", NS)
                val = ""
                if v is not None and v.text is not None:
                    val = v.text
                    if t == "s" and val.isdigit():
                        val = ss[int(val)]
                elif is_el is not None:
                    val = "".join(tn.text or "" for tn in is_el.findall(".//s:t", NS))
                rmap[col] = val
            rows[r_num] = rmap
        return rows


def to_float(v, default=0.0):
    try:
        return float(v)
    except Exception:
        return default


def _cell(rows, r, c):
    v = rows.get(r, {}).get(c, "")
    return "" if v is None else str(v).strip()


_TEMP_RECALC_DIRS = []
_RECALC_CACHE = {}


@atexit.register
def _cleanup_recalc_dirs():
    for d in _TEMP_RECALC_DIRS:
        shutil.rmtree(d, ignore_errors=True)


def _recalc_copy(path):
    """用 LibreOffice 无头重算一份临时副本并返回其路径，原件保持不动（同路径单次运行复用缓存）。"""
    key = os.path.abspath(path)
    if key in _RECALC_CACHE:
        return _RECALC_CACHE[key]
    if not os.path.exists(SOFFICE):
        return None
    tmp = tempfile.mkdtemp(prefix="wb_recalc_")
    _TEMP_RECALC_DIRS.append(tmp)
    src = os.path.join(tmp, os.path.basename(path))
    shutil.copy2(path, src)
    out = os.path.join(tmp, "out")
    prof = os.path.join(tmp, "lo_profile")
    try:
        subprocess.run(
            [SOFFICE, f"-env:UserInstallation=file://{prof}", "--headless", "--norestore",
             "--calc", "--convert-to", "xlsx", "--outdir", out, src],
            capture_output=True, timeout=60,
        )
    except Exception as exc:
        print("⚠ 重算失败：%s" % exc)
        return None
    res = os.path.join(out, os.path.basename(path))
    _RECALC_CACHE[key] = res if os.path.exists(res) else None
    return _RECALC_CACHE[key]


def build_raw_data():
    # 1. 体验测评记录表
    ty_s1 = read_sheet_rows(P_TIYAN, "体验与跟单中枢")
    ty_s3 = read_sheet_rows(P_TIYAN, "邀约人战绩榜与跟单池")

    # R 列（SOP体验成功）是公式，openpyxl 保存后缓存为空 → 先重算再读，
    # 否则成功率会被静工作流实操成 0（与 2026-11-19 营收归零同源）。
    if not any(str(v.get("R", "")).strip() for r, v in ty_s1.items() if r >= 7):
        alt = _recalc_copy(P_TIYAN)
        if alt:
            ty_s1 = read_sheet_rows(alt, "体验与跟单中枢")
            ty_s3 = read_sheet_rows(alt, "邀约人战绩榜与跟单池")
            print("↻ 体验表公式缓存为空，已用 LibreOffice 重算副本取数（原件未动）")

    ty_records = []
    external_names = set()
    for r in sorted(k for k in ty_s1 if k >= 7):
        row = ty_s1.get(r, {})
        name = row.get("F", "").strip()
        if not name or "合计" in name:
            continue
        # 外校支援（南区 / 北区 等）只做跟单与建档，不进任何体验统计口径
        # （规范基准「成员类型 · 外校支援」）；AE 列缺失的旧表不筛。
        if row.get("AE", "").strip() == "外校支援":
            external_names.add(name)
            continue
        ty_records.append(row)

    def calc_ty_stats(recs):
        appts = len(recs)
        visited = sum(1 for x in recs if x.get("R") != "📅 待体验")
        succ = sum(1 for x in recs if x.get("R") == "✅ 是")
        signed = sum(1 for x in recs if x.get("V") == "是")
        return {
            "appointments": appts,
            "visited": visited,
            "success": succ,
            "signed": signed,
            "success_rate": round(succ / visited * 100, 1) if visited else 0.0,
            "sign_rate": round(signed / succ * 100, 1) if succ else 0.0,
            "visit_conversion": round(signed / visited * 100, 1) if visited else 0.0,
        }

    st_all = calc_ty_stats(ty_records)
    st_wz = calc_ty_stats([x for x in ty_records if x.get("B") == "华东分部"])
    st_24 = calc_ty_stats([x for x in ty_records if x.get("B") == "华南分部"])

    # Monthly trends（11 月为已封存定稿月：优先读缓存，缓存为空直接用定稿快照，不再唤起 LibreOffice 死等）
    zb_s1 = read_sheet_rows(P_ZHOUBAO, 1) if os.path.exists(P_ZHOUBAO) else {}
    nov_rev_wz = to_float(_cell(zb_s1, 9, "H"))
    nov_rev_24 = to_float(_cell(zb_s1, 10, "H"))
    nov_rev = nov_rev_wz + nov_rev_24
    nov_cost = to_float(_cell(zb_s1, 13, "H"))
    nov_cost_wz = to_float(_cell(zb_s1, 11, "H"))
    nov_cost_24 = to_float(_cell(zb_s1, 12, "H"))
    if nov_rev == 0.0 and nov_cost == 0.0:
        nov_rev_wz, nov_rev_24, nov_rev = 25205.0, 0.0, 25205.0
        nov_cost_wz, nov_cost_24, nov_cost = 16000.79, 8668.12, 24668.92

    # 8~10月为已封存历史月定稿快照（出自《9月周度报告.xlsx》《10月周度报告.xlsx》），11/12月取自周度报告
    dec_rev, dec_cost = 0.0, 0.0
    if os.path.exists(P_ZHOUBAO_12):
        zb12_s1 = read_sheet_rows(P_ZHOUBAO_12, 1)
        if any(not _cell(zb12_s1, r, "H") for r in (9, 10, 13)):
            alt12 = _recalc_copy(P_ZHOUBAO_12)
            if alt12:
                zb12_s1 = read_sheet_rows(alt12, 1)
        dec_rev = to_float(_cell(zb12_s1, 9, "H")) + to_float(_cell(zb12_s1, 10, "H"))
        dec_cost = to_float(_cell(zb12_s1, 13, "H"))

    months_cfg = [
        ("2026-08", "2026-08", 11730, 0),
        ("2026-09", "2026-09", 6630, 0),
        ("2026-10", "2026-10", 30395, 19251.25),
        ("2026-11", "2026-11", nov_rev, round(nov_cost, 2)),
        ("2026-12", "2026-12(进行中)", dec_rev, round(dec_cost, 2)),
    ]
    def infer_sign_ym(rec):
        aa = str(rec.get("AA", ""))
        # 从备注 AA 列识别跨月缴费/成交日期（如 "T1：12/1 已缴纳60%定金"）
        m = re.search(r"(1[0-2]|0?[1-9])[/\-月](\d{1,2})\s*(?:日|号)?\s*(?:已|补)?(?:缴|交|付|签|报)", aa)
        if m:
            mon = int(m.group(1))
            d_ym = rec.get("D", "")
            yr = d_ym[:4] if len(d_ym) >= 4 else "2026"
            return f"{yr}-{mon:02d}"
        return rec.get("D", "")

    monthly_trends = []
    for ym, label, rev, cost in months_cfg:
        m_recs = [x for x in ty_records if x.get("D") == ym]
        ms = calc_ty_stats(m_recs)
        cohort_signed = ms["signed"]
        cash_signed = sum(
            1 for x in ty_records
            if x.get("V") == "是" and infer_sign_ym(x) == ym
        )
        cross_in = sum(
            1 for x in ty_records
            if x.get("V") == "是" and x.get("D") != ym and infer_sign_ym(x) == ym
        )
        monthly_trends.append({
            "month": label,
            "visited": ms["visited"],
            "success": ms["success"],
            "signed": cash_signed,
            "cohort_signed": cohort_signed,
            "cash_signed": cash_signed,
            "cross_in": cross_in,
            "success_rate": ms["success_rate"] if ms["visited"] else None,
            "sign_rate": round(cohort_signed / ms["success"] * 100, 1) if ms["success"] else None,
            "revenue": round(rev),
            "cost": cost,
        })

    # 2. 成员实训台账（提前读取，供 dept_matrix 动态汇总《成员档案与成绩库》实付金额及后续在读/复盘统计）
    xs_s1 = read_sheet_rows(P_XUESHENG, "成员交付台账")
    xs_s3 = read_sheet_rows(P_XUESHENG, "复盘追踪")
    xs_s5 = read_sheet_rows(P_XUESHENG, "成员档案与成绩库")

    # 在读表的「工期状态」等列是公式，openpyxl 保存后缓存为空 → 先重算再读，
    # 否则 8 名成员会被读成「无状态」，在读人数与结课人数直接算错。
    if (
        any(xs_s1.get(r, {}).get("C") and not xs_s1.get(r, {}).get("V") for r in range(7, 15))
        or not xs_s3.get(7, {}).get("B")
        or (any(xs_s5.get(r, {}).get("J") for r in range(6, 20)) and not xs_s5.get(6, {}).get("C"))
    ):
        alt = _recalc_copy(P_XUESHENG)
        if alt:
            print("↻ 上课表公式缓存为空，已用 LibreOffice 重算副本取数（原件未动）")
            xs_s1 = read_sheet_rows(alt, "成员交付台账")
            xs_s3 = read_sheet_rows(alt, "复盘追踪")
            xs_s5 = read_sheet_rows(alt, "成员档案与成绩库")

    # Dept matrix（按《成员档案与成绩库》分部 × 招生部门动态汇总实付金额）
    dept_rev = defaultdict(float)
    for r in sorted(k for k in xs_s5 if k >= 6):
        row = xs_s5.get(r, {})
        if not row.get("C", "").strip() or "合计" in row.get("C", ""):
            continue
        cp_k = row.get("B", "").strip()
        dp_k = row.get("E", "").strip()
        amt = to_float(row.get("J", 0))
        if cp_k and dp_k and amt > 0:
            dept_rev[(cp_k, dp_k)] += amt

    dept_matrix = []
    for campus, dept in [
        ("华东分部", "班主任部"),
        ("华东分部", "咨询部"),
        ("华南分部", "班主任部"),
        ("华南分部", "咨询部"),
    ]:
        role = dept.replace("部", "")
        sub = [x for x in ty_records if x.get("B") == campus and x.get("I") == role]
        ds = calc_ty_stats(sub)
        dept_matrix.append({
            "campus": campus,
            "dept": dept,
            "visited": ds["visited"],
            "success": ds["success"],
            "success_rate": ds["success_rate"],
            "signed": ds["signed"],
            "sign_rate": ds["sign_rate"],
            "revenue": round(dept_rev.get((campus, dept), 0.0)),
        })

    # Loss reasons
    non_signed = [x for x in ty_records if x.get("V") != "是"]
    reason_groups = defaultdict(list)
    for x in non_signed:
        r_key = x.get("X", "") or "待跟进转化(刚体验)"
        reason_groups[r_key].append(x.get("F", ""))

    reason_meta = [
        ("价格高/预算不足", "#EF4444", "推课程包拆分首付或寒假班连报"),
        ("成员抗拒/意愿弱", "#8B5CF6", "同校提分喜报破冰，心理卸压"),
        ("没时间/寒假再上", "#F59E0B", "锁入寒假高潜池，12月抢跑锁位"),
        ("效果不信任", "#3B82F6", "邀约观摩老生结课抽测仪式"),
        ("没时间/排期冲突", "#10B981", "沟通知识单元赢未消耗课时转课"),
        ("体验未达标劝退", "#6B7280", "主动劝退或留档观察保口碑"),
    ]
    loss_reasons = []
    total_ns = len(non_signed) or 1
    for r_key, color, strat in reason_meta:
        stus = reason_groups.get(r_key, [])
        if not stus:
            continue
        loss_reasons.append({
            "reason": r_key,
            "count": len(stus),
            "ratio": round(len(stus) / total_ns * 100, 1),
            "color": color,
            "members": "、".join(stus[:6]) + ("等" if len(stus) > 6 else ""),
            "strategy": strat,
        })

    # Leaderboard (from Sheet 3)
    leaderboard = []
    for r in sorted(k for k in ty_s3 if k >= 6):
        row = ty_s3.get(r, {})
        tname = row.get("B", "").strip()
        if not tname or "合计" in tname:
            continue
        vis = int(to_float(row.get("E", 0)))
        succ = int(to_float(row.get("F", 0)))
        sign = int(to_float(row.get("G", 0)))
        rate = round(to_float(row.get("H", 0)) * 100, 1)
        leaderboard.append({
            "rank": int(to_float(row.get("A", r - 5))),
            "name": tname,
            "campus": row.get("C", ""),
            "role": row.get("D", ""),
            "visited": vis,
            "success": succ,
            "signed": sign,
            "rate": rate,
        })

    # Followups (from Sheet 3 right table)
    followups = []
    for r in sorted(k for k in ty_s3 if k >= 6):
        row = ty_s3.get(r, {})
        sname = row.get("J", "").strip()
        if not sname or "合计" in sname:
            continue
        followups.append({
            "name": sname,
            "campus_grade": row.get("K", ""),
            "date": row.get("L", "")[5:] if row.get("L", "").startswith("2026-") else row.get("L", ""),
            "inviter": row.get("M", ""),
            "priority": row.get("N", ""),
            "lib_perf": row.get("O", ""),
            "action": row.get("P", ""),
        })

    # 成员实训台账成员交付台账解析（xs_s1/xs_s3 已在上方按表名读取并重算）

    members = []
    for r in sorted(k for k in xs_s1 if k >= 7):
        row = xs_s1.get(r, {})
        sname = row.get("C", "").strip()
        if not sname or "合计" in sname:
            continue
        v_stat = row.get("V", "")
        if "延期" in v_stat:
            stag = "warning"
        elif "待结课" in v_stat:
            stag = "warning"
        elif "介入" in row.get("Z", ""):
            stag = "attention"
        else:
            stag = "success"
        members.append({
            "name": sname,
            "campus": row.get("B", ""),
            "grade": row.get("D", ""),
            "board": row.get("E", ""),
            "lib": row.get("F", ""),
            "total_words": int(to_float(row.get("G", 0))),
            "learned_words": int(to_float(row.get("L", 0))),
            "progress": round(to_float(row.get("M", 0)) * 100, 1),
            "new_hours": round(to_float(row.get("N", 0)), 1),
            "review_hours": round(to_float(row.get("O", 0)), 1),
            "speed": round(to_float(row.get("Q", 0)), 1),
            "rem_hours": round(to_float(row.get("S", 0)), 1),
            "rem_review": round(to_float(row.get("T", 0)), 1),
            "exam_rate": round(to_float(row.get("W", 0)) * 100, 1),
            "review_rate": round(to_float(row.get("X", 0)) * 100, 1),
            "weekly_daka": round(to_float(row.get("Y", 0)), 1),
            "status": v_stat,
            "status_tag": stag,
            "diagnosis": row.get("Z", ""),
        })

    active_members = sum(1 for s in members if "已结课" not in s["status"])
    graduated_members = sum(1 for s in members if "已结课" in s["status"])
    avg_progress = round(sum(s["progress"] for s in members) / len(members), 1) if members else 0.0
    total_new_h = round(sum(s["new_hours"] for s in members), 1)
    total_rev_h = round(sum(s["review_hours"] for s in members), 1)
    avg_speed = round(sum(s["speed"] for s in members) / len(members), 1) if members else 0.0

    # Daily punch-in 11-01 .. 11-30 (auto-detect active rows up to 合计行)
    daka_tot_row = next(
        (r for r in sorted(k for k in xs_s3 if k >= 7)
         if "合计" in str(xs_s3.get(r, {}).get("A", ""))),
        32,
    )
    daka_rows = [r for r in range(7, daka_tot_row) if xs_s3.get(r, {}).get("B", "").strip()]

    day_cols = ["N","O","P","Q","R","S","T","U","V","W","X","Y","Z","AA","AB","AC","AD","AE","AF","AG","AH","AI","AJ","AK","AL","AM","AN","AO","AP","AQ","AR"]
    daka_title = str(xs_s3.get(1, {}).get("A", ""))
    daka_month = "12" if "12月" in daka_title else "11"
    daka_days = []
    for idx, col in enumerate(day_cols, 1):
        due, done, accs = 0, 0, []
        for r in daka_rows:
            v = xs_s3.get(r, {}).get(col, "")
            if v == "✗":
                due += 1
            elif v not in ("", "—"):
                try:
                    fv = float(v)
                    due += 1
                    done += 1
                    accs.append(fv * 100)
                except Exception:
                    pass
        if due > 0:
            daka_days.append({
                "day": f"{daka_month}-{idx:02d}",
                "due": due,
                "total": done,
                "rate": round(done / due * 100, 1),
                "acc": round(sum(accs) / len(accs), 1) if accs else 0.0,
            })

    review_members = []
    for r in daka_rows:
        row = xs_s3.get(r, {})
        sname = row.get("B", "").strip()
        if not sname:
            continue
        due = int(to_float(row.get("G", 0)))
        done = int(to_float(row.get("H", 0)))
        rate = round(to_float(row.get("I", 0)) * 100, 1)
        acc = round(to_float(row.get("K", 0)) * 100, 1)
        mins = row.get("L", "")
        review_members.append({
            "name": sname,
            "campus": row.get("C", ""),
            "type": "周末集中生" if row.get("D") == "周末集中" else "每日跟练",
            "due": due,
            "done": done,
            "rate": rate,
            "acc": acc,
            "time": f"{to_float(mins):.1f}分" if mins else "—",
            "sop": row.get("M", ""),
        })

    daka_rate_nov = round(to_float(xs_s3.get(daka_tot_row, {}).get("I", 0)) * 100, 1)
    avg_acc_nov = round(to_float(xs_s3.get(daka_tot_row, {}).get("K", 0)) * 100, 1)

    # 3. 实训导师管理台账与实训导师结算表（核心两表架构：同簿直读《成员实训台账》，向后兼容旧版独立表）
    zj_s1 = read_sheet_rows(P_XUESHENG, "实训导师管理台账")
    zj_s3 = read_sheet_rows(P_XUESHENG, "实训导师结算表")
    zj_src_path = P_XUESHENG
    zj_s1_name = "实训导师管理台账"
    zj_s3_name = "实训导师结算表"
    if not zj_s1 or not zj_s3:
        zj_src_path = P_ZHUJIAO
        zj_s1_name = "实训教练档案与排班库"
        zj_s3_name = "实训教练课时与工资核算"
        zj_s1 = read_sheet_rows(P_ZHUJIAO, zj_s1_name)
        zj_s3 = read_sheet_rows(P_ZHUJIAO, zj_s3_name)
    if any(zj_s3.get(r, {}).get("B") and zj_s3.get(r, {}).get("H", "") == "" for r in range(6, 35)):
        alt_zj = _recalc_copy(zj_src_path)
        if alt_zj:
            print("↻ 实训教练核算公式缓存为空，已用 LibreOffice 重算副本取数（原件未动）")
            zj_s1 = read_sheet_rows(alt_zj, zj_s1_name)
            zj_s3 = read_sheet_rows(alt_zj, zj_s3_name)

    ta_sec = None
    ta_sess_by_m = {"12": 0, "11": 0, "10": 0}
    ta_agg_by_m = {
        "12": defaultdict(lambda: [0.0, 0.0]),
        "11": defaultdict(lambda: [0.0, 0.0]),
        "10": defaultdict(lambda: [0.0, 0.0]),
    }
    for r in sorted(zj_s3):
        row = zj_s3[r]
        ca = row.get("A", "").strip()
        cb = row.get("B", "").strip()
        if any(k in ca for k in ("一、", "二、", "三、")):
            if "12" in ca:
                ta_sec = "12"
            elif "11" in ca:
                ta_sec = "11"
            elif "10" in ca:
                ta_sec = "10"
            else:
                ta_sec = None
            continue
        if not ta_sec:
            continue
        if any(k in ca for k in ("合计", "汇总", "总额")):
            ta_sec = None
            continue
        if not cb or cb == "实训教练姓名" or "历史" in cb:
            continue
        ta_sess_by_m[ta_sec] += int(to_float(row.get("F", 0)))
        ta_agg_by_m[ta_sec][cb][0] += to_float(row.get("G", 0))
        ta_agg_by_m[ta_sec][cb][1] += to_float(row.get("H", 0))

    ta_hours_map_nov = {k: (round(v[0], 1), round(v[1], 1)) for k, v in ta_agg_by_m["11"].items()}
    ta_hours_map_dec = {k: (round(v[0], 1), round(v[1], 1)) for k, v in ta_agg_by_m["12"].items()}

    tas = []
    ta_biz_rows = []
    for r in sorted(k for k in zj_s1 if k >= 7):
        row = zj_s1.get(r, {})
        ca = row.get("A", "").strip()
        if ca.startswith("二、"):
            break
        tname = row.get("B", "").strip()
        if not tname or "合计" in tname or tname == "负责主讲导师":
            continue
        ta_biz_rows.append(row)
        role = row.get("C", "")
        if "停用" in role:
            continue
        nov_h, nov_sal = ta_hours_map_nov.get(tname, (0.0, 0.0))
        dec_h, dec_sal = ta_hours_map_dec.get(tname, (0.0, 0.0))
        tas.append({
            "name": tname,
            "role": role,
            "campus": row.get("D", ""),
            "oct_h": nov_h,       # 主展示月切换为 11 月已定稿工时（保持前端兼容键）
            "salary": nov_sal,
            "dec_h": dec_h,
            "dec_salary": dec_sal,
            "words": row.get("H", ""),
            "seven_step": row.get("K", ""),
            "volume": row.get("L", ""),
            "cert": f"{row.get('M', '')}/{row.get('N', '')}",
        })

    ta_hours_oct = round(sum(t["oct_h"] for t in tas), 1)
    ta_cost_oct = round(sum(t["salary"] for t in tas), 1)
    ta_sess_nov = ta_sess_by_m["11"]
    ta_sess_dec = ta_sess_by_m["12"]
    ta_hours_dec = round(sum(v[0] for v in ta_agg_by_m["12"].values()), 1)
    ta_cost_dec = round(sum(v[1] for v in ta_agg_by_m["12"].values()), 1)

    # 动态统计招培总数（精确匹配导师="示例人员32"，不含示例人员32本人及历史遗留）、通关率(已结训6/6=100%)、留存率(6/7=85.7%)
    ta_trained_rows = [
        row for row in ta_biz_rows
        if row.get("E", "").strip() == "示例人员32"
    ]
    ta_count = len(ta_trained_rows)
    ta_finished_rows = [row for row in ta_trained_rows if "新锐" not in row.get("C", "")]
    ta_pass_cnt = sum(1 for row in ta_finished_rows if row.get("M", "").strip() == "是")
    ta_ret_cnt = sum(1 for row in ta_trained_rows if "停用" not in row.get("C", ""))
    ta_pass_rate = round(ta_pass_cnt / len(ta_finished_rows) * 100, 1) if ta_finished_rows else 0.0
    ta_ret_rate = round(ta_ret_cnt / ta_count * 100, 1) if ta_count else 0.0
    ta_active = sum(
        1 for row in ta_biz_rows
        if any(k in row.get("C", "") for k in ("主力", "新锐", "主讲导师"))
        and not any(k in zj_s1.get(r, {}).get("C", "") for k in ("停用", "跨校", "支援"))
    )
    ta_cross = sum(
        1 for r in range(7, 25)
        if zj_s1.get(r, {}).get("B", "").strip()
        and "本组招培" in zj_s1.get(r, {}).get("C", "")
    )

    # Campus punch rates（与《复盘追踪》合计行同口径：剔除「已结课（不考核）」成员）
    def campus_daka(cp):
        sub = [d for d in review_members if d["campus"] == cp and "已结课" not in d.get("sop", "")]
        sdue = sum(d["due"] for d in sub) or 1
        sdone = sum(d["done"] for d in sub)
        accs = [d["acc"] for d in sub if d["acc"] > 0]
        return round(sdone / sdue * 100, 1), round(sum(accs) / len(accs), 1) if accs else 0.0

    wz_dr, wz_da = campus_daka("华东分部")
    c24_dr, c24_da = campus_daka("华南分部")

    # 4. 自设过程健康度指标（4 项 · 2026-12-02 收编）
    ty_hdr = ty_s1.get(6, {})
    decision_maker_col = next((k for k, v in ty_hdr.items() if "决策人" in v and "到场" in v), "AB")
    xs_name_set = {s["name"] for s in members}

    db_stus = []
    if os.path.exists(P_MEMBERS_DB):
        try:
            with open(P_MEMBERS_DB, "r", encoding="utf-8") as f:
                db_stus = json.load(f).get("members", [])
        except Exception:
            db_stus = []

    fu_date_re = re.compile(r"^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|^\d{1,2}[-/.月]\d{1,2}")
    fu_placeholders = {"回访方式", "是否需要下一阶段回访", "待回访", "未回访", "无", "—", ""}

    def _is_valid_fu(fu):
        if not isinstance(fu, dict):
            return False
        d = (fu.get("date") or "").strip()
        r = (fu.get("result") or "").strip()
        if d in fu_placeholders and r in fu_placeholders:
            return False
        if r.startswith("【交接期跳过】") or r.startswith("跳过"):
            return False
        return bool(fu_date_re.search(d)) or (r not in fu_placeholders and len(r) >= 4)

    def calc_custom_metrics(cp):
        sub_ty = ty_records if cp == "all" else [r for r in ty_records if r.get("B") == cp]
        visited_recs = [r for r in sub_ty if r.get("R") != "📅 待体验"]
        v_tot = len(visited_recs)
        decider_cnt = sum(1 for r in visited_recs if "在场(决策人)" in r.get(decision_maker_col, ""))
        non_decider_cnt = sum(1 for r in visited_recs if "非决策人" in r.get(decision_maker_col, ""))
        absent_cnt = sum(1 for r in visited_recs if "不在场" in r.get(decision_maker_col, ""))

        sub_db = (
            [s for s in db_stus
             if (s.get("meta") or {}).get("name") not in external_names
             and (s.get("meta") or {}).get("campus") in ("华东分部", "华南分部")]
            if cp == "all"
            else [s for s in db_stus
                  if (s.get("meta") or {}).get("name") not in external_names
                  and (s.get("meta") or {}).get("campus") == cp]
        )
        uns_db = [s for s in sub_db if (s.get("basic") or {}).get("visitDate") and not (s.get("contract") or {}).get("signed")]
        u_tot = len(uns_db)
        t1_done = sum(1 for s in uns_db if _is_valid_fu((s.get("followup") or {}).get("t1")))
        t3_done = sum(1 for s in uns_db if _is_valid_fu((s.get("followup") or {}).get("t3")))
        t7_done = sum(1 for s in uns_db if _is_valid_fu((s.get("followup") or {}).get("t7")))

        signed_recs = [r for r in visited_recs if r.get("V") == "是"]
        s_tot = len(signed_recs)
        converted_cnt = sum(1 for r in signed_recs if r.get("F", "").strip() in xs_name_set)
        pending_names = [r.get("F", "").strip() for r in signed_recs if r.get("F", "").strip() not in xs_name_set]

        sub_xs = members if cp == "all" else [s for s in members if s["campus"] == cp]
        xs_tot = len(sub_xs)
        backlog_names = [s["name"] for s in sub_xs if s["progress"] >= 100.0 and "待结课" in s["status"]]

        return {
            "decider_present": {
                "count": decider_cnt,
                "total": v_tot,
                "rate": round(decider_cnt / v_tot * 100, 1) if v_tot else 0.0,
                "non_decider": non_decider_cnt,
                "absent": absent_cnt,
            },
            "followup_ladder": {
                "unsigned": u_tot,
                "t1_done": t1_done,
                "t1_rate": round(t1_done / u_tot * 100, 1) if u_tot else 0.0,
                "t3_done": t3_done,
                "t3_rate": round(t3_done / u_tot * 100, 1) if u_tot else 0.0,
                "t7_done": t7_done,
                "t7_rate": round(t7_done / u_tot * 100, 1) if u_tot else 0.0,
            },
            "deposit_conversion": {
                "converted": converted_cnt,
                "signed": s_tot,
                "rate": round(converted_cnt / s_tot * 100, 1) if s_tot else 0.0,
                "pending_count": len(pending_names),
                "pending_names": pending_names,
            },
            "full_word_backlog": {
                "backlog_count": len(backlog_names),
                "pool_total": xs_tot,
                "rate": round(len(backlog_names) / xs_tot * 100, 1) if xs_tot else 0.0,
                "backlog_names": backlog_names,
            },
        }

    cm_all = calc_custom_metrics("all")
    cm_wz = calc_custom_metrics("华东分部")
    cm_24 = calc_custom_metrics("华南分部")

    raw_data = {
        "updated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "daka_month": daka_month,
        "campuses": ["全部分部", "华东分部", "华南分部"],
        "summary": {
            "all": {
                **st_all,
                "custom_metrics": cm_all,
                "revenue_oct": 30395,
                "cost_oct": 19251.25,
                "cost_ratio": 63.3,
                "revenue_nov": round(nov_rev),
                "cost_nov": round(nov_cost, 2),
                "revenue_dec": round(dec_rev),
                "cost_dec": round(dec_cost, 2),
                "active_members": active_members,
                "graduated": graduated_members,
                "total_members": len(members),
                "avg_progress": avg_progress,
                "total_new_h": total_new_h,
                "total_rev_h": total_rev_h,
                "avg_speed": avg_speed,
                "daka_rate_nov": daka_rate_nov,
                "avg_accuracy_nov": avg_acc_nov,
                "ta_count": ta_count,
                "ta_pass_rate": ta_pass_rate,
                "ta_ret_rate": ta_ret_rate,
                "ta_active": ta_active,
                "ta_cross": ta_cross,
                "ta_sess_nov": ta_sess_nov,
                "ta_hours_oct": ta_hours_oct,
                "ta_cost_oct": ta_cost_oct,
                "ta_sess_dec": ta_sess_dec,
                "ta_hours_dec": ta_hours_dec,
                "ta_cost_dec": ta_cost_dec,
            },
            "华东分部": {
                **st_wz,
                "custom_metrics": cm_wz,
                "revenue_oct": 14985,
                "cost_oct": 9731.87,
                "cost_ratio": 64.9,
                "revenue_nov": round(nov_rev_wz),
                "cost_nov": round(nov_cost_wz, 2),
                "active_members": sum(1 for s in members if s["campus"] == "华东分部" and "已结课" not in s["status"]),
                "graduated": sum(1 for s in members if s["campus"] == "华东分部" and "已结课" in s["status"]),
                "daka_rate_nov": wz_dr,
                "avg_accuracy_nov": wz_da,
            },
            "华南分部": {
                **st_24,
                "custom_metrics": cm_24,
                "revenue_oct": 15410,
                "cost_oct": 9519.38,
                "cost_ratio": 61.8,
                "revenue_nov": round(nov_rev_24),
                "cost_nov": round(nov_cost_24, 2),
                "active_members": sum(1 for s in members if s["campus"] == "华南分部" and "已结课" not in s["status"]),
                "graduated": sum(1 for s in members if s["campus"] == "华南分部" and "已结课" in s["status"]),
                "daka_rate_nov": c24_dr,
                "avg_accuracy_nov": c24_da,
            },
        },
        "monthly_trends": monthly_trends,
        "dept_matrix": dept_matrix,
        "loss_reasons": loss_reasons,
        "members": members,
        "leaderboard": leaderboard,
        "followups": followups,
        "tas": tas,
        "daka_days": daka_days,
        "review_members": review_members,
    }
    return raw_data


DASH_JSON = os.path.join(BASE_DIR, "_assets/_core/dashboard_data.json")
DASH_JS = os.path.join(BASE_DIR, "_assets/_core/dashboard_data.js")


def sync_html():
    data = build_raw_data()

    # 1. 原子写入唯一经营大盘 JSON 真源
    tmp_json = DASH_JSON + ".tmp"
    with open(tmp_json, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp_json, DASH_JSON)

    # 2. 原子写入工作台离线直连 JS 桥接
    compact = json.dumps(data, ensure_ascii=False)
    tmp_js = DASH_JS + ".tmp"
    with open(tmp_js, "w", encoding="utf-8") as f:
        f.write("// 自动由 sync_dashboard.py 同步生成，供实战工作台经营大盘离线直连（请勿手改）\n")
        f.write(f"window.__AIOPS_DASHBOARD__ = {compact};\n")
    os.replace(tmp_js, DASH_JS)

    print(
        f"✅ Synced dashboard_data.json & dashboard_data.js at {data['updated_at']}: "
        f"visited={data['summary']['all']['visited']}, signed={data['summary']['all']['signed']}, "
        f"members={data['summary']['all']['total_members']}, daka_days={len(data['daka_days'])}"
    )


if __name__ == "__main__":
    sync_html()
