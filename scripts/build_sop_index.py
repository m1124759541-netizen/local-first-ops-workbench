#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
从《docs/sop/AI_Ops_SOP_Manual.docx》生成离线全文检索索引 sop_index.js
运行：python3 "_assets/_core/build_sop_index.py"
"""
import zipfile, xml.etree.ElementTree as ET, json, os, datetime

BASE_DIR = os.environ.get("SOP_BASE_DIR", os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))
DOCX_PATH = os.path.join(BASE_DIR, "docs/sop/AI_Ops_SOP_Manual.docx")
OUT_JS = os.path.join(BASE_DIR, "_assets/_core/sop_index.js")
NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

def extract_text(el):
    return "".join(t.text or "" for t in el.findall(".//w:t", NS)).strip()

def extract_table(tbl):
    rows_txt = []
    for tr in tbl.findall("./w:tr", NS):
        cells = []
        for tc in tr.findall("./w:tc", NS):
            ct = " ".join(extract_text(p) for p in tc.findall("./w:p", NS) if extract_text(p))
            if ct:
                cells.append(ct)
        if cells:
            rows_txt.append("｜".join(cells))
    return "\n".join(rows_txt)

def build():
    with zipfile.ZipFile(DOCX_PATH) as z:
        root = ET.fromstring(z.read("word/document.xml"))
    body = root.find("./w:body", NS)

    cur_part = ""
    cur_ch = "使用说明"
    cur_sec = ""
    cur_title = "总手册导读"
    cur_lines = []
    sections = []

    def flush():
        nonlocal cur_lines
        body_txt = "\n".join(cur_lines).strip()
        if body_txt:
            sections.append({
                "id": f"SOP-{len(sections)+1:03d}",
                "ch": cur_ch,
                "sec": cur_sec,
                "title": cur_title,
                "text": body_txt
            })
        cur_lines = []

    for child in list(body):
        tag = child.tag
        if tag == W + "p":
            txt = extract_text(child)
            if not txt:
                continue
            st = child.find("./w:pPr/w:pStyle", NS)
            sid = st.attrib.get(W + "val", "") if st is not None else ""
            if sid == "3":  # Heading 1 (Part)
                flush()
                cur_part = txt
                cur_ch = txt
                cur_sec = ""
                cur_title = txt
            elif sid == "4":  # Heading 2 (Chapter)
                flush()
                cur_ch = txt
                cur_sec = ""
                cur_title = txt
            elif sid == "5":  # Heading 3 (Section)
                flush()
                cur_sec = txt
                cur_title = txt
            elif sid == "6":  # Heading 4 (Subsection)
                flush()
                cur_title = txt
            else:
                cur_lines.append(txt)
        elif tag == W + "tbl":
            t_txt = extract_table(child)
            if t_txt:
                cur_lines.append(t_txt)
    flush()

    total_chars = sum(len(s["title"]) + len(s["text"]) for s in sections)
    mtime = datetime.datetime.fromtimestamp(os.path.getmtime(DOCX_PATH)).strftime("%Y-%m-%d %H:%M")
    payload = {
        "updatedAt": mtime,
        "source": "docs/sop/AI_Ops_SOP_Manual.docx",
        "totalChars": total_chars,
        "sectionCount": len(sections),
        "sections": sections
    }
    tmp = OUT_JS + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        f.write("// 自动由 build_sop_index.py 从《docs/sop/AI_Ops_SOP_Manual.docx》生成，供实战工作台离线全文检索\n")
        f.write("window.__AIOPS_SOP_INDEX__ = " + json.dumps(payload, ensure_ascii=False) + ";\n")
    os.replace(tmp, OUT_JS)
    print(f"✅ Built sop_index.js: {len(sections)} sections, {total_chars} chars, file={os.path.getsize(OUT_JS)/1024:.1f} KB")

if __name__ == "__main__":
    build()
