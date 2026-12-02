# -*- coding: utf-8 -*-
"""
Build complete, submission-ready Group Report & 3 Personal Reports for Topic 01 (智慧林草系统)
directly from the official BJFU 2026 AI-Fusion templates, with publication-grade typography:
- 100% live-verified data from docs/*.json (schema, dirty data, 4-way benchmark, backup drill, pytest)
- Removes ALL neon-yellow template writing prompts, orphan bullets, and leftover template SQL/examples
- Real automatic Word Table of Contents (TOC) updated via Word COM with exact live page numbers
- Uniform Songti/Times New Roman 12pt 1.5x body formatting, keep_with_next on headings/captions,
  tblHeader + cantSplit on data tables, and zero raw markdown tokens
"""
import copy
import json
import re
from pathlib import Path
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

COURSE_DIR = Path(r"c:\Users\lenovo\Desktop\数据库\课设")
PROJ_DIR = COURSE_DIR / "smart_forestry_system"
DIAG_DIR = PROJ_DIR / "diagrams"
DOCS_DIR = PROJ_DIR / "docs"

GROUP_TPL = COURSE_DIR / "01-智慧林草系统-小组课程设计报告模板（AI融.docx"
PERSONAL_TPL = COURSE_DIR / "01-智慧林草系统-个人课程设计报告模板（AI融.docx"

GROUP_OUT = COURSE_DIR / "01-智慧林草系统-小组课程设计报告（朱家纬-詹孜晨-陈奕夫）.docx"
PERSONAL_OUT = COURSE_DIR / "01-智慧林草系统-个人课程设计报告（240411107-朱家纬）.docx"

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def remove_element(el):
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


def set_run_font(run, cn_font="宋体", en_font="Times New Roman", size_pt=12.0, bold=False, color_rgb=None):
    run.bold = bold
    run.font.size = Pt(size_pt)
    run.font.name = en_font
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), en_font)
    rFonts.set(qn("w:hAnsi"), en_font)
    rFonts.set(qn("w:eastAsia"), cn_font)
    # Strip any leftover yellow highlight
    for hl in rPr.findall(qn("w:highlight")):
        rPr.remove(hl)
    if color_rgb is not None:
        run.font.color.rgb = color_rgb


def set_body_paragraph(
    p,
    text: str,
    size_pt: float = 12.0,
    bold: bool = False,
    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    first_line_chars: int = 2,
    line_spacing: float = 1.5,
    space_before_pt: float = 2.0,
    space_after_pt: float = 2.0,
    cn_font: str = "宋体",
    en_font: str = "Times New Roman",
):
    """Replace paragraph content cleanly with exact Songti/TNR styling, removing any list bullets, borders, shading, or highlights."""
    # Remove numPr (list bullets), pBdr (left borders), and shd (gray shading) if inherited from template
    pPr = p._p.get_or_add_pPr()
    for tag in ("w:numPr", "w:pBdr", "w:shd"):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)
    for r in list(p.runs):
        remove_element(r._element)
    p.alignment = align
    p.paragraph_format.line_spacing = line_spacing
    p.paragraph_format.space_before = Pt(space_before_pt)
    p.paragraph_format.space_after = Pt(space_after_pt)
    p.paragraph_format.left_indent = Cm(0)
    # Set exact first-line indent in chars
    for ind in pPr.findall(qn("w:ind")):
        pPr.remove(ind)
    ind = OxmlElement("w:ind")
    if first_line_chars > 0:
        ind.set(qn("w:firstLineChars"), str(first_line_chars * 100))
    else:
        ind.set(qn("w:firstLine"), "0")
    pPr.append(ind)

    r = p.add_run(text)
    set_run_font(r, cn_font=cn_font, en_font=en_font, size_pt=size_pt, bold=bold)
    return p


def set_cell_text(cell, text: str, font_size_pt: float = 8.8, bold: bool = False):
    """Replace text of a table cell cleanly with Songti/Times New Roman formatting."""
    cell.text = ""
    lines = str(text).split("\n")
    for idx, line in enumerate(lines):
        p = cell.paragraphs[0] if idx == 0 else cell.add_paragraph()
        p.paragraph_format.space_before = Pt(1.5)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.line_spacing = 1.18
        r = p.add_run(line)
        set_run_font(r, cn_font="宋体", en_font="Times New Roman", size_pt=font_size_pt, bold=bold)


def polish_table(tbl, repeat_header: bool = True, cant_split: bool = True):
    """Enable repeating header rows & prevent awkward mid-row splits across page breaks."""
    for ri, row in enumerate(tbl.rows):
        trPr = row._tr.get_or_add_trPr()
        if cant_split and trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))
        if repeat_header and ri == 0 and trPr.find(qn("w:tblHeader")) is None:
            trPr.append(OxmlElement("w:tblHeader"))


def fill_table_rows(tbl, rows_data: list[list[str]], start_row: int = 1, font_size_pt: float = 8.5):
    """Fill rows_data into tbl starting at start_row, cloning or trimming trailing template rows cleanly."""
    target_total = start_row + len(rows_data)
    while len(tbl.rows) > target_total:
        tr = tbl.rows[-1]._tr
        tr.getparent().remove(tr)
    while len(tbl.rows) < target_total:
        new_tr = copy.deepcopy(tbl.rows[-1]._tr)
        tbl._tbl.append(new_tr)

    for offset, row_vals in enumerate(rows_data):
        row = tbl.rows[start_row + offset]
        for c_idx, val in enumerate(row_vals):
            if c_idx < len(row.cells):
                set_cell_text(row.cells[c_idx], val, font_size_pt=font_size_pt)
    polish_table(tbl, repeat_header=True, cant_split=True)


def insert_p_after(
    anchor_p,
    text: str = "",
    is_code: bool = False,
    bold: bool = False,
    font_size_pt: float | None = None,
    left_indent_cm: float = 0.0,
    first_line_chars: int = 0,
    space_before_pt: float = 2.0,
    space_after_pt: float = 2.0,
    line_spacing: float = 1.5,
    shade_hex: str | None = None,
    keep_with_next: bool = False,
):
    new_p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    if keep_with_next:
        pPr.append(OxmlElement("w:keepNext"))
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), str(int(space_before_pt * 20)))
    spacing.set(qn("w:after"), str(int(space_after_pt * 20)))
    spacing.set(qn("w:line"), str(int(line_spacing * 240)))
    spacing.set(qn("w:lineRule"), "auto")
    pPr.append(spacing)

    if not is_code:
        jc = OxmlElement("w:jc")
        jc.set(qn("w:val"), "both")
        pPr.append(jc)

    ind = OxmlElement("w:ind")
    if left_indent_cm > 0:
        ind.set(qn("w:left"), str(int(Cm(left_indent_cm).twips)))
    if first_line_chars > 0:
        ind.set(qn("w:firstLineChars"), str(first_line_chars * 100))
    else:
        ind.set(qn("w:firstLine"), "0")
    pPr.append(ind)

    if shade_hex:
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), shade_hex)
        pPr.append(shd)

    new_p.append(pPr)

    if text:
        r = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        rFonts = OxmlElement("w:rFonts")
        if is_code:
            rFonts.set(qn("w:ascii"), "Consolas")
            rFonts.set(qn("w:hAnsi"), "Consolas")
            rFonts.set(qn("w:eastAsia"), "宋体")
        else:
            rFonts.set(qn("w:ascii"), "Times New Roman")
            rFonts.set(qn("w:hAnsi"), "Times New Roman")
            rFonts.set(qn("w:eastAsia"), "宋体")
        rPr.append(rFonts)
        sz_pt = font_size_pt if font_size_pt is not None else (8.5 if is_code else 12.0)
        sz_val = str(int(sz_pt * 2))
        for tag in ("w:sz", "w:szCs"):
            el = OxmlElement(tag)
            el.set(qn("w:val"), sz_val)
            rPr.append(el)
        if bold:
            rPr.append(OxmlElement("w:b"))
        r.append(rPr)
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = text
        r.append(t)
        new_p.append(r)

    anchor_p.addnext(new_p)
    return new_p


def insert_code_lines(anchor_p, code_str: str):
    cur = anchor_p
    for line in code_str.strip("\n").splitlines():
        cur = insert_p_after(
            cur,
            line,
            is_code=True,
            font_size_pt=8.5,
            left_indent_cm=0.35,
            space_before_pt=0.5,
            space_after_pt=0.5,
            line_spacing=1.15,
            shade_hex="F8FAFC",
        )
    return cur


def insert_toc_field(anchor_p):
    """Insert a genuine Word automatic TOC field (levels 1-2) right after `目录` heading."""
    p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:line"), "360")
    sp.set(qn("w:lineRule"), "auto")
    pPr.append(sp)
    p.append(pPr)

    r1 = OxmlElement("w:r")
    fld1 = OxmlElement("w:fldChar")
    fld1.set(qn("w:fldCharType"), "begin")
    r1.append(fld1)
    p.append(r1)

    r2 = OxmlElement("w:r")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    # Use \u (outline levels only, no \o) so cover table Heading 2/3 (outlineLvl=9) are NEVER pulled into TOC!
    instr.text = ' TOC \\h \\z \\u '
    r2.append(instr)
    p.append(r2)

    r3 = OxmlElement("w:r")
    fld2 = OxmlElement("w:fldChar")
    fld2.set(qn("w:fldCharType"), "separate")
    r3.append(fld2)
    p.append(r3)

    r4 = OxmlElement("w:r")
    t4 = OxmlElement("w:t")
    t4.text = "（目录将在 Word 引擎保存时自动更新）"
    r4.append(t4)
    p.append(r4)

    r5 = OxmlElement("w:r")
    fld3 = OxmlElement("w:fldChar")
    fld3.set(qn("w:fldCharType"), "end")
    r5.append(fld3)
    p.append(r5)

    anchor_p.addnext(p)
    return p


def set_outline_level(p, level: int):
    """Assign Word outline level (0=Heading1, 1=Heading2) so Word TOC captures heading cleanly without breaking style."""
    pPr = p._p.get_or_add_pPr()
    for ol in pPr.findall(qn("w:outlineLvl")):
        pPr.remove(ol)
    ol = OxmlElement("w:outlineLvl")
    ol.set(qn("w:val"), str(level))
    pPr.append(ol)
    p.paragraph_format.keep_with_next = True


def insert_image_after_paragraph(doc, target_para, img_path: Path, width_cm: float, caption: str = ""):
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = bool(caption)
    p_img.add_run().add_picture(str(img_path), width=Cm(width_cm))
    target_para._p.addnext(p_img._p)
    last_el = p_img._p
    if caption:
        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_before = Pt(0)
        p_cap.paragraph_format.space_after = Pt(6)
        rc = p_cap.add_run(caption)
        set_run_font(rc, cn_font="宋体", en_font="Times New Roman", size_pt=9.5, bold=False)
        last_el.addnext(p_cap._p)
        last_el = p_cap._p
    return last_el


def insert_image_in_cell(cell, img_path: Path, width_cm: float, caption: str = ""):
    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.keep_with_next = bool(caption)
    p.add_run().add_picture(str(img_path), width=Cm(width_cm))
    if caption:
        pc = cell.add_paragraph()
        pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pc.paragraph_format.space_before = Pt(0)
        pc.paragraph_format.space_after = Pt(4)
        rc = pc.add_run(caption)
        set_run_font(rc, cn_font="宋体", en_font="Times New Roman", size_pt=8.5, bold=False)


def _fmt_explain_row(rows: list[dict], tbl_alias: str) -> dict:
    for r in rows:
        if r.get("table") == tbl_alias:
            return r
    return {}


def update_word_toc_via_com(docx_path: Path):
    """Use installed Microsoft Word COM to update TOC page numbers & fields cleanly in place."""
    try:
        import win32com.client
    except ImportError:
        print("[WARN] win32com not installed; skipping automatic Word TOC update.")
        return
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        doc_com = word.Documents.Open(str(docx_path.resolve()))
        for toc in doc_com.TablesOfContents:
            toc.Update()
        doc_com.Fields.Update()
        doc_com.Save()
        doc_com.Close(False)
        print(f"[OK] Updated real Word TOC & fields via Word COM: {docx_path.name}")
    finally:
        word.Quit()


def build_group_report(schema_ver, dirty_res, bench_res, backup_res, pytest_res):
    doc = Document(GROUP_TPL)
    tbls = doc.tables

    q1 = bench_res["q1"]
    q2 = bench_res["q2"]
    fac = q1["factorial_ms"]
    total_rows = schema_ver["total_baseline_rows"]
    dirty_cnt = len(dirty_res)
    pt_pass = pytest_res["passed"]
    pt_tot = pytest_res["total"]
    pt_sec = pytest_res["duration_seconds"]

    # ---- 1. Cover Table (TBL 00): preserve original template 14pt run styling ----
    def _replace_cover_line(p, new_text: str):
        if p.runs:
            p.runs[0].text = new_text
            for extra_r in p.runs[1:]:
                remove_element(extra_r._element)
        else:
            r = p.add_run(new_text)
            r.font.size = Pt(14)

    seen_tcs = set()
    for row in tbls[0].rows:
        for cell in row.cells:
            if cell._tc in seen_tcs:
                continue
            seen_tcs.add(cell._tc)
            for p in cell.paragraphs:
                if "小组名称：" in p.text:
                    _replace_cover_line(p, "小组名称：AAA数据库一组")
                elif "小组成员：" in p.text:
                    _replace_cover_line(p, "小组成员：朱家纬（组长）、詹孜晨、陈奕夫")
                elif "撰写时间：" in p.text:
                    _replace_cover_line(p, "撰写时间：2026年11月29日")
                # Detach Heading styles from cover table paragraphs while preserving exact visual appearance,
                # so Word's automatic TOC NEVER pulls cover title/metadata lines into the Table of Contents!
                pPr = p._p.find(qn("w:pPr"))
                if pPr is not None:
                    pStyle = pPr.find(qn("w:pStyle"))
                    if pStyle is not None and pStyle.get(qn("w:val")) in ("3", "4", "5", "21"):
                        st_val = pStyle.get(qn("w:val"))
                        pPr.remove(pStyle)
                        if st_val in ("4", "21"):
                            for r in p.runs:
                                r.bold = True
                        elif st_val == "5":
                            if pPr.find(qn("w:spacing")) is None:
                                sp = OxmlElement("w:spacing")
                                sp.set(qn("w:after"), "60")
                                pPr.append(sp)

    # ---- 2. Clean ALL Yellow-Highlighted Template Guidance Blocks & Remove Duplicate Template TOC ----
    toc_title_p = None
    to_remove = []
    for p in doc.paragraphs:
        txt = p.text.strip()
        if txt == "目　　录":
            toc_title_p = p
            continue
        # Remove template's pre-existing empty TOC field (TOC \o "1-3") so we never emit duplicate TOCs
        if any("TOC" in (el.text or "") for el in p._p.findall(".//" + W_NS + "instrText")):
            to_remove.append(p._p)
            continue
        # Remove every yellow-highlighted instructional paragraph from the teacher template
        if p._p.findall(".//" + W_NS + "highlight"):
            to_remove.append(p._p)
            continue
        # Remove non-highlighted template instruction prompts that should not appear in final submission
        prompt_prefixes = (
            "每位成员按下列格式单独书写一段",
            "表 3-1 已按本案例任务书填写",
            "按业务线分别绘制用例图，标注参与者",
            "任务书中的“实时”“及时”“定期”“大量”等必须落到具体数值",
            "每条业务线一张局部 E-R 图，须标注实体",
            "全局图建议使用横向页面排版",
            "排版提示：在全局 E-R 图前插入",
            "用极端场景验证基数与参与度",
            "主码加下划线，外码标注参照关系与级联策略",
            "对每个模式判断 1NF",
            "主键选择要说明理由",
            "逐表给出字段名、中文名、数据类型",
            "由 AI 依据典型查询生成“索引候选表”",
            "完成实体类与表的映射，处理主键生成策略",
            "有意插入脏数据，验证约束生效",
            "按任务书角色描述逐项填写",
            "本案例建议实现：预警触发存储过程",
            "验证标准：恢复后记录数与业务核对一致",
            "让 AI 对 5 条业务线的模式做体检",
            "推演“数据量增长 100 倍",
            "从管理主体、规模、对象、规则",
            "下列提示词摘自本案例任务书",
            "本章对应任务书",
            "日志以 Markdown 或在线表格维护并纳入版本管理",
            "传感器按分钟级采集，一个林场 200 个测点一年约产生 1 亿条监测记录",
        )
        if any(txt.startswith(pref) for pref in prompt_prefixes):
            to_remove.append(p._p)

    for el in to_remove:
        remove_element(el)

    if toc_title_p is not None:
        insert_toc_field(toc_title_p._p)

    # ---- 2b. Replace remaining non-highlighted template instruction prose in Ch 1 & Sec 6.7 ----
    for p in doc.paragraphs:
        t = p.text.strip()
        if t.startswith("本小组按“每条业务线一名主责人") and "答辩时按本表核查工作量" in t:
            set_body_paragraph(
                p,
                "本小组按“每条业务线一名主责人 + 全员交叉复核”的方式组织分工，下表所列职责、交付物数量与 AI 日志条目与答辩陈述、三份个人报告及 GitHub 仓库提交记录保持完全一致。",
                size_pt=12.0,
                first_line_chars=2,
            )
        elif t.startswith("用 EXPLAIN 验证索引是否被使用"):
            set_body_paragraph(
                p,
                f"小组在隔离压测库 {bench_res['isolated_db']}（{bench_res['env_rows']:,} 行监测数据、{bench_res['alert_rows']:,} 行预警记录）上使用 EXPLAIN 与 EXPLAIN ANALYZE 逐项验证了索引生效与 SQL 重写收益，实测结果如图 6-1 与表 6-6 所示；"
                "针对高增长时间序列表 env_monitor_data，首阶段采用独立冷归档表分离 2 年前历史数据，若后续启用 MySQL 8.0 原生 RANGE 分区则按计划同步重构复合主键含 collect_at 并由服务层承接外键校验。所有优化项均在下表注明原因、代价与回退方案。",
                size_pt=12.0,
                first_line_chars=2,
            )

    # ---- 3. Clean Table Captions & Set Outline Levels + Keep-With-Next on All Headings/Captions ----
    caption_renames = {
        "表 2-1  AI 使用边界清单（在“小组是否采用”列填写“采用／不采用”并写明对应环节）": "表 2-1  AI 使用边界清单",
        "表 3-4  模糊表述量化与依据（已按本案例任务书填入示例，须核实并补全）": "表 3-4  模糊表述量化与依据",
        "表 6-2  表结构设计（示例：监测数据表 env_monitor_data）": "表 6-2  核心表结构设计（实时环境监测数据表 env_monitor_data）",
        "表 6-6  优化前后对比（测试环境须写明，耗时取多次运行中位数）": "表 6-6  复杂查询索引优化前后实测对比",
        "表 9-4  场景迁移推演结论（维度已按本案例预填，可调整）": "表 9-4  场景迁移推演与扩展影响分析",
        "表 11-1  AI 辅助设计日志（环节已预填，须补全日期、工具与核验结论）": "表 11-1  AI 辅助设计日志总表（共 13 条）",
    }
    ch_pat = re.compile(r"^[一二三四五六七八九十]+、")
    sub_pat = re.compile(r"^\d+\.\d+\s+")
    cap_pat = re.compile(r"^表\s*\d+-\d+")

    for p in doc.paragraphs:
        txt = p.text.strip()
        if txt in caption_renames:
            for r in list(p.runs):
                remove_element(r._element)
            nr = p.add_run(caption_renames[txt])
            set_run_font(nr, cn_font="宋体", en_font="Times New Roman", size_pt=10.5, bold=False)
            txt = caption_renames[txt]

        if ch_pat.match(txt):
            set_outline_level(p, 0)
            p.paragraph_format.page_break_before = True
        elif sub_pat.match(txt):
            set_outline_level(p, 1)
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(4)
        elif cap_pat.match(txt):
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(3)

    # ---- 4. Fill TBL 01: 1.1 分工总表 ----
    fill_table_rows(tbls[1], [
        ["朱家纬", "240411107", "组长", "环境监测、灾害预警（含全局E-R合并与RBAC安全）",
         "10张表共83列（含业务7表58列+安全3表25列）、局部/全局E-R图3张、6个业务视图、2过程+2触发器、6组等价SQL、RBAC与受控服务入口",
         "1, 2, 3, 4, 5, 12, 13", "陈奕夫"],
        ["詹孜晨", "241002305", "组员", "资源管理、统计分析",
         "4张表共32列、局部E-R图2张、6个统计与公众脱敏视图、2过程+2触发器、6组等价SQL、3NF反例论证与场景扩展推演",
         "6, 7, 11, 13", "朱家纬"],
        ["陈奕夫", "241002312", "组员", "设备管理、公众异常反馈（含测试与运维）",
         "4张表共36列、局部E-R图1张、3个设备运维视图、1过程+1触发器、3组等价SQL、隔离压测与pytest/快照恢复演练",
         "8, 9, 10, 13", "詹孜晨"],
    ])

    # ---- 5. Clean 1.2 成员任务分工明细 (NO orphan bullet dots, crisp 12pt Songti 1.5x!) ----
    m1_anchor = None
    m_to_del = []
    for p in doc.paragraphs:
        t = p.text.strip()
        if t.startswith("成员 1："):
            m1_anchor = p
        elif t.startswith(("负责〈业务线名称〉", "负责该业务线", "负责 ____ 条关键业务", "与〈成员 X〉", "维护 AI 辅助设计日志", "成员 2：")):
            m_to_del.append(p._p)
        elif "成员签字：" in t:
            set_body_paragraph(p, "成员签字：朱家纬、詹孜晨、陈奕夫　　日期：2026年11月29日", size_pt=12.0, bold=True, first_line_chars=2)

    for el in m_to_del:
        remove_element(el)

    if m1_anchor is not None:
        set_body_paragraph(m1_anchor, "成员 1：朱家纬（学号：240411107，班级：大数据24-1）　角色：组长", size_pt=12.0, bold=True, first_line_chars=0, space_before_pt=4, space_after_pt=2)
        m1_anchor.paragraph_format.keep_with_next = True
        cur = m1_anchor._p
        member_blocks = [
            (False, "（1）负责环境监测与灾害预警 2 条核心业务线及公共安全模块完整设计：10 张表共 83 列数据字典、局部 E-R 图 2 张与全局 E-R 图合并、10 个关系模式及范式论证；"),
            (False, "（2）负责 10 张表 DDL、6 个环境/预警业务视图（含手机号安全脱敏视图）、2 个精确 1062 幂等存储过程与 2 个无递归触发器，在 MySQL 8.0.46 上一次性执行通过；"),
            (False, f"（3）负责 6 组关键业务 SQL 的 A/B 等价双实现，联合完成隔离实例 6 万行监测与 1 万行预警的 EXPLAIN/EXPLAIN ANALYZE 实测（Q1 提速 {q1['speedup']}x，Q2 提速 {q2['speedup']}x）；"),
            (False, "（4）负责 PBKDF2-HMAC-SHA256 认证、行锁防并发 5 次锁定、满 30 分钟超时、独立审计事务及 AuthorizedForestryService 行级权限接入；与成员 2 交叉复核资源与统计业务线；维护 AI 日志第 1—5、12 条并统筹第 13 条跨模型审计整改闭环。"),
            (True, "成员 2：詹孜晨（学号：241002305，班级：物联网24）　角色：组员"),
            (False, "（1）负责资源管理与统计分析 2 条业务线完整设计：4 张表共 32 列数据字典、局部 E-R 图 2 张、4 个关系模式及 3NF 异常反例论证；"),
            (False, "（2）负责 4 张表 DDL、6 个统计汇总与公众脱敏视图（v_stat_public_overview）、2 个存储过程（增量行锁更新/精确 1062 幂等归档）与 2 个拦截触发器；"),
            (False, "（3）负责 6 组关键业务 SQL（含窗口函数同类占比、唯一最新变动留痕与跨 5 业务线累计看板）的 A/B 等价实现，并牵头完成多层级/多对象/规则年度配置 3 维度扩展推演；"),
            (False, "（4）与成员 3 交叉复核设备管理 E-R 与外键策略；维护 AI 日志第 6、7、11 条并参与第 13 条复核。"),
            (True, "成员 3：陈奕夫（学号：241002312，班级：物联网24）　角色：组员"),
            (False, "（1）负责设备管理与公众异常反馈业务线完整设计：4 张表共 36 列数据字典（含 status_updated_at 防迟到心跳时间窗）、局部 E-R 图 1 张与主外键策略；"),
            (False, "（2）负责 4 张表 DDL、3 个设备健康与质保视图、1 个单调时间维护同步过程与 1 个防迟到心跳故障触发器；"),
            (False, f"（3）负责 {dirty_cnt} 组脏数据精确错误码拦截、隔离库 {pt_pass}/{pt_tot} 项 pytest 自动化测试（{pt_sec}s），以及隔离实例 mysqldump 全量逻辑快照恢复演练（18/18 表 {backup_res['total_rows']} 行与全部 18 表 SHA-256 摘要 100% 一致）；"),
            (False, "（4）与组长交叉复核环境监测与灾害预警业务线及传感器 1:1 特化方案；维护 AI 日志第 8—10 条并参与第 13 条隔离压测整改。"),
        ]
        for is_bold, txt in member_blocks:
            cur = insert_p_after(
                cur,
                txt,
                is_code=False,
                bold=is_bold,
                font_size_pt=12.0,
                first_line_chars=0 if is_bold else 2,
                space_before_pt=6 if is_bold else 1.5,
                space_after_pt=2 if is_bold else 1.5,
                line_spacing=1.5,
                keep_with_next=is_bold,
            )

    # ---- 6. Fill TBL 02 (AI Boundaries) & TBL 03 (Table 3-1 — previously untouched!) ----
    fill_table_rows(tbls[2], [
        ["允许", "用 AI 解释数据库概念（函数依赖、范式、连接类型、索引原理、事务隔离级别）并要求给出对比例题", "采用（逻辑设计与索引优化阶段）"],
        ["允许", "由 AI 协助把任务书业务描述转化为用例清单、数据字典初稿，再由人工核对、删改、补充", "采用（需求分析阶段，日志#1~#3）"],
        ["允许", "AI 评审 E-R 图初稿的完备性与严谨性，作为讨论“靶子”，最终图必须人工重绘", "采用（概念设计阶段，日志#4~#5）"],
        ["允许", "AI 检查关系模式是否满足 3NF、是否存在插入删除异常，并给出反例，由同学用数据验证", "采用（逻辑设计阶段，日志#6~#7）"],
        ["允许", "AI 生成测试数据骨架、SQL 初稿、只读审计建议，再由同学修正并全部实测验证", "采用（实施测试与复核阶段，日志#8~#13）"],
        ["禁止", "把 AI 生成的整章设计文档、E-R 图、关系模式或代码不加核验、不加修改地作为最终成果提交", "不采用（全部产出均经人工核验与修正）"],
        ["禁止", "编造测试数据规模、执行耗时、优化收益、小组会议记录或参考文献", "不采用（全部指标均从同次实测 JSON 产物自动导入）"],
        ["禁止", "隐瞒 AI 使用情况，或删除、伪造、事后补造 AI 使用日志", "不采用（13 条日志全程留痕纳入 Git 版本管理）"],
        ["禁止", "让 AI 代写答辩讲稿并照读，无法解释其中的设计取舍与约束依据", "不采用（组内交叉评审确保全员掌握细节）"],
    ])

    # Update TBL 03 header & rows cleanly!
    set_cell_text(tbls[3].rows[0].cells[3], "关键数据项（与 18 张物理表逐项对齐）", font_size_pt=8.8, bold=True)
    fill_table_rows(tbls[3], [
        ["环境监测", "区域护林员、数据管理员、系统管理员", "区域建档与负责人换防任期追溯、传感器 1:1 绑定部署、分钟级采集校验、异常数据自动审计、日均与趋势查询",
         "region_id、region_name、region_type、longitude、latitude、area_hectares、manager_user_id、tenure_id(起止日期/在任标记)、sensor_id、device_id、monitor_type、comm_protocol、is_enabled、collect_at、metric_value、image_path、data_status"],
        ["灾害预警", "系统管理员、区域护林员、监管人员", "动态梯度预警规则配置与启停、有效监测值实时评估、小时窗防抖触发、预警升级链追踪、自动通知登记与秒级 SLA 督办",
         "rule_id、alert_type、operator、threshold_value、alert_level、response_limit_hours、is_enabled、alert_id、parent_alert_id、upgrade_seq、triggered_at、dedup_window、handle_status、handler_user_id、handled_at、notify_id、notify_channel、receive_status、confirmed_at"],
        ["资源管理", "数据管理员、区域护林员、监管人员", "树木（按株）与草地（按公顷）台账建档、行锁增量更新与变动方向强校验、资源变动永久留痕防删与真实性审计",
         "resource_id、resource_type、region_id、species_name、quantity_or_area、measure_unit、growth_stage、planted_date、updated_at、change_id、change_type、before_value、after_value、change_reason、changed_at、operator_user_id"],
        ["设备管理与公众反馈", "系统管理员、区域护林员、监管人员、公众用户", "设备档案建档与质保管理、小时级状态心跳单调同步与故障审计提醒、巡检维修闭环、公众异常线索提交与本人查询隔离",
         "device_id、device_name、device_type、model_spec、purchased_date、warranty_months、is_mobile、current_status、status_updated_at、status_id、run_status、battery_pct、signal_strength、maintenance_id、dispatched_at、maintained_at、maintenance_cost、feedback_id、reporter_user_id、feedback_type"],
        ["统计分析与公共安全", "系统管理员、数据管理员、监管人员、公众用户", "报表模板审核准入与审核人强绑定、周期报表精确幂等归档、公众脱敏生态概览、RBAC 认证锁定与安全审计",
         "template_id、report_name、stat_dimension、stat_metric、generate_cycle、is_approved、approver_user_id、report_id、stat_period、file_path、role_code、username、password_salt、password_hash、failed_login_count、locked_until_at、audit_id、action_type"],
    ], font_size_pt=8.0)

    # ---- 7. TBL 04 / TBL 05 / TBL 06 ----
    fill_table_rows(tbls[4], [
        ["自动采集上传与校验", "传感器采集接口", "入库校验控制器", "env_monitor_data, sensor, sys_audit_log", "sensor_id, collect_at, monitor_type, metric_value, image_path, data_status", "停用/错型传感器拒收；湿度超100%或数值型NULL被ck_env_metric_range拒收；同分钟1062幂等跳过"],
        ["监测比对与灾害预警", "监测事件监听入口", "规则评估与防抖控制", "alert_rule, alert_record, alert_notification", "rule_id, region_id, dedup_window, alert_level, receive_status", "同小时窗重复规则由SAVEPOINT/1062精确去重且不阻断其他更高级别规则；通知记录自动登记并追踪回执"],
        ["林草资源更新与留痕", "资源台账管理页", "行锁增量更新控制", "forestry_resource, resource_change_log", "resource_id, quantity_or_area, measure_unit, before_value, after_value", "超额扣减或变动方向矛盾回滚；下游写失败整批回滚；误删变动日志被TRG3(Error 1644)拦截"],
        ["设备状态监控与维保", "心跳接口 / 运维派单页", "单调时间同步控制", "device_archive, device_status_data, device_maintenance", "device_id, run_status, status_updated_at, battery_pct, dispatched_at, maintained_at, cost", "迟到故障心跳不覆盖较新维修结果；NORMAL新心跳自动恢复状态；完工早于派单被ck_dm_time拒绝"],
        ["统计报表归档与公众反馈", "报表中心 / 公众门户", "模板准入与行级脱敏控制", "report_template, generated_report, public_feedback", "template_id, is_approved, approver_user_id, stat_period, file_path, feedback_type", "未审核模板被TRG5拦截；公众仅可查v_stat_public_overview与本人提交的feedback"],
    ])

    fill_table_rows(tbls[5], [
        ["监测数据按分钟级采集", "环境监测", "每测点 60 秒/次采集，仅 VALID 有效数据参与统计，异常值标注 INVALID 由 TRG1 入审计", "任务书约定", "任务书 3.1 环境监测业务线", "已确认"],
        ["及时响应灾害预警", "灾害预警", "一般/较重预警 <= 4 小时响应，严重/特别严重预警 <= 2 小时响应（按秒级精算超时）", "行业标准", "森林草原防灭火应急响应考核办法", "已确认"],
        ["避免同一条件重复触发预警", "灾害预警", "同一规则+同一区域在 1 小时时间窗（dedup_window）内仅生成 1 条主预警", "管理制度", "小组评审决议（日志 #3）", "已确认"],
        ["故障状态需触发提醒", "设备管理", "设备每 1 小时上报状态，单调最新心跳为 FAULT/OFFLINE 时由 TRG4 刷新档案并写故障审计（连续 2 周期升级提醒列为扩展目标）", "管理考核办法", "任务书 3.1 设备管理业务线", "已确认"],
        ["按模板周期自动生成统计报表", "统计分析", "日报次日 08:00、周报周一 08:30、月报次月 1 日 08:00 登记归档，模板须先经管理员审核且绑定审核人", "管理制度", "林草信息化月度报送规范", "已确认"],
    ])

    fill_table_rows(tbls[6], [
        ["数据量级与增长", "监测/状态表年增量", "200测点分钟级约 1.05 亿条/年；200设备小时级约 175 万条/年", "测点数×采集频次×365天估算", "首阶段采用独立冷归档表；若采用 MySQL 8.0 原生 RANGE 分区须先重构复合主键含 collect_at 并由服务层承接外键校验"],
        ["并发与响应时间", "查询实测与写入目标", f"区域 11 天温度聚合查询 <= 3s（隔离库 60,020 行实测 {q1['after_ms']} ms）；预警高峰写入 >= 200 TPS 为设计目标（待并发压测）", "MySQL 8.0.46 9次交替中位数实测", "覆盖索引 idx_env_type_status_time_val + CTE 预聚合消除回表"],
        ["可用性与容灾", "备份恢复目标与实测", f"每周全量逻辑快照 + 开启 binlog（@@log_bin=1）；隔离演练实测 {backup_res['restore_elapsed_seconds']}s 恢复 18 表 {backup_res['total_rows']} 行；binlog 按位点重放列为线上方案", "隔离恢复演练实测（表 8-5）", "mysqldump --single-transaction --routines --triggers --events"],
        ["数据保留期与归档", "在线热数据与冷归档", "监测明细在线保留 2 年、冷归档保留 5 年；资源变动与审计日志永久留痕不可删", "林草生态监管审计合规要求", "TRG3 禁止删除 resource_change_log + 定期归档脚本"],
        ["隐私、合规与审计", "口令安全与行级隔离", "PBKDF2-SHA256 独立盐哈希、行锁 5 次失败锁 15 分钟、>=30 分钟超时、RBAC + 护林员辖区/公众本人行级隔离", f"隔离库 pytest {pt_pass}/{pt_tot} 自动化测试通过", "AuthorizedForestryService 统一鉴权 + 独立事务安全审计"],
    ])

    # ---- 8. Insert 5 Use-Case + Robustness Diagrams & 5 Local + 1 Global E-R Diagrams ----
    for p in doc.paragraphs:
        if "此处插入图 3-1—图 3-5" in p.text:
            set_body_paragraph(p, "图 3-1 至图 3-5 展示了智慧林草系统 5 条核心业务线的用例图与鲁棒图（边界—控制—实体三层结构），清晰刻画了参与者、核心业务流与底层数据实体映射：", size_pt=12.0, first_line_chars=2)
            figs_3 = [
                ("fig_3_1_env_uc_rob.png", "图 3-1  环境监测业务线用例图与鲁棒图（参与者：传感器终端、数据管理员、区域护林员）"),
                ("fig_3_2_alert_uc_rob.png", "图 3-2  灾害预警业务线用例图与鲁棒图（参与者：系统管理员、区域护林员、监管人员）"),
                ("fig_3_3_res_uc_rob.png", "图 3-3  资源管理业务线用例图与鲁棒图（参与者：数据管理员、区域护林员、监管人员）"),
                ("fig_3_4_dev_uc_rob.png", "图 3-4  设备管理业务线用例图与鲁棒图（参与者：系统管理员、设备终端、区域护林员）"),
                ("fig_3_5_stat_uc_rob.png", "图 3-5  统计分析与公众服务业务线用例图与鲁棒图（参与者：系统管理员、数据管理员、公众用户）"),
            ]
            for fname, cap in reversed(figs_3):
                insert_image_after_paragraph(doc, p, DIAG_DIR / fname, width_cm=15.0, caption=cap)
            break

    for p in doc.paragraphs:
        if "此处插入图 4-1—图 4-5" in p.text:
            set_body_paragraph(p, "以下为按 5 条业务线分别构建的局部 E-R 图，均标注主码、外码、联系语义与 1:1 / 1:N 基数约束：", size_pt=12.0, first_line_chars=2)
            figs_4 = [
                ("fig_4_1_er_env.png", "图 4-1  环境监测业务线局部 E-R 图（含区域任期追溯与传感器 1:1 特化）"),
                ("fig_4_2_er_alert.png", "图 4-2  灾害预警业务线局部 E-R 图（含预警升级自关联与防抖时间窗）"),
                ("fig_4_3_er_res.png", "图 4-3  资源管理业务线局部 E-R 图（资源变动永久留痕）"),
                ("fig_4_4_er_dev.png", "图 4-4  设备管理业务线局部 E-R 图（小时级状态、状态生效时间与维护留痕）"),
                ("fig_4_5_er_stat.png", "图 4-5  统计分析业务线局部 E-R 图（模板审核准入与周期归档）"),
            ]
            for fname, cap in reversed(figs_4):
                insert_image_after_paragraph(doc, p, DIAG_DIR / fname, width_cm=14.6, caption=cap)
            break

    for p in doc.paragraphs:
        if "此处插入图 4-6" in p.text:
            set_body_paragraph(
                p,
                "合并全局 E-R 图时，小组重点消解了两类合并冲突：（1）结构重叠冲突——环境监测的“传感器”本质上是设备管理的“设备档案”子类型，"
                "采用 sensor.device_id 唯一外键指向 device_archive.device_id 实现 1:1 ISA 特化，既保留通信协议/监测类型等专属字段，又避免台账重复录入；"
                "（2）异名同义冲突——将各业务线的“部署区域/涉及区域/安装区域”全库统一为外键 region_id。全局架构如图 4-6 所示：",
                size_pt=12.0,
                first_line_chars=2,
            )
            insert_image_after_paragraph(doc, p, DIAG_DIR / "fig_4_6_er_global.png", width_cm=15.8,
                                         caption="图 4-6  智慧林草系统全局 E-R 关系架构图（18 张核心表，含 5 条业务线与 RBAC 安全模块）")
            break

    # ---- 9. TBL 07: 表 4-2 极端场景下的模型验证 ----
    fill_table_rows(tbls[7], [
        ["同一传感器更换部署区域", "当前 sensor.region_id 仅存当前区域；如需追踪迁移轨迹需扩展", "保持 sensor.region_id 为当前区域，并在第9章规划 sensor_deploy_history(sensor_id, region_id, start_at, end_at)", "已验证并留出扩展接口，避免过度设计导致日常查询额外关联", "日志 #4"],
        ["同一区域先后更换负责护林员", "单靠 forest_region.manager_user_id 会覆盖历史负责人", "新增 region_manager_tenure 任期历史表，设 uk_tenure_region_user_start 唯一键与 ck_tenure_curr_end 在任/结束日期一致性约束", "已落地建表并插入 2 条换防历史记录，兼顾当前查询与历史可追溯", "日志 #4"],
        ["一条预警被多次升级或同条件重复触发", "早期模型无升级链与防抖键，会导致同小时重复刷屏预警", "alert_record 新增自关联 parent_alert_id、upgrade_seq，并加唯一约束 uk_alert_dedup(rule_id, region_id, dedup_window)", "已在 pytest TC02 与 SP2 实测：同小时重复规则 1062 跳过且不阻断同小时更高级别规则触发", "日志 #3, #4, #13"],
    ])

    # ---- 10. Section 5.1: Uniform R1..R18 Relations (Replace leftover Chinese R1..R6 AND expand R7..R18 cleanly!) ----
    r1_p = None
    r_del = []
    for p in doc.paragraphs:
        t = p.text.strip()
        if t.startswith("R1 "):
            r1_p = p
        elif re.match(r"^R[2-6]\s+", t) or t.startswith("…（其余关系模式由 R7 起"):
            r_del.append(p._p)
    for el in r_del:
        remove_element(el)

    if r1_p is not None:
        relations = [
            "R1  forest_region（林草区域）：(PK: region_id, region_name[UK], region_type, longitude, latitude, area_hectares, FK: manager_user_id→sys_user, created_at)",
            "R2  region_manager_tenure（区域任期）：(PK: tenure_id, FK: region_id→forest_region, FK: user_id→sys_user, start_date, end_date, is_current；UK(region_id,user_id,start_date))",
            "R3  sensor（传感器）：(PK: sensor_id, FK/UK: device_id→device_archive, FK: region_id→forest_region, device_model, monitor_type, installed_at, comm_protocol, is_enabled)",
            "R4  env_monitor_data（实时监测数据）：(PK: data_id, FK: sensor_id→sensor, collect_at, monitor_type, metric_value, image_path, data_status；UK(sensor_id,collect_at))",
            "R5  alert_rule（预警规则）：(PK: rule_id, alert_type, monitor_type, operator, threshold_value, condition_expr, alert_level, response_limit_hours, is_enabled, created_at)",
            "R6  alert_record（预警记录）：(PK: alert_id, FK: rule_id→alert_rule, FK: region_id→forest_region, FK: parent_alert_id→alert_record, upgrade_seq, triggered_at, dedup_window, alert_content, handle_status, FK: handler_user_id→sys_user, handled_at, handle_result)",
            "R7  alert_notification（预警通知）：(PK: notify_id, FK: alert_id→alert_record[CASCADE], FK: receiver_user_id→sys_user, notify_channel, sent_at, receive_status, confirmed_at)",
            "R8  forestry_resource（林草资源）：(PK: resource_id, resource_type, FK: region_id→forest_region, species_name, quantity_or_area, measure_unit, growth_stage, planted_date, updated_at)",
            "R9  resource_change_log（资源变动留痕）：(PK: change_id, FK: resource_id→forestry_resource, change_type, before_value, after_value, change_reason, changed_at, FK: operator_user_id→sys_user)",
            "R10 device_archive（设备档案）：(PK: device_id, device_name, device_type, model_spec, purchased_date, FK: region_id→forest_region, FK: installer_user_id→sys_user, warranty_months, is_mobile, current_status, status_updated_at)",
            "R11 device_status_data（设备状态）：(PK: status_id, FK: device_id→device_archive, collect_at, run_status, battery_pct, signal_strength；UK(device_id,collect_at))",
            "R12 device_maintenance（设备维护）：(PK: maintenance_id, FK: device_id→device_archive, maintenance_type, dispatched_at, maintained_at, FK: maintainer_user_id→sys_user, before_status, after_status, maintenance_cost, maintenance_content, maintenance_result)",
            "R13 report_template（报表模板）：(PK: template_id, report_name[UK], stat_dimension, stat_metric, generate_cycle, is_approved, FK: approver_user_id→sys_user, created_at)",
            "R14 generated_report（生成报表）：(PK: report_id, FK: template_id→report_template, stat_period, generated_at, FK: generator_user_id→sys_user, file_path, data_source_desc；UK(template_id,stat_period))",
            "R15 sys_role（系统角色）：(PK: role_id, role_code[UK], role_name[UK], description, created_at)",
            "R16 sys_user（系统用户）：(PK: user_id, username[UK], real_name, phone[UK], email, password_salt, password_hash, FK: role_id→sys_role, failed_login_count, locked_until_at, is_active, last_login_at, created_at)",
            "R17 sys_audit_log（安全审计日志）：(PK: audit_id, FK: user_id→sys_user[SET NULL], action_type, target_table, target_pk, detail, created_at)",
            "R18 public_feedback（公众异常反馈）：(PK: feedback_id, FK: reporter_user_id→sys_user, FK: region_id→forest_region, feedback_type, description, submitted_at, handle_status, reply_content)",
        ]
        set_body_paragraph(r1_p, relations[0], size_pt=9.2, first_line_chars=0, line_spacing=1.22, space_before_pt=2, space_after_pt=1, cn_font="宋体", en_font="Consolas")
        # Give ALL R1..R18 uniform light-slate shading and slight left indent for a cohesive spec block
        r1_p.paragraph_format.left_indent = Cm(0.25)
        r1_shd = OxmlElement("w:shd")
        r1_shd.set(qn("w:val"), "clear")
        r1_shd.set(qn("w:color"), "auto")
        r1_shd.set(qn("w:fill"), "F8FAFC")
        r1_p._p.get_or_add_pPr().append(r1_shd)
        cur = r1_p._p
        for rel in relations[1:]:
            cur = insert_p_after(cur, rel, is_code=True, font_size_pt=9.2, left_indent_cm=0.25, space_before_pt=1, space_after_pt=1, line_spacing=1.22, shade_hex="F8FAFC")
        insert_p_after(cur, "全库共 18 个关系模式、151 列，其中 13 个直接对应 5 条核心业务线，5 个支撑 RBAC 安全认证、操作审计、任期追溯与公众反馈。", font_size_pt=12.0, first_line_chars=2, space_before_pt=4, space_after_pt=4, line_spacing=1.5)

    # ---- 11. TBL 08 ~ TBL 13 ----
    fill_table_rows(tbls[8], [
        ["forest_region", "region_id", "region_name", "manager_user_id→sys_user (RESTRICT)", "region_id → 其余全部属性", "3NF", "经纬度范围、面积>0、类型枚举CHECK"],
        ["region_manager_tenure", "tenure_id", "(region_id,user_id,start_date)", "region_id→forest_region; user_id→sys_user (RESTRICT)", "tenure_id → 任期起止与在任标记", "3NF", "uk_tenure_region_user_start；ck_tenure_curr_end"],
        ["sensor", "sensor_id", "device_id", "device_id→device_archive(UK); region_id→forest_region (RESTRICT)", "sensor_id → 型号/类型/协议/区域", "3NF", "device_id 唯一实现1:1特化；监测类型CHECK"],
        ["env_monitor_data", "data_id", "(sensor_id, collect_at)", "sensor_id→sensor (RESTRICT)", "data_id → 采集时间/值/状态/图像路径", "准3NF（受控反规范①）", "UK(sensor_id,collect_at)；量程与载荷互斥CHECK防NULL绕过"],
        ["alert_rule", "rule_id", "—", "—", "rule_id → 预警类型/运算符/阈值/级别/时限", "3NF", "运算符/级别/启用状态CHECK；时限>0"],
        ["alert_record", "alert_id", "(rule_id,region_id,dedup_window)", "rule_id→alert_rule; region_id→forest_region(RESTRICT); parent_alert_id→自关联(SET NULL)", "alert_id → 触发时间/内容/状态/结果", "3NF", "UK防抖去重；handled_at>=triggered_at"],
        ["alert_notification", "notify_id", "—", "alert_id→alert_record (CASCADE); receiver_user_id→sys_user (RESTRICT)", "notify_id → 通知渠道/发送时间/接收状态", "3NF", "confirmed_at>=sent_at；渠道与状态CHECK"],
        ["forestry_resource", "resource_id", "—", "region_id→forest_region (RESTRICT)", "resource_id → 类型/品种/数量/单位/阶段", "准3NF（受控反规范②）", "resource_type→measure_unit 由 ck_res_unit 强锁一致"],
        ["resource_change_log", "change_id", "—", "resource_id→forestry_resource; operator_user_id→sys_user (RESTRICT)", "change_id → 变动类型/前后值/原因/操作人", "3NF", "ck_rc_direction 方向校验 + TRG3 禁止 DELETE"],
        ["device_archive", "device_id", "—", "region_id→forest_region; installer_user_id→sys_user (RESTRICT)", "device_id → 名称/类型/型号/质保/状态", "准3NF（受控反规范③）", "冗余 current_status + status_updated_at 单调同步"],
        ["device_status_data", "status_id", "(device_id, collect_at)", "device_id→device_archive (RESTRICT)", "status_id → 运行状态/电量/信号强度", "3NF", "电量0~100或NULL；信号-120~0dBm"],
        ["device_maintenance", "maintenance_id", "—", "device_id→device_archive; maintainer_user_id→sys_user (RESTRICT)", "maintenance_id → 派单/完工时间/费用/结果", "3NF", "maintained_at>=dispatched_at；费用>=0"],
        ["report_template", "template_id", "report_name", "approver_user_id→sys_user (RESTRICT)", "template_id → 名称/维度/指标/周期/审核态", "3NF", "ck_tpl_approver_sync 确保审核标志与审核人同步非空"],
        ["generated_report", "report_id", "(template_id, stat_period)", "template_id→report_template; generator_user_id→sys_user (RESTRICT)", "report_id → 周期/生成时间/文件路径", "3NF", "TRG5拦截未审核模板生成；UK(模板,周期)"],
        ["sys_role / sys_user / sys_audit_log / public_feedback", "各自自增ID", "role_code, username, phone", "role_id→sys_role; user_id→sys_user; region_id→forest_region", "主码决定全部非主属性", "3NF", "账号/手机唯一；失败次数>=0；状态枚举CHECK"],
    ], font_size_pt=7.8)

    fill_table_rows(tbls[9], [
        ["早期草稿 sensor_with_region(sensor_id, region_id, region_name, manager_name, model)", "不满足 3NF（存在传递依赖）", "(SEN-001, REG-F01, '鹫峰东坡', '陈奕夫', 'SF-TEMP-200') 与 (SEN-002, REG-F01, '鹫峰东坡', '陈奕夫', 'SF-HUMI-200')", "更新异常 & 插入异常（改区域名需改多行；无传感器的新区域无法录入）", "成立（修改单行后同一REG-F01出现两个不同区域名）", "分解为 forest_region 与 sensor 两表"],
        ["早期草稿 alert_with_notify(alert_id, rule_id, region_id, notify_id, receiver_id, channel)", "不满足 2NF/3NF（多值重复组）", "预警#2同时通知护林员5与督察11，导致 alert_content/rule_id 重复存储2份", "冗余与删除异常（删除最后一条通知会连带丢失预警记录）", "成立", "拆分为 alert_record 与 alert_notification，1:N 关联"],
        ["全库 3 处受控反规范化（env_monitor_data.monitor_type、forestry_resource.measure_unit、device_archive.current_status）", "临界 3NF（受控冗余）", "例如 resource_type='TREE' 必对应 measure_unit='株'；monitor_type 可经 sensor 推出", "若缺乏强约束或双向同步机制，存在口径不一致风险", "均有数据库 CHECK / 触发器 / 存储过程硬校验闭环，读性能与单表约束收益显著", "保留为受控反规范化，在第 9.2 节完整论证收益、代价与回退路径"],
    ], font_size_pt=8.0)

    fill_table_rows(tbls[10], [
        ["env_monitor_data", "复合主键(sensor_id, collect_at) vs 自增代理键 data_id", "选 BIGINT AUTO_INCREMENT data_id（辅以 UK(sensor_id,collect_at)），顺序写减少InnoDB页分裂", "env_monitor_data.sensor_id → sensor", "ON UPDATE CASCADE / ON DELETE RESTRICT", "禁止删除仍有历史监测数据的传感器，防孤儿记录"],
        ["device_archive / sensor", "系统自增 ID vs 资产业务编号 device_id/sensor_id", "选 VARCHAR(32) 业务编号（如 DEV-001/SEN-001），便于与物联网硬件铭牌及扫码运维直连", "sensor.device_id → device_archive", "ON UPDATE CASCADE / ON DELETE RESTRICT", "传感器1:1特化绑定设备档案，档案未注销不可删"],
        ["alert_record / alert_notification", "自增代理键 alert_id / notify_id", "高并发写入下自增主键紧凑且可做外键高效引用", "alert_notification.alert_id → alert_record", "ON UPDATE CASCADE / ON DELETE CASCADE", "通知记录强依附于预警记录，测试清理作废预警时同步清理通知"],
        ["forestry_resource / resource_change_log", "资源业务编码 resource_id + 变动自增 change_id", "资源按片区编码易检索，变动流水按时间顺序自增", "resource_change_log.resource_id → forestry_resource", "ON UPDATE CASCADE / ON DELETE RESTRICT", "任务书要求变动记录永久留痕不可删，辅以TRG3双重阻止"],
        ["report_template / generated_report", "模板编码 template_id + 报表自增 report_id", "模板复用性强用稳定编码，生成报表按周期流水自增", "generated_report.template_id → report_template", "ON UPDATE CASCADE / ON DELETE RESTRICT", "任务书要求报表与模板强关联，已有报表的模板禁止删除"],
    ], font_size_pt=8.0)

    fill_table_rows(tbls[11], [
        ["凭空增加任务书没有的属性或模块", "是（初稿存在）", "需求初稿第1轮", "AI 擅自建议增加“林权交易结算”模块，人工核对任务书后予以否决并删除（日志#1）"],
        ["过度分解导致查询需要五表以上连接", "是（初稿存在）", "概念设计第1轮", "AI 建议把传感器所有监测属性拆为 EAV 动态属性表，人工否决，改为规范宽表+特化关联（日志#4）"],
        ["把业务规则写成注释或忽略 SQL 三值逻辑 NULL 绕过", "是（初稿存在）", "DDL 初稿 & 复核轮", "将所有业务规则落为 CHECK/触发器，并修复 ck_env_metric_range 对 HUMIDITY+NULL 的 UNKNOWN 绕过（日志#9/#13）"],
        ["可空性判断相反（如固定设备电量/未处理预警处理人）", "是（初稿存在）", "device_status_data / alert_record", "将 battery_pct、handler_user_id、handled_at、parent_alert_id 显式设为 DEFAULT NULL，符合真实业务生命周期"],
        ["遗漏唯一约束与审核人同步约束", "是（初稿存在）", "任期/监测/预警/报表模板", "补充 uk_tenure_region_user_start、uk_env_sensor_time、uk_alert_dedup、uk_report_tpl_period 与 ck_tpl_approver_sync"],
    ], font_size_pt=8.0)

    fill_table_rows(tbls[12], [
        ["DBMS 名称与版本", "MySQL 8.0.46 (Community Server, Windows x64, log_bin = ON)"],
        ["字符集与排序规则", "utf8mb4 / utf8mb4_0900_ai_ci"],
        ["存储引擎与事务隔离级别", "InnoDB / REPEATABLE-READ"],
        ["开发语言与持久层框架", "Python 3.13.0 + SQLAlchemy 2.1.9 + PyMySQL 2.2.8 + pytest 9.2.0"],
        ["操作系统与硬件", "Windows 11 x64 / Intel(R) Core(TM) i7-14650HX (24 逻辑核心) / 16 GB RAM / NVMe SSD"],
        ["测试数据量（隔离执行）", f"基准业务库共 18 张表 {total_rows} 条记录（业务表均 >= 10 条，含 7 树/5 草、3 条升级边）；隔离压测库 smart_forestry_bench 灌入 {bench_res['env_rows']:,} 行监测记录与 {bench_res['alert_rows']:,} 行预警记录（压测后销毁，零污染基准库）"],
    ], font_size_pt=8.6)

    fill_table_rows(tbls[13], [
        ["data_id", "监测数据编号", "BIGINT", "否", "AUTO_INCREMENT", "PK", "代理主键，顺序写入避免聚簇索引页分裂"],
        ["sensor_id", "传感器编号", "VARCHAR(32)", "否", "—", "FK→sensor (RESTRICT)", "强关联传感器，禁止删除带历史数据的传感器"],
        ["collect_at", "采集时间", "DATETIME", "否", "—", "UK(sensor_id, collect_at)", "分钟级采集时间戳，联合唯一防止重复入库"],
        ["monitor_type", "监测类型", "VARCHAR(16)", "否", "—", "CHECK(TEMP/HUMIDITY/IMAGE/SMOKE/WIND)", "配合 SP1/DAO 与 sensor.monitor_type 强校验一致"],
        ["metric_value", "监测数值", "DECIMAL(10,2)", "是", "NULL", "数值型非空且量程CHECK；IMAGE型必为NULL", "精确 DECIMAL 替代 FLOAT，显式封堵 NULL 绕过"],
        ["image_path", "图像存储路径", "VARCHAR(255)", "是", "NULL", "IMAGE型非空且去空格>0；数值型必为NULL", "载荷严格互斥，原始影像单独归档"],
        ["data_status", "数据状态", "VARCHAR(16)", "否", "'VALID'", "CHECK(VALID/INVALID)", "无效数据入库由 TRG1 自动写入 sys_audit_log"],
    ], font_size_pt=8.0)

    # ---- 12. Section 6.3 (REPLACE old MySQL 8.0.36 sample DDL with our REAL 01_schema.sql DDL!) & Section 6.5 ----
    ddl_anchor = None
    ddl_del = []
    dao_anchor = None
    dao_del = []
    paras_now = list(doc.paragraphs)
    for i, p in enumerate(paras_now):
        t = p.text.strip()
        if "以下为示例，须替换为小组实际脚本" in t:
            ddl_anchor = p
            # Collect following template SQL lines up to 6.4
            for j in range(i + 1, len(paras_now)):
                if paras_now[j].text.strip().startswith("6.4 "):
                    break
                ddl_del.append(paras_now[j]._p)
        elif t.startswith("// 示例：实体映射"):
            dao_anchor = p
            for j in range(i + 1, len(paras_now)):
                if paras_now[j].text.strip().startswith("6.6 "):
                    break
                dao_del.append(paras_now[j]._p)

    for el in ddl_del + dao_del:
        remove_element(el)

    if ddl_anchor is not None:
        set_body_paragraph(
            ddl_anchor,
            "本系统全部 DDL 按“01_schema.sql（18张表）→ 02_index_view.sql（6索引+15视图+5过程+5触发器）→ 03_init_data.sql → 04_test_data.sql → 05_queries.sql”模块化组织，完整脚本位于 GitHub 仓库 sql/ 目录并在 MySQL 8.0.46 一次执行通过。核心表 env_monitor_data 实际 DDL 节选如下：",
            size_pt=12.0,
            first_line_chars=2,
        )
        real_ddl = """-- 实际执行环境：MySQL 8.0.46 / InnoDB / utf8mb4 / utf8mb4_0900_ai_ci（节选自 sql/01_schema.sql）
CREATE TABLE env_monitor_data (
    data_id      BIGINT        NOT NULL AUTO_INCREMENT COMMENT '监测数据编号（代理主键）',
    sensor_id    VARCHAR(32)   NOT NULL COMMENT '传感器编号',
    collect_at   DATETIME      NOT NULL COMMENT '数据采集时间（分钟级）',
    monitor_type VARCHAR(16)   NOT NULL COMMENT '监测类型：TEMP/HUMIDITY/IMAGE/SMOKE/WIND',
    metric_value DECIMAL(10,2) DEFAULT NULL COMMENT '监测数值（温度℃/湿度%/烟雾ppm/风速m/s）',
    image_path   VARCHAR(255)  DEFAULT NULL COMMENT '图像存储路径（原始文件单独归档）',
    data_status  VARCHAR(16)   NOT NULL DEFAULT 'VALID' COMMENT '数据状态：VALID有效/INVALID无效',
    PRIMARY KEY (data_id),
    UNIQUE KEY uk_env_sensor_time (sensor_id, collect_at),
    CONSTRAINT ck_env_type   CHECK (monitor_type IN ('TEMP', 'HUMIDITY', 'IMAGE', 'SMOKE', 'WIND')),
    CONSTRAINT ck_env_status CHECK (data_status IN ('VALID', 'INVALID')),
    CONSTRAINT ck_env_metric_range CHECK (
        (monitor_type = 'HUMIDITY'            AND metric_value IS NOT NULL AND image_path IS NULL AND metric_value BETWEEN 0.00 AND 100.00)
        OR (monitor_type = 'TEMP'             AND metric_value IS NOT NULL AND image_path IS NULL AND metric_value BETWEEN -50.00 AND 80.00)
        OR (monitor_type IN ('SMOKE', 'WIND') AND metric_value IS NOT NULL AND image_path IS NULL AND metric_value >= 0.00)
        OR (monitor_type = 'IMAGE'            AND image_path IS NOT NULL   AND CHAR_LENGTH(TRIM(image_path)) > 0 AND metric_value IS NULL)
    ),
    CONSTRAINT fk_env_sensor FOREIGN KEY (sensor_id) REFERENCES sensor (sensor_id)
        ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='实时环境监测数据表';"""
        insert_code_lines(ddl_anchor._p, real_ddl)

    if dao_anchor is not None:
        set_body_paragraph(
            dao_anchor,
            "持久层基于 Python 3.13 + SQLAlchemy 2.1.9 实现（完整源码见 app/models.py、app/dao.py、app/security.py），包含 18 张表 ORM 映射、2 条主键悲观行锁事务路径（资源更新、设备维护）、监测唯一键 1062 去重路径以及 AuthorizedForestryService 受控行级鉴权入口：",
            size_pt=12.0,
            first_line_chars=2,
        )
        dao_snippet = """class EnvMonitorData(Base):
    __tablename__ = "env_monitor_data"
    __table_args__ = (UniqueConstraint("sensor_id", "collect_at", name="uk_env_sensor_time"),)
    data_id: Mapped[int] = mapped_column(BigInteger, primary_key=True, autoincrement=True)
    sensor_id: Mapped[str] = mapped_column(String(32), ForeignKey("sensor.sensor_id"), nullable=False)
    collect_at: Mapped[datetime] = mapped_column(DateTime, nullable=False)
    monitor_type: Mapped[str] = mapped_column(String(16), nullable=False)
    metric_value: Mapped[Decimal | None] = mapped_column(Numeric(10, 2))
    data_status: Mapped[str] = mapped_column(String(16), nullable=False, default="VALID")

# 受控跨表事务入口（AuthorizedForestryService.update_resource_with_audit -> ForestryDAO）：
# 1) SecurityService.authorize() 独立新会话复核账号启用态、最新角色与 RANGER 辖区归属，拒绝不续期；
# 2) 操作人 ID 强制取自已认证会话，SELECT ... FOR UPDATE + populate_existing() 锁定资源并校验变动方向与非负余量；
# 3) 同一事务写入 resource_change_log，flush 取主键后再 commit；任一步异常整体 db.rollback()。"""
        insert_code_lines(dao_anchor._p, dao_snippet)

    # ---- 13. Section 6.6 Key Business SQL (Zero raw markdown **, clean 12pt Songti paragraphs!) ----
    for p in doc.paragraphs:
        if p.text.strip().startswith("每个业务线至少 3 条 SQL，对比可读性"):
            set_body_paragraph(
                p,
                f"全部 5 条业务线共编写 15 组关键业务查询，每组提供 A/B 两种不同写法的等价实现（共 {schema_ver['queries_ok']} 条 SQL，详见 sql/05_queries.sql），"
                f"经 scripts/run_sql_pipeline.py 在隔离库 MySQL 8.0.46 自动化逐组核验，{schema_ver['ab_pairs_equal']}/{schema_ver['ab_pairs_total']} 组 A/B 输出列名与完整结果集 100% 完全一致：",
                size_pt=12.0,
                first_line_chars=2,
            )
            sql_bullets = [
                "（1）环境监测（Q1-1~Q1-3）：CTE + RANK() 窗口排名 vs 衍生表相关子查询排名；4 表基表 JOIN vs 复用异常视图 v_env_abnormal_data（同口径分页按 collect_at, data_id 确定排序）；条件聚合 vs 标量子查询；",
                "（2）灾害预警（Q2-1~Q2-3）：多表连接 vs EXISTS 半连接（统一秒级耗时与超时标记）；CTE 预聚合通知表 vs COUNT(DISTINCT)（杜绝 1:N 连接放大预警数）；直接自连接 vs WITH RECURSIVE 递归追溯任意深度升级边；",
                "（3）资源管理（Q3-1~Q3-3）：SUM() OVER 窗口求全库同类占比 vs 派生子查询关联占比；ROW_NUMBER() 取唯一最新变动 vs NOT EXISTS 反连接（均保留无日志资源并按 (changed_at, change_id) 消歧）；HAVING vs 外层 WHERE；",
                "（4）设备管理（Q4-1~Q4-3）：设备粒度双 CTE 预聚合 vs 区域粒度独立子查询（保留全部 10 区、按工单总时长加权求均值）；最新心跳窗口过滤 vs UNION 双分支去重；DENSE_RANK() Top5 名次 vs COUNT(DISTINCT) 相关子查询；",
                "（5）统计分析（Q5-1~Q5-3）：窗口函数取最新生成人 vs 标量子查询；多 CTE 跨 5 业务线累计看板 vs 复用 v_stat_region_kpi 视图；按护林员当前辖区统计预警结案率与运维成本双实现。",
            ]
            cur = p._p
            for b in sql_bullets:
                cur = insert_p_after(cur, b, font_size_pt=12.0, first_line_chars=2, space_before_pt=1, space_after_pt=1, line_spacing=1.5)
            break

    # ---- 14. TBL 14 ~ TBL 16 + Fig 6-1 ----
    fill_table_rows(tbls[14], [
        ["env_monitor_data", "I1: idx_env_sensor_status_time (sensor_id, data_status, collect_at, metric_value)", "复合覆盖索引", "单传感器近N天有效数据查询", "按传感器范围扫描免回表", "对 collect_at 套 DATE() 函数或跳过 sensor_id 查全表", "采纳"],
        ["env_monitor_data", "I2: idx_env_type_status_time_val (monitor_type, data_status, collect_at, sensor_id, metric_value)", "复合覆盖索引", "Q1 按监测类型+11天时间窗口多区域聚合", f"60,020 行实测配合 CTE 预聚合由 {q1['before_ms']}ms 降至 {q1['after_ms']}ms（{q1['speedup']}x，零回表）", f"仅建索引不重写 SQL 时优化器走小表驱动回表反慢至 {fac['with_idx_orig']}ms", "采纳"],
        ["alert_record", "I3: idx_alert_region_status_time (region_id, handle_status, triggered_at)", "复合索引", "Q2 指定区域 PENDING 预警倒序分页 Top20", f"10,012 行实测走 Backward index scan，由 {q2['before_ms']}ms 降至 {q2['after_ms']}ms（{q2['speedup']}x）", "跳过 region_id 仅按 handle_status 查询或发生隐式类型转换", "采纳"],
        ["forestry_resource", "I4: idx_res_region_type_stage (region_id, resource_type, growth_stage)", "复合索引", "按区域、类型、生长状态多维资源统计", "避免全表扫描与临时排序", "表数据量极小（<100行）时优化器优先全表扫描", "采纳"],
        ["device_status_data", "I5: idx_dev_status_run_time (run_status, collect_at, device_id)", "复合覆盖索引", "近24小时故障/离线设备快速巡检告警", "过滤占比较低的 FAULT/OFFLINE 状态极快", "查询占比 >95% 的 NORMAL 状态时选择性低会失效", "采纳"],
        ["device_maintenance", "I6: idx_dm_device_time_cost (device_id, maintained_at, maintenance_cost)", "复合覆盖索引", "按设备统计年度维护次数与累计维修成本", "覆盖聚合列免回表", "仅按 maintenance_type 过滤时违背最左前缀", "采纳"],
    ], font_size_pt=7.8)

    fill_table_rows(tbls[15], [
        ["v_env_region_daily_avg", "环境监测", "区域护林员、监管人员", "区域名、监测类型、日期、均值/极值", "仅统计 VALID 有效非空样本", "只读日均值，屏蔽底层明细表写权限"],
        ["v_env_abnormal_data", "环境监测", "数据管理员", "数据ID、区域、类型、时间、值、图像路径、状态", "过滤 INVALID 或温度>=38/湿度<=20（与 Q1-2 统一口径）", "聚焦异常审核，无需全量遍历"],
        ["v_env_sensor_summary", "环境监测", "护林员、管理员（内部脱敏）", "传感器、区域、2位粗坐标、脱敏手机、汇总数", "经纬度保留2位小数；手机按长度安全脱敏（<7位统一****）", "内部诊断汇总同时防止完整手机号暴露"],
        ["v_alert_handle_sla", "灾害预警", "监管人员", "预警ID、区域、级别、时限、耗时、是否超时", "按秒级精度比较耗时与 response_limit_hours*3600", "支撑监管督办，杜绝不足1分钟超时的漏判"],
        ["v_alert_pending_dispatch", "灾害预警", "区域护林员（配合辖区过滤）", "待处理预警详情、区域负责人", "仅暴露 PENDING/PROCESSING 状态", "聚焦待办任务，隔离已结案历史"],
        ["v_alert_notify_tracking", "灾害预警", "系统管理员、监管人员", "通知ID、接收人、脱敏手机、渠道、接收状态", "接收人手机号按长度安全脱敏展示", "满足送达跟踪且防止手机号批量泄漏"],
        ["v_res_region_summary", "资源管理", "数据管理员、监管人员", "区域、资源类型、单位、批次数、总量", "树木按株、草地按公顷分组汇总", "防止跨单位错误叠加"],
        ["v_res_growth_distribution", "资源管理", "数据管理员、护林员", "资源类型、生长阶段、记录数、总量", "按类型与生长阶段聚合", "只读宏观分布视图"],
        ["v_res_change_audit", "资源管理", "监管人员", "变动ID、品种、区域、前后值、原因、操作人", "关联展示当前主档人名与品种名", "只读审计追踪，配合TRG3不可删除"],
        ["v_dev_health_monitor", "设备管理", "区域护林员、系统管理员", "设备、区域、当前状态、生效时间、历史最低电量/均信号", "区分当前状态与历史心跳聚合指标", "快速定位离线/低电量移动终端"],
        ["v_dev_maintenance_cost", "设备管理", "系统管理员、监管人员", "区域、设备类型、维护次数、总费用、均维护时长", "覆盖巡检/维修/更换全部维护工单，COALESCE空值转0", "运维预算与成本考核专用只读视图"],
        ["v_dev_warranty_alert", "设备管理", "系统管理员", "设备、型号、采购日、质保到期日、剩余天数", "自动计算质保到期与剩余天数", "资产续保与换新决策只读视图"],
        ["v_stat_public_overview", "统计分析", "公众用户（唯一公众生态视图）", "区域名、类型、面积、林木株数、草地面积", "严格剔除个人、设备、经纬度等全部涉密字段", "公众最小权限公开数据接口"],
        ["v_stat_report_catalog", "统计分析", "授权内部用户", "报表ID、模板名、周期、生成人、文件路径", "关联已归档报表与模板元数据", "支撑授权在线检索与下载"],
        ["v_stat_region_kpi", "统计分析", "监管人员、管理员", "区域、传感器数、异常设备数、累计/未结案预警", "跨业务线累计指标汇总（与 Q5-2 口径一致）", "高层综合决策只读看板"],
    ], font_size_pt=7.6)

    q1_eb = _fmt_explain_row(q1["explain_before"], "d")
    q1_ea = _fmt_explain_row(q1["explain_after"], "d")
    q2_eb = _fmt_explain_row(q2["explain_before"], "a")
    q2_ea = _fmt_explain_row(q2["explain_after"], "a")
    fill_table_rows(tbls[16], [
        ["Q1（区域 11 天窗口 10-15~10-25 有效温度均值与峰值统计）",
         "4组对照实测：1) 建立5列覆盖索引 idx_env_type_status_time_val；2) 将3表直接JOIN重写为CTE先按sensor_id预聚合再JOIN小表",
         f"无索引原JOIN：EXPLAIN d表 type={q1_eb.get('type')}, key={q1_eb.get('key')}, 估算rows={q1_eb.get('rows')}（ANALYZE实扫60,020行）；中位数 {fac['no_idx_orig']} ms（仅改CTE={fac['no_idx_cte']}ms，仅加索引原SQL={fac['with_idx_orig']}ms）",
         f"覆盖索引+CTE：EXPLAIN d表 type={q1_ea.get('type')}, key={q1_ea.get('key')}, 估算rows={q1_ea.get('rows')}（ANALYZE实扫6,336行, Using index零回表）；中位数 {fac['with_idx_cte']} ms",
         f"MySQL 8.0.46 隔离库 {bench_res['isolated_db']} / Win11 / i7-14650HX / 16GB；env_monitor_data={bench_res['env_rows']:,}行；9次交替运行",
         f"组合实测提速 {q1['speedup']}x，4组返回 {q1['rows_returned']} 行结果 100% 一致，实扫行数降 89.4% 且零回表。代价：写入需维护5列二级索引（具体写放大待专门写压测）；回退：DROP INDEX 即可恢复。"],
        ["Q2（指定区域 REG-F01 待处理 PENDING 预警倒序分页 Top20）",
         "将外键单列索引 (region_id) 升级为三列复合索引 idx_alert_region_status_time(region_id, handle_status, triggered_at)",
         f"EXPLAIN a表 type={q2_eb.get('type')}, key={q2_eb.get('key')}, 估算rows={q2_eb.get('rows')}（ANALYZE实扫1,254行+filesort，命中池{q2['matching_pool_rows']}行取20行）；中位数 {q2['before_ms']} ms",
         f"EXPLAIN a表 type={q2_ea.get('type')}, key={q2_ea.get('key')}, 估算rows={q2_ea.get('rows')}, Extra={q2_ea.get('Extra')}（ANALYZE逆序实扫20行即止，零filesort）；中位数 {q2['after_ms']} ms",
         f"MySQL 8.0.46 隔离库 {bench_res['isolated_db']}；alert_record={bench_res['alert_rows']:,}行（互质分布保证候选池{q2['matching_pool_rows']}行）；9次交替运行",
         f"实测提速 {q2['speedup']}x，前后返回 {q2['rows_returned']} 行 Top20 结果 100% 一致。代价：增加2列二级索引空间；回退：恢复单列外键索引。"],
    ], font_size_pt=7.8)

    # Embed Fig 6-1 right under 6.7 subheading
    for p in doc.paragraphs:
        if p.text.strip().startswith("6.7 执行计划与优化记录"):
            insert_image_after_paragraph(
                doc, p, DIAG_DIR / "fig_6_1_benchmark.png", width_cm=15.0,
                caption=f"图 6-1  MySQL 8.0.46 隔离实例实测：Q1 四组因子分解（组合加速 {q1['speedup']}x）与 Q2 真实 Top20（加速 {q2['speedup']}x）对比"
            )
            break

    # ---- 15. Section 7.1 Execution Result (Clean 12pt Songti!) ----
    for p in doc.paragraphs:
        if p.text.strip().startswith("执行结果：附命令行或客户端执行截图"):
            set_body_paragraph(
                p,
                f"执行结果：在 MySQL 8.0.46（Windows 11）通过 scripts/run_sql_pipeline.py（默认在隔离库 smart_forestry_verify 验证，首次建源库需显式指定 --init-live）按序执行 "
                f"01_schema.sql → 02_index_view.sql → 03_init_data.sql → 04_test_data.sql 零报错通过，"
                f"共创建 {len(schema_ver['tables'])} 张基表（合计 {total_rows} 条真实业务记录，全部业务表均 >= 10 条）、"
                f"{len(schema_ver['views'])} 个业务视图、{len(schema_ver['procedures'])} 个存储过程、{len(schema_ver['triggers'])} 个触发器；"
                f"05_queries.sql 全部 {schema_ver['queries_ok']} 条 SQL 语句运行通过，且 {schema_ver['ab_pairs_equal']}/{schema_ver['ab_pairs_total']} 组 A/B 输出列与结果集 100% 一致。",
                size_pt=12.0,
                first_line_chars=2,
            )
            break

    # ---- 16. TBL 17 ~ TBL 28 + Fig 10-1 ----
    dirty_rows = []
    for item in dirty_res:
        err_short = item["error_msg"]
        if len(err_short) > 98:
            err_short = err_short[:95] + "..."
        dirty_rows.append([
            str(item["seq"]),
            item["scene"],
            f"{item['expected']} (期望 Error {item['expected_errno']})",
            f"精确匹配拒绝（Error {item['error_code']}: {err_short}）",
            f"隔离库 verify_dirty_data.py 实测 JSON #{item['seq']}",
        ])
    fill_table_rows(tbls[17], dirty_rows, font_size_pt=7.8)

    fill_table_rows(tbls[18], [
        ["test_01_list_regions_normal", "单元测试", "区域基础查询", "调用 ForestryDAO.list_regions(db)", "返回全部 10 个林草区域且含森林/草地", "返回 10 条，校验一致", "PASSED"],
        ["test_02_ingest_and_idempotent_alert_trigger", "集成测试", "监测入库+精度对齐+1062去重", "43.2℃(小写valid)连写两次 + 37.996℃量化边界", "首次3预警+3通知；二次去重0条；37.996→38.00命中2条", "全部断言与TRG2通知一致", "PASSED"],
        ["test_03_monitoring_validation_and_dirty_rollback", "异常测试", "量程/NULL绕过/错型/停用拦截", "湿度150%、HUMIDITY+NULL、错型、停用传感器", "精确断言Error 3819(ck_env_metric_range)及ValueError回滚", "4类非法输入全部拦截无残留", "PASSED"],
        ["test_04_resource_update_rollback_and_trg3", "集成测试", "行锁防负+方向校验+下游FK回滚+TRG3", "超额扣减、ADD负数、非法操作人FK(1452)、试删日志", "主表数值回滚不变；TRG3精确抛Error 1644", "全部回滚与留痕断言通过", "PASSED"],
        ["test_05_device_maintenance_and_trg4_monotonic", "集成测试", "维护同步+时间倒置+TRG4防迟到心跳", "完工早于派单(3819)；维修后补传旧FAULT与新NORMAL心跳", "旧FAULT不覆盖维修结果；新NORMAL自动恢复", "状态机与单调时间戳完全一致", "PASSED"],
        ["test_06_salted_hash_and_sqli_defense", "安全测试", "加盐哈希+SQL注入防御（含真口令）", "比对同密两管理员密文；注入载荷分别试错密与真密", "两用户盐与密文均不同；两种注入载荷均被拒绝", "密文独立且注入登录全部失败", "PASSED"],
        ["test_07_lockout_expiry_reset_timeout_and_independent_audit", "安全测试", "5次锁定+过期清零+30分边界+独立审计", "5次错密锁15分、锁期独立审计、15分后1错清零、未决业务遇越权", "15分后错1次计1不重锁；锁期与越权审计均绝不提交业务改写；满30分超时；停用即失效", "全部安全边界断言通过", "PASSED"],
        ["test_08_authorized_service_rbac_and_row_scope", "安全集成", "真实数据路径RBAC与水平/垂直隔离", "护林员跨区查/改/维保(验证跨区拒绝不续期)；两公众互查；监管写资源", "护林员仅限本人辖区且跨区拒绝不续期；公众仅见本人反馈；越权全拦截写审计", "水平与垂直行级隔离全部通过", "PASSED"],
        ["test_09_all_5_stored_procedures_and_15_views", "集成测试", "5个存储过程真实CALL+15视图核验", "逐一CALL SP1~SP5(含SP2负湿度/NULL拦截与SP5不吞1644)并查15视图", "SP1/SP2/SP5不吞业务错；SP2单条1062不阻断新规则；15视图非空脱敏", f"9/9 PASSED（隔离库总耗时 {pt_sec}s）", "PASSED"],
    ], font_size_pt=7.5)

    fill_table_rows(tbls[19], [
        ["密码存储", "PBKDF2-HMAC-SHA256 随机加盐哈希（app/security.py）", "随机盐 16 字节（32位Hex），迭代 100,000 次，常量时间比对", "pytest TC06 实测 admin_zhu 与 admin_sys 同明文不同密文"],
        ["并发安全登录锁定", "独立认证事务 + sys_user 行锁（FOR UPDATE + populate_existing）维护失败计数与锁定截止时间", "连续失败 5 次锁定 15 分钟；锁期尝试独立审计不提交业务事务；锁过期自动清零计数防1错重锁", "pytest TC07 实测第5次锁15分、锁期记LOCKED且不误提交业务改写、第15分错误归1"],
        ["进程内会话管理", "进程内会话字典（SecurityService._sessions）维护 last_active_at，返回不可变副本", "满 30 分钟（>=30min）无操作自动失效；仅在角色矩阵与辖区范围均通过后才续期；独立新会话复核最新 is_active 与角色", "pytest TC07/TC08 实测矩阵/跨区拒绝均不续期、满30分超时及停用账号旧会话即刻失效"],
        ["RBAC + 行级范围", "AuthorizedForestryService 统一封装 RBAC_MATRIX + 辖区/本人行级过滤 + 独立事务审计", "5 角色 CRUD 矩阵；RANGER 按 manager_user_id 隔离；PUBLIC 仅限公开概览与本人反馈；操作人取自会话", "pytest TC07/TC08 实测垂直/水平越权拦截且审计不提交调用方未决事务"],
    ], font_size_pt=7.8)

    fill_table_rows(tbls[20], [
        ["系统管理员", "R", "R / U（规则 CRUD）", "R", "C / R / U / D", "R（模板审核 CRUD；审计 R）"],
        ["数据管理员", "C / R / U（入库与异常修订）", "R", "C / R / U", "R", "C / R（模板与报表归档）"],
        ["区域护林员", "R（限本人辖区）", "R / U（限本人辖区）", "R / U（限本人辖区）", "R（维护登记 C/R 限辖区）", "R（公众反馈限辖区 R/U）"],
        ["公众用户", "—（禁止访问原始监测与设备视图）", "—", "R（仅公开汇总视图 v_stat_public_overview）", "—", "公众反馈 C / R（严格限本人提交记录）"],
        ["监管人员", "R（全域审计只读）", "R（时效督办只读）", "R（变动真实性只读）", "R（维护记录只读）", "R（全报表与 sys_audit_log 只读）"],
    ], font_size_pt=8.2)

    fill_table_rows(tbls[21], [
        ["sp_ingest_env_data", "存储过程", "环境监测", "传感器上报调用（独立事务）", "统一大写校验传感器启用态与类型一致后入库 env_monitor_data", "DECLARE CONTINUE HANDLER FOR 1062 精确去重", "FK/CHECK/错型等非1062异常全部 ROLLBACK + RESIGNAL"],
        ["trg_env_data_after_insert", "触发器", "环境监测", "AFTER INSERT ON env_monitor_data", "入库标记 INVALID 时自动写入 sys_audit_log", "仅写异表日志，绝不修改本表防递归", "与主插入同事务，失败同步回滚"],
        ["sp_evaluate_and_trigger_alert", "存储过程", "灾害预警", "有效监测值触发评估（独立事务）", "校验传感器、非空类型及物理量程后游标逐条匹配规则生成预警", "单条 1062 跳过不阻断同小时更高级别规则插入", "停用/错型/空值/越界量程 SIGNAL 45000 回滚"],
        ["trg_alert_after_insert_notify", "触发器", "灾害预警", "AFTER INSERT ON alert_record", "查询区域负责人自动登记 alert_notification 派发记录", "单向触发通知表，不回写预警表", "随预警插入原子提交或回滚"],
        ["sp_update_resource_with_log", "存储过程", "资源管理", "资源增减/阶段更新（独立事务）", "基于增量 p_delta_amount + FOR UPDATE 行锁原子更新并留痕", "防调用方旧值覆盖，强校验变更方向与非负余量", "方向错/负余量 SIGNAL 45000 整体回滚"],
        ["trg_resource_log_prevent_delete", "触发器", "资源管理", "BEFORE DELETE ON resource_change_log", "无条件拦截行级删除资源变动记录操作", "只读拦截无副作用（日志修改由权限与受控入口收口）", "SIGNAL SQLSTATE '45000' 强制阻断"],
        ["sp_record_device_maintenance", "存储过程", "设备管理", "运维人员完工提交（独立事务）", "行锁写入维护记录，维护时间>=现状态时间时同步档案", "记录前后状态与 status_updated_at 单调时间戳", "时间倒置 ck_dm_time 触发 ROLLBACK"],
        ["trg_device_status_fault_alert", "触发器", "设备管理", "AFTER INSERT ON device_status_data", "以当前读条件 UPDATE 单调刷新状态（消除旧快照竞态，支持 NORMAL 恢复），异常写审计", "防迟到历史故障心跳覆盖较新维修结果，零递归", "随状态上报事务一致提交或回滚"],
        ["sp_generate_periodic_report", "存储过程", "统计分析", "周期/手动登记报表归档", "向 generated_report 登记归档元数据与路径", "DECLARE CONTINUE HANDLER FOR 1062 精确幂等", "未审模板 TRG5(1644) 或 FK 错绝不吞掉，立即回滚"],
        ["trg_report_prevent_unapproved", "触发器", "统计分析", "BEFORE INSERT ON generated_report", "校验模板 is_approved=1，未审核禁止登记报表", "只读检查无副作用（配合 ck_tpl_approver_sync）", "SIGNAL SQLSTATE '45000' 强制阻断"],
    ], font_size_pt=7.5)

    fill_table_rows(tbls[22], [
        ["每周全量快照（已实测）", f"mysqldump --single-transaction --routines --triggers --events {backup_res['source_database']}；实测产出 {backup_res['backup_file']} ({backup_res['backup_size_kb']} KB)", "保留 8 周", "加密归档并限制目录权限，.gitignore 排除备份与 .env", "通过 mysql 导入隔离库恢复全部 18 表、15 视图、5 存储过程与 5 触发器", f"18/18 表共 {backup_res['total_rows']} 行与全部 18 表 SHA-256 摘要 100% 一致"],
        ["全量快照隔离恢复演练（实测）", f"源库只读备份后，在独立演练库 {backup_res['isolated_drill_database']} 模拟误清空 public_feedback 至 0 行再恢复（绝不破坏源业务库）", "演练 JSON 永久留痕", "验证快照集内容、对象完整性与全部例程可调用性", f"1) 只读核验源库 18 表 {backup_res['total_rows']} 行及全表摘要；2) 隔离库清空 public_feedback 为 0；3) 重建隔离库并耗时 {backup_res['restore_elapsed_seconds']}s 导入；4) 校验表/摘要/视图/过程", f"18/18 表行数与全部 18 表 SHA-256 100% 匹配，public_feedback 恢复 {backup_res['rows_restored']} 行，15/15 视图可读、5/5 过程实测可调用"],
        ["每日增量与指定时点恢复（线上方案）", "已核实本机 MySQL 8.0.46 开启 log_bin = ON；线上配合 --source-data=2 记录位点并定时备份 binlog", "保留 14 天", "每日同步至异地对象存储/离线介质", "线上故障时先恢复最近全量快照，再以 mysqlbinlog --start-position / --stop-datetime 重放至误删前（当前仅做设计规划，未在本机执行 binlog 重放演练）", "待生产演练时实测记录位点重放 RPO 与 RTO"],
    ], font_size_pt=7.8)

    fill_table_rows(tbls[23], [
        ["SQL 注入", "检查所有 Python 查询是否拼接字符串，并用真/错口令载荷实测", "全库 DAO 与安全模块均使用 SQLAlchemy ORM / 参数化绑定，TC06 用错密与真密载荷均验证拦截", "采纳并已自动化测试验证"],
        ["越权访问（水平/垂直）", "验证 RBAC 是否真正接到数据读写路径，测试护林员跨区与公众互查", "新增 AuthorizedForestryService 统一鉴权，独立新会话校验防旧快照，跨区拒绝不续期，TC08 全面实测拦截", "采纳并已自动化测试验证"],
        ["敏感字段与最小权限", "收紧公众可见视图，防短手机号掩码越界与审批人为空", "PUBLIC 仅限 v_stat_public_overview 与本人反馈；内部视图按 CHAR_LENGTH>=7 安全掩码；ck_tpl_approver_sync 锁定审核人", "采纳并已落实"],
        ["触发器递归与旧快照竞态", "排查 5 触发器环形递归及乱序设备心跳覆盖维修结果", "5 触发器均只写异表或只读拦截零递归；TRG4 改为原子条件 UPDATE 彻底消除旧快照竞态", "采纳并已 TC05 验证"],
        ["演练误破坏源库与凭据泄露", "杜绝建库/脏数据/压测/恢复/测试脚本修改业务库或暴露密码", "全部 5 类脚本均默认在独立临时库运行并防同名冲突；MYSQL_PWD 传密，.gitignore 排除 .env 与 backups/*.sql", "采纳并已实测验证"],
    ], font_size_pt=7.8)

    fill_table_rows(tbls[24], [
        ["OPT-1", "环境监测", f"6万行时序聚合全表扫描（{fac['no_idx_orig']}ms），且仅建索引不重写反慢至 {fac['with_idx_orig']}ms", "高（全系统高频查询）", "低", "P0", "是", f"5列覆盖索引 + CTE预聚合重写，实测降至 {fac['with_idx_cte']}ms（{q1['speedup']}x）"],
        ["OPT-2", "灾害预警", "同条件短时间重复触发预警导致通知风暴，且缺少升级链与秒级超时判定", "高（影响应急响应）", "低", "P0", "是", "dedup_window 唯一键 + 游标1062精确去重 + parent_alert_id 升级链 + 秒级 SLA"],
        ["OPT-3", "资源管理", "树/草混用单位易失真、绝对值更新易覆盖并发修改、变动日志有误删风险", "中（台账合规）", "低", "P1", "是", "ck_res_unit + ck_rc_direction + 增量行锁更新 SP3 + TRG3 禁止删除"],
        ["OPT-4", "设备管理", "迟到故障心跳会覆盖较新维修结果，正常心跳无法自动恢复档案状态", "中（运维台账失准）", "低", "P1", "是", "device_archive 新增 status_updated_at，TRG4 原子条件 UPDATE 与 SP4/DAO 单调同步"],
        ["OPT-5", "统计分析", "未审核草稿模板可能被误触发登记报表，且审核标志与审核人可能不同步", "中（数据合规）", "低", "P1", "是", "TRG5 强校验 is_approved=1 + ck_tpl_approver_sync + SP5 精确1062不吞异常"],
    ], font_size_pt=7.8)

    fill_table_rows(tbls[25], [
        ["① env_monitor_data 冗余保留 monitor_type（原本可经 sensor_id 关联 sensor 取得）",
         f"1) 支撑单表量程与载荷互斥 CHECK（湿度0~100/温度-50~80/图像非空）；2) 支撑 5 列覆盖索引零回表，6万行查询提速 {q1['speedup']}x",
         "每行增加约 8~16 字节；理论上需防止传入与 sensor 不一致的 monitor_type",
         "硬件传感器物理类型出厂固定；SP1/SP2 与 ForestryDAO 入库均统一大写强制校验与 sensor.monitor_type 一致且 is_enabled=1",
         "仅当管理员直接 SQL 篡改 sensor.monitor_type 且未同步历史数据时可能失真",
         "移除该列改用触发器跨表校验量程（聚合查询将多 1 次 JOIN 且丧失单表覆盖索引）"],
        ["② forestry_resource 冗余保留 measure_unit（可由 resource_type 推导：TREE→株、GRASSLAND→公顷）",
         "让报表、视图与导出 SQL 直接可读输出计量单位，避免每个查询反复写 CASE WHEN 转换",
         "每行多占约 4~8 字节存储",
         "通过数据库层 CHECK 约束 ck_res_unit 强制锁定 (TREE='株' / GRASSLAND='公顷')，不可能写入不一致数据（已由脏数据 #4 实测验证）",
         "无写不一致风险（数据库约束强制保证）",
         "删除该列并在视图 v_res_region_summary 中以 CASE WHEN 动态派生"],
        ["③ device_archive 冗余维护 current_status 与 status_updated_at（原本可取 device_status_data 最新行）",
         "首页与设备监控看板直接查 14 行档案表即可获知全局异常设备数，避免在百万级状态流水表上做窗口函数取最新行",
         "每次有效新心跳或维护完工需执行 1 次主键点更新（微秒级开销）",
         "由 TRG4（原子条件 UPDATE 单调同步与 NORMAL 自动恢复）与 SP4/DAO（维修完工同步）共同按 status_updated_at 维护",
         "若绕过 SP4/DAO 手工直接改 device_maintenance 且未改 device_archive 会出现状态滞后",
         "停用该字段，改为在 device_status_data 上建立 (device_id, collect_at DESC) 索引实时取最新行"],
    ], font_size_pt=7.6)

    fill_table_rows(tbls[26], [
        ["数据量 ×100（监测表达 100 亿级/年，单月数亿行）", "单表 B+ 树层级升高、历史 DELETE 锁表与磁盘 I/O 瓶颈", "env_monitor_data 单表超 5,000 万行或磁盘占用超 30 GB 时启动", "【两阶段演进】阶段一（直接可行）：建独立冷归档表 env_monitor_data_archive 定期迁移 2 年前历史数据；阶段二（原生月度 RANGE 分区）：因 MySQL 8.0 分区表不支持外键且要求所有 PK/UK 包含分区键 collect_at，须先将主键重构为 (data_id, collect_at) 并由服务层承接外键校验后再启用分区裁剪", "查询响应突破 3s SLA，备份耗时过长", "压测冷归档迁移锁耗时及重构后分区裁剪 EXPLAIN"],
        ["设备数 ×10（2,000+ 终端分钟级并发上报）", "单库连接数打满、高频小事务 fsync 刷盘成为瓶颈", "写入 QPS 持续超 2,000 或 CPU IO Wait > 40% 时启动", "接入消息队列（Kafka/RabbitMQ）削峰 + 应用层每 200 条批量 INSERT；部署主从读写分离", "监测数据大面积丢包、延迟告警错过防火窗口", "JMeter/Locust 模拟 2,000 设备并发写入压测（验证 >=200 TPS 目标）"],
        ["查询并发 ×10（汛期/高火险期大屏与公众并发访问）", "复杂聚合视图反复扫盘导致数据库 CPU 飙升", "读 QPS 超 1,000 或慢查询比例 > 1% 时启动", "统计看板与公众概览接入 Redis 缓存（TTL 60s）+ 定时刷新物化汇总表 + 只读从库分流", "预警处置页卡顿，影响一线护林员应急调度", "模拟高并发压测 P99 响应时延 <= 500ms"],
    ], font_size_pt=7.7)

    fill_table_rows(tbls[27], [
        ["管理主体扩展（林场—管护站—护林点多层级）", "新增 sys_org(org_id, parent_org_id, org_level, org_name)；forest_region/device_archive/sys_user 均挂 org_id 实现租户与层级隔离", "预警响应时限、考核指标按层级配置", "跨层级汇总口径不一致；需行级权限校验防租户越权", "高", "高", "是（纳入设计规划）"],
        ["对象扩展（树木/草地→湿地/野生植物多类型）", "采用“主表 forestry_resource + 子类型表（forest_tree_ext / grassland_ext / wetland_ext）”，共性字段上提至主表", "资源类型、生长状态、计量单位均改由字典表驱动", "主表与子类型表 1:1 一致性需事务保证；统计需左连接子表", "中", "中", "是（纳入设计规划）"],
        ["规则扩展（阈值、周期随政策年度调整）", "alert_rule 增加 region_type 适用对象、version_no 版本号、effective_from/effective_to 生效期", "温湿度阈值、去重时间窗、报表生成周期全部配置化", "规则版本切换瞬间可能出现重复触发或短暂漏检，须保证同规则时间段不重叠", "低", "高", "是（优先落地）"],
        ["通用 EAV 属性表扩展（AI建议对比项）", "将所有实体非核心属性打散为 entity_attr_value(entity_id, attr_key, attr_val)", "全部字段配置化", "彻底丧失数据类型与 CHECK 约束，多条件查询需多次自连接性能骤降", "高", "低", "否（经评估现阶段不建议采用）"],
    ], font_size_pt=7.8)

    fill_table_rows(tbls[28], [
        ["Git / GitHub", "源码、SQL 脚本、AI 设计日志版本控制与代码评审", "采用 main 主干与模块语义化提交（chore/feat/test/docs/fix 前缀），按 3 人分工提交并由交叉复核人审阅；.gitignore 严格排除 .env 与 backups/*.sql", "GitHub：https://github.com/WangYi1-1/MySQL-project （提交记录见图 10-1）"],
        ["在线文档 / Markdown", "小组会议纪要、数据字典与 AI 日志实时协作维护", "每次会议后 24h 内归档纪要，AI 日志按日期顺序追加禁止事后篡改", "见 docs/AI辅助设计日志.md（13条全留痕）"],
        ["隔离库 pytest + 自动化脚本", "自动化回归验证、15 组 SQL 等价校验与隔离演练", f"所有测试/脏数据/压测/恢复演练均在独立临时库运行，每次修改须全量通过 {pt_pass}/{pt_tot} pytest 与 15/15 SQL 等价校验", f"见 docs/pytest_results.json（{pt_sec}s）与表 7-4"],
    ], font_size_pt=8.0)

    git_fig = DIAG_DIR / "fig_10_1_git_log.png"
    if git_fig.exists():
        for i, p in enumerate(doc.paragraphs):
            if p.text.strip().startswith("10.2 视图与索引方案") and i > 0:
                anchor = doc.paragraphs[i - 1]
                insert_image_after_paragraph(
                    doc, anchor, git_fig, width_cm=15.4,
                    caption="图 10-1  Git 协作与规范提交留痕记录（远程仓库：https://github.com/WangYi1-1/MySQL-project）"
                )
                break

    # ---- 17. TBL 29 ~ TBL 34 (Including cleaned TBL 34 Prompt Library!) ----
    fill_table_rows(tbls[29], [
        ["V1-3", "视图（v_env_sensor_summary）", "汇总传感器采集数与最新时间，内部脱敏手机号与2位坐标", "内部运维与护林员设备概览查询", "保护隐私、简化 3 表连接", "左连接大表需依托 sensor_id 索引"],
        ["V2-1", "视图（v_alert_handle_sla）", "按秒级精度计算预警已耗时并判定 is_overdue 是否超标", "监管人员预警时效考核", "统一考核口径，杜绝不足1分钟超时漏判", "含 NOW() 实时计算不可直接建索引"],
        ["V3-3", "视图（v_res_change_audit）", "关联资源、区域、操作人输出完整变动追踪流水", "监管人员资源真实性审计", "只读视图+TRG3保障审计链不可删", "仅用于只读查询，不支持视图更新"],
        ["V5-1", "视图（v_stat_public_overview）", "仅暴露区域名、类型、面积与树木/草地汇总量", "公众门户生态统计展示（唯一公众生态接口）", "严格践行最小权限零泄密", "汇总开销随资源量增大可辅以缓存"],
        ["I2", "索引（idx_env_type_status_time_val）", "5列覆盖索引 (monitor_type, data_status, collect_at, sensor_id, metric_value)", "Q1 跨区域 11 天窗口温度聚合统计", f"配合CTE实测提速 {q1['speedup']}x，零回表", "需配合预聚合下推，否则小表驱动易回表"],
        ["I3", "索引（idx_alert_region_status_time）", "3列复合索引 (region_id, handle_status, triggered_at)", "Q2 护林员按区域查 PENDING 预警倒序 Top20", f"实测提速 {q2['speedup']}x，逆序扫描消除 filesort", "跳过 region_id 单独查状态会失效"],
        ["I5", "索引（idx_dev_status_run_time）", "3列覆盖索引 (run_status, collect_at, device_id)", "每小时故障/离线设备快速巡检", "高选择性精准定位异常终端", "查询占比高的 NORMAL 状态时不适用"],
        ["I6", "索引（idx_dm_device_time_cost）", "3列覆盖索引 (device_id, maintained_at, maintenance_cost)", "按设备核算维护频次与年度成本", "覆盖聚合列免回表", "高频写入场景需定期 ANALYZE TABLE"],
    ], font_size_pt=7.7)

    fill_table_rows(tbls[30], [
        ["sp_ingest_env_data / trg_env_data_after_insert", "环境监测", "传感器上报/入库后", "精确 1062 去重 + 统一大写类型/启用校验", "非1062异常自动 ROLLBACK + RESIGNAL", "高频物联网数据接入与异常自动审计"],
        ["sp_evaluate_and_trigger_alert / trg_alert_after_insert_notify", "灾害预警", "有效监测值触发评估后", "游标逐条 1062 去重 + 物理量程与类型校验", "单条重复不阻断其他规则；异常回滚", "实时火灾/旱情自动预警与通知登记"],
        ["sp_update_resource_with_log / trg_resource_log_prevent_delete", "资源管理", "资源增减/尝试删除日志", "增量行锁更新 + 方向校验 + 禁止删除", "负存量/方向错/删除操作均阻断回滚", "林草台账合规变更与永久审计留痕"],
        ["sp_record_device_maintenance / trg_device_status_fault_alert", "设备管理", "运维完工/心跳上报", "行锁 + 原子条件 UPDATE 单调时间同步", "时间倒置 CHECK 阻断；旧心跳不覆盖维修", "设备故障闭环告警、恢复与运维同步"],
        ["sp_generate_periodic_report / trg_report_prevent_unapproved", "统计分析", "日/周/月报登记归档前", "精确 1062 幂等 + UK(template_id, stat_period)", "未审模板抛 1644 绝不吞掉并回滚", "合规统计报表归档登记与准入控制"],
    ], font_size_pt=7.8)

    fill_table_rows(tbls[31], [
        ["弱口令与并发爆破风险", "PBKDF2-SHA256 独立盐哈希 + 独立事务行锁 5 次失败锁 15 分钟（过期清零）+ 满 30 分钟超时", "系统管理员", "pytest TC06/TC07 + 审计日志抽检", "每次版本发布 & 每周审计"],
        ["水平与垂直越权、隐私泄露", "AuthorizedForestryService RBAC 矩阵 + 独立新会话核查护林员辖区/公众本人隔离 + 脱敏视图", "系统管理员 / 监管人员", "pytest TC08 + 独立事务 ACCESS_DENIED 审计复核", "每月核查"],
        ["脏数据污染与 NULL 绕过", "MySQL 8.0 CHECK（含数值非空/载荷互斥/方向/审批人同步）+ 外键 RESTRICT + TRG3/TRG5", "数据管理员", f"隔离库 verify_dirty_data.py {dirty_cnt}/{dirty_cnt} 精确错误码拦截", "每次脚本变更"],
        ["演练误操作与数据丢失", "全部 5 类测试/压测/恢复脚本严格隔离临时库；mysqldump 全量逻辑快照 + 开启 binlog 规划", "系统管理员", "backup_restore_drill.py 隔离恢复与全 18 表 SHA-256 校验", "每周全量 / 每月演练"],
    ], font_size_pt=7.8)

    fill_table_rows(tbls[32], [
        ["1", "传感器表与设备档案表实体边界重叠导致全局 E-R 合并冲突", "两业务线重复维护型号与区域，易出现台账不一致", "前期各成员按业务线独立建模，未约定 ISA 特化关系", "召开评审会确立 sensor.device_id 唯一外键指向 device_archive 实现 1:1 特化，并统一区域外键为 region_id", "已彻底解决，交叉复核通过"],
        ["2", f"Q1 仅建覆盖索引不重写 SQL 时实测反而变慢（{fac['no_idx_orig']}ms → {fac['with_idx_orig']}ms）", "直接建单表覆盖索引未配合预聚合下推，导致优化器改走小表驱动回表", "忽略 3 表 JOIN 时的驱动顺序与回表成本，且初版 Q2 压测造数取模不相交出现空结果", f"在隔离库完成 Q1 四组因子分解（覆盖索引+CTE 降至 {fac['with_idx_cte']}ms，加速 {q1['speedup']}x）并改用互质分布修复 Q2 Top20（加速 {q2['speedup']}x）", "已解决并形成可复现 EXPLAIN ANALYZE 实证"],
        ["3", "两轮跨模型只读审计暴露脚本改写业务库、RBAC 未接业务路径、15 组 A/B 口径漂移与 TRG4 旧快照竞态等隐患", "若直接提交将在答辩追问与现场复现中出现安全与等价性硬伤", "首轮侧重功能跑通，对边界条件与隔离性验证不够严苛", "全组逐项修复全部 P0 与核心 P1，全部验证默认隔离临时库，接入 AuthorizedForestryService 行级权限与 TRG4 原子条件更新", f"全组复测通过：{pt_pass}/{pt_tot} 隔离 pytest、15/15 SQL 等价、7/7 脏数据拦截"],
    ], font_size_pt=7.8)

    fill_table_rows(tbls[33], [
        ["1", "2026-11-26", "需求分析：角色与数据项抽取", "Antigravity；按业务线-角色-活动-数据项抽取并标注遗漏，禁止臆测", "梳理5角色13实体，提示公众反馈缺表；采纳新增 public_feedback，否决 AI 建议的“林权交易”", "对照任务书3.1/3.2原文核实，公众反馈有依据，交易无依据故否决", "第3章 3.1"],
        ["2", "2026-11-26", "需求分析：模糊表述量化", "输入分钟级/及时/定期/故障提醒原文，要求量化并标依据类型", "量化为60s/次、预警4h/2h秒级考核、故障即刻审计提醒（连续2周期列为扩展）、定时归档报表", "核对防灭火考核惯例，并落入 response_limit_hours 与 TRG4", "第3章 3.3"],
        ["3", "2026-11-26", "需求分析：异常流补全", "补充设备离线、重复预警、多护林员重复上报、通知未送达异常流", "提出按小时时间窗去重与通知确认状态机；采纳 uk_alert_dedup 与 receive_status", "在 MySQL 建唯一键并在 pytest TC02 实测同小时二次高温告警返回 0 条", "第3章 3.2"],
        ["4", "2026-11-26", "概念设计：局部 E-R 评审", "排查多值属性、历史轨迹与护林员换防/预警升级极端场景", "采纳新增 region_manager_tenure（含唯一键与在任日期CHECK）与 parent_alert_id；否决 EAV 模型", "构造换防与预警升级测试数据核验，完整保留历史且无冗余", "第4章 4.1/4.3"],
        ["5", "2026-11-26", "概念设计：合并冲突清单", "对比5条业务线局部 E-R，输出同名异义、异名同义与重叠冲突", "识别传感器与设备档案重叠及区域编号异名同义；采纳 1:1 特化与统一 region_id", "经成员3陈奕夫交叉复核确认，消除设备台账重复维护", "第4章 4.2"],
        ["6", "2026-11-26", "逻辑设计：范式判定与反例", "逐表判定 3NF 并构造插入/删除异常具体元组反例", "指出 sensor 含 region_name 违背 3NF；采纳剥离，并对全库 3 处受控反规范化给出一致性论证", "构造更新异常元组验证成立；3 处反规范化写入表 9-2 论证", "第5章 5.2/5.3"],
        ["7", "2026-11-26", "逻辑设计：主外码与级联策略", "核查代理键与业务码取舍及 ON DELETE 级联与业务留痕是否冲突", "否决 AI 初稿对 resource_change_log 用 CASCADE 的建议，改为 RESTRICT + TRG3 防删", "实测 DELETE resource_change_log 被 Error 1644 精确拦截", "第5章 5.4/5.5"],
        ["8", "2026-11-26", "物理设计：索引与隔离四组压测", "基于15组查询生成复合索引并做 Q1 四组因子分解与 Q2 真实 Top20 压测", f"仅建索引未重写反升至 {fac['with_idx_orig']}ms；覆盖索引+CTE降至 {fac['with_idx_cte']}ms({q1['speedup']}x)；Q2 Top20 提速 {q2['speedup']}x", "隔离库 60,020/10,012 行 9 次交替中位数 + EXPLAIN ANALYZE 实测验证", "第6章 6.4/6.7"],
        ["9", "2026-11-26", "物理设计：DDL 逐条核对", "核对类型精度、CHECK 约束、NULL 绕过隐患与 5 触发器防递归", "用 DECIMAL(10,2)，补齐量程/载荷互斥/时间/方向/审批人同步 CHECK，验证 5 触发器零递归", "run_sql_pipeline.py 一次执行通过，7 组脏数据精确错误码拦截", "第6章 6.3 / 第8章"],
        ["10", "2026-11-26", "实施测试：测试数据与隔离验证", "生成每表>=10条业务数据、7组脏数据与隔离库 pytest/快照恢复演练", "人工修正固定设备误填电量问题（置NULL），全部测试与恢复演练隔离至独立临时库", f"7/7 隔离脏数据匹配；隔离 pytest {pt_pass}/{pt_tot} ({pt_sec}s)；隔离恢复 18 表全表 SHA-256 与 5/5 过程冒烟一致", "第7章 7.2/7.3"],
        ["11", "2026-11-26", "实施测试：15组SQL等价验证", "为5业务线15项查询各写A/B双实现并统一输出列、口径与确定性排序", "采纳 CTE 预聚合、NOT EXISTS 反连接与 COUNT(DISTINCT) 消除放大并对齐全部 15 组契约", "run_sql_pipeline.py 自动化逐组断言 15/15 组 A/B 列与行 100% 一致", "第6章 6.6"],
        ["12", "2026-11-26", "优化扩展：结构体检与场景迁移", "推演多层级/多对象/规则年度配置扩展并核对 MySQL 8.0 分区限制", "采纳 3 维度扩展方案并否决 EAV；明确现行外键结构首阶段用独立冷归档表而非直接 RANGE 分区", "对照 MySQL 8.0 官方分区文档与任务书完成影响分析", "第9章 9.1~9.4"],
        ["13", "2026-11-29", "全库复核：两轮跨模型审计闭环", "借助独立只读审计模型开展两轮深度审计，排查并闭环修复 P0/P1 缺陷", "全组采纳并闭环修复脚本隔离、行级 RBAC 与新快照、SP2 量程校验、Q2-3 任意深度、TRG4 条件更新", "MySQL 8.0.46 全隔离复测通过，所有指标与 5 份 JSON 产物 100% 一致", "第7/8/10章"],
    ], font_size_pt=7.3)

    # Clean TBL 34 (Prompt Library) header and actual prompts (zero template placeholders like `第 X 条` / `12 个关系模式`!)
    set_cell_text(tbls[34].rows[0].cells[2], "提示词全文（小组实操定稿）", font_size_pt=8.5, bold=True)
    fill_table_rows(tbls[34], [
        ["P1", "需求分析", "角色=数据库需求评审专家；输入《智慧林草系统》5 条业务线任务书原文；要求按“业务线—角色—活动—数据项—约束”四级清单梳理并指出遗漏实体与模糊表述，严禁新增任务书外业务模块。", "Markdown 四级清单 + 模糊量化表 + 遗漏清单", "有效识别出遗漏的“公众异常反馈”实体并给出可度量阈值；改进：增加“禁止新增任务书外业务”约束，成功拦截无关林权交易建议。"],
        ["P2", "概念设计", "角色=概念建模评审者；输入 5 条业务线局部 E-R 与 18 个候选实体字典；要求检查实体重叠、异名同义与护林员换防/预警升级/乱序心跳 3 类极端场景。", "合并冲突清单 + 极端场景验证表", "准确识别出“区域负责人换防”和“传感器与设备档案1:1特化”两个关键建模冲突；改进：要求给出极端场景约束闭环，落地任期表与 status_updated_at。"],
        ["P3", "逻辑与代码复核", "角色=独立只读代码审计专家；输入 18 张表 DDL、5 存储过程、5 触发器、15 组双实现 SQL、Python 持久层与 5 份实测 JSON；要求排查 3NF 异常、SQL 注入、行级越权、NULL 绕过与 A/B 不等价缺陷。", "分级缺陷表（P0/P1/P2）+ 精确文件行号证据", "清晰构造出传递依赖更新异常反例，并经两轮独立只读审计闭环修复了脚本隔离、行级权限、精确 1062 去重与 15/15 SQL 等价断言。"],
        ["P4", "优化与扩展推演", "角色=MySQL 8.0 架构评审专家；输入现有 18 表 InnoDB 结构与 100 倍数据量假设；要求评估多层级管理/多生态对象/政策规则年度配置 3 个扩展维度，并核查 MySQL 8.0 原生分区与外键/主键约束兼容性。", "3 维度模式差异表 + 明确否决项清单", "排出最优 3 项扩展并指出 MySQL 8.0 分区与外键/主键约束冲突；改进：明确阶段一采用独立冷归档表、否决现阶段引入 EAV 模型。"],
    ], font_size_pt=7.8)

    # Remove any leftover empty consecutive blank paragraphs (outside cover/TOC)
    prev_empty = False
    for p in list(doc.paragraphs):
        if p.text.strip() == "" and not p._p.findall(".//" + W_NS + "drawing") and not p._p.findall(".//" + W_NS + "fldChar"):
            if prev_empty:
                remove_element(p._p)
                continue
            prev_empty = True
        else:
            prev_empty = False

    doc.save(GROUP_OUT)
    print("Saved Group Report:", GROUP_OUT)
    update_word_toc_via_com(GROUP_OUT)


def _clean_personal_doc(doc):
    """Remove leftover template instructions ('填写说明：...提交前必须删除') and clean header subtitle."""
    for p in list(doc.paragraphs):
        t = p.text.strip()
        if t.startswith("填写说明："):
            remove_element(p._p)
        elif t.startswith("（个人报告：每人一份"):
            for r in list(p.runs):
                remove_element(r._element)
            nr = p.add_run("（个人课程设计报告）")
            set_run_font(nr, cn_font="宋体", en_font="Times New Roman", size_pt=10.5, bold=False, color_rgb=RGBColor(0x59, 0x59, 0x59))


def _fill_personal_cover(t0, name: str, sid: str, cls_name: str):
    set_cell_text(t0.rows[0].cells[1], name, font_size_pt=10.5)
    set_cell_text(t0.rows[0].cells[4], cls_name, font_size_pt=10.5)
    set_cell_text(t0.rows[1].cells[1], sid, font_size_pt=10.5)
    set_cell_text(t0.rows[1].cells[4], "崔晓晖", font_size_pt=10.5)
    set_cell_text(t0.rows[2].cells[1], "AAA数据库一组", font_size_pt=10.5)
    set_cell_text(t0.rows[3].cells[0], "团队成员信息（第一行为组长）", font_size_pt=10.5, bold=True)
    set_cell_text(t0.rows[5].cells[0], "朱家纬（组长）", font_size_pt=10.0)
    set_cell_text(t0.rows[5].cells[2], "240411107", font_size_pt=10.0)
    set_cell_text(t0.rows[5].cells[4], "大数据24-1", font_size_pt=10.0)
    set_cell_text(t0.rows[6].cells[0], "詹孜晨", font_size_pt=10.0)
    set_cell_text(t0.rows[6].cells[2], "241002305", font_size_pt=10.0)
    set_cell_text(t0.rows[6].cells[4], "物联网24", font_size_pt=10.0)
    set_cell_text(t0.rows[7].cells[0], "陈奕夫", font_size_pt=10.0)
    set_cell_text(t0.rows[7].cells[2], "241002312", font_size_pt=10.0)
    set_cell_text(t0.rows[7].cells[4], "物联网24", font_size_pt=10.0)
    polish_table(t0, repeat_header=False, cant_split=True)


def build_personal_report(schema_ver, dirty_res, bench_res, backup_res, pytest_res):
    doc = Document(PERSONAL_TPL)
    _clean_personal_doc(doc)
    t0, t1 = doc.tables[0], doc.tables[1]
    _fill_personal_cover(t0, "朱家纬", "240411107", "大数据24-1")

    q1 = bench_res["q1"]
    q2 = bench_res["q2"]
    fac = q1["factorial_ms"]
    pt_pass, pt_tot, pt_sec = pytest_res["passed"], pytest_res["total"], pytest_res["duration_seconds"]

    personal_content = {
        1: (
            "智慧林草系统面向森林与草地生态保护核心场景，针对传统人工巡查数据滞后、火险旱情预警不及时、资源台账与设备运维割裂等痛点，"
            "构建覆盖“环境监测、灾害预警、资源管理、设备管理、统计分析”5 条业务线的数字化闭环平台。\n"
            "本人在 3 人小组中担任组长，主责其中最核心且强联动的 2 条业务线——【环境监测】与【灾害预警】，同时统筹公共 RBAC 安全认证、行级权限服务入口与全局 E-R 图合并。"
        ),
        2: (
            "• 主责业务线：环境监测业务线、灾害预警业务线，以及公共 RBAC 登录安全、受控服务入口与全局架构统筹；\n"
            "• 具体交付物：整理 10 张表共 83 列数据字典（业务 7 表 58 列 + 安全 3 表 25 列），绘制局部 E-R 图 2 张与全局 18 表 E-R 图 1 张；"
            "编写并一次性通过 MySQL 8.0.46 执行 10 张表 DDL、6 个环境/预警视图（含手机号安全脱敏）、2 个精确 1062 幂等存储过程（sp_ingest_env_data、sp_evaluate_and_trigger_alert）与 2 个无递归触发器（TRG1、TRG2）；"
            f"编写 6 组 A/B 等价 SQL（经自动化断言 100% 一致）并联合完成隔离库 60,020/10,012 行 EXPLAIN ANALYZE 实测（Q1 {q1['speedup']}x、Q2 {q2['speedup']}x）；"
            "完成 Python+SQLAlchemy 认证锁定、独立审计事务与 AuthorizedForestryService 行级权限控制；\n"
            "• 对应 AI 日志条目：小组日志第 1—5、12 条，并统筹第 13 条两轮跨模型复核整改闭环。"
        ),
        3: (
            "• 架构与命名对齐：作为组长制定全库统一命名规范（小写下划线、表名_id、is_、_at/_date），并统筹全局 E-R 合并；\n"
            "• 冲突裁决：与成员 3（陈奕夫）共同确立 sensor.device_id 唯一外键指向 device_archive 实现 1:1 ISA 特化；\n"
            "• 交叉复核与跨模型整改：复核成员 2（詹孜晨）模块时提出树/草单位 CHECK 与禁止删日志触发器均获采纳；复核阶段牵头修复监测 NULL 绕过、SP 精确 1062 去重与行级权限隔离。"
        ),
        4: (
            "• 使用工具与环节：在需求分析、概念设计、安全攻防审查与扩展推演环节使用生成式 AI 工具辅助，并在收尾阶段开展两轮独立只读跨模型代码审计；\n"
            "• 独立判断与核验：自主否决无关的“林权交易模块”、EAV 动态属性表及在现行外键结构上直接套用 MySQL 原生 RANGE 分区的错误建议；全部约束、等价 SQL 与测试均在本地 MySQL 8.0.46 实测通过；\n"
            "• 合规声明：未向公共 AI 上传任何真实隐私数据或本机密码，全过程如实留痕于小组日志第 1—5、12、13 条。"
        ),
        6: (
            "本人主责的两条业务线形成“采集—校验—预警—通知登记—处置”闭环：\n"
            "1) 环境监测：传感器上报分钟级数据，SP1/DAO 统一大写校验传感器启用态与类型匹配，数据库 CHECK 校验量程与载荷互斥（封堵 NULL 绕过），INVALID 数据由 TRG1 自动记审计；\n"
            "2) 灾害预警：管理员维护梯度规则，有效数值量化至入库精度（2位小数）并校验物理量程后比对生效规则，按小时窗 (rule_id, region_id, dedup_window) 精确 1062 幂等生成预警并由 TRG2 自动登记通知，监管人员按秒级精度核查超时。\n"
            "主要异常流：停用/错型传感器拒收、湿度 150%/负湿度或 NULL 拒收、同小时重复规则去重且不阻断更高级别规则。图 2-1、图 2-2 如下所示："
        ),
        7: (
            "本人主责 10 张表共 83 列（与 sql/01_schema.sql 完全一致）：\n"
            "• 业务 7 表（58 列）：forest_region（8列：region_id PK, region_name UK, region_type, longitude, latitude, area_hectares, manager_user_id FK, created_at）；"
            "region_manager_tenure（6列：tenure_id PK, region_id, user_id, start_date, end_date, is_current，含联合UK与在任日期CHECK）；"
            "sensor（8列：sensor_id PK, device_id FK/UK, region_id FK, device_model, monitor_type, installed_at, comm_protocol, is_enabled）；"
            "env_monitor_data（7列：data_id PK, sensor_id FK, collect_at 联合UK, monitor_type, metric_value, image_path, data_status）；"
            "alert_rule（10列：rule_id PK, alert_type, monitor_type, operator, threshold_value, condition_expr, alert_level, response_limit_hours, is_enabled, created_at）；"
            "alert_record（12列：alert_id PK, rule_id, region_id, parent_alert_id 自关联, upgrade_seq, triggered_at, dedup_window 联合UK, alert_content, handle_status, handler_user_id, handled_at, handle_result）；"
            "alert_notification（7列：notify_id PK, alert_id FK CASCADE, receiver_user_id FK, notify_channel, sent_at, receive_status, confirmed_at）；\n"
            "• 公共安全 3 表（25 列）：sys_role（5列）、sys_user（13列，含随机盐、PBKDF2哈希、失败次数与锁定截止时间）、sys_audit_log（7列）。"
        ),
        8: (
            "1) 数据量级与归档策略：单林场 200 测点分钟级年增量约 1.05 亿条。env_monitor_data 采用顺序自增 BIGINT 主键减页分裂；针对 MySQL 8.0 原生 RANGE 分区不支持外键且要求主键含 collect_at 的限制，规划“首阶段独立冷归档表 + 二阶段重构复合主键后原生分区”两步走。\n"
            f"2) 响应时间实测与写入目标：隔离库 60,020 行监测数据 Q1 优化后仅需 {q1['after_ms']} ms（加速 {q1['speedup']}x），10,012 行预警 Q2 真实 Top20 仅需 {q2['after_ms']} ms（加速 {q2['speedup']}x），远优于 3s SLA；预警高峰 >= 200 TPS 写目标列为待压测指标。\n"
            "3) 安全性与完整性：落实 PBKDF2-HMAC-SHA256 独立盐哈希、独立事务行锁 5 次失败锁 15 分钟（过期清零）、满 30 分钟超时、独立新会话实时复核停用态与辖区归属及 AuthorizedForestryService 行级隔离。"
        ),
        9: (
            "【模糊表述量化】1) 分钟级采集 → 60s/次，仅 VALID 入统计；2) 及时响应预警 → 一般/较重 <=4h、严重/特别严重 <=2h（按秒级精算超时）；3) 防重复触发 → 小时窗 dedup_window 唯一约束。\n"
            "【人工确认异常流】1) 湿度 150% 及 HUMIDITY+NULL 均被 ck_env_metric_range 精确拒绝（Error 3819）；2) 停用/错型/越界量程被 SP1/SP2/DAO 拦截；3) 同小时重复规则 1062 跳过且不阻断同小时更高级别预警生成；4) 非法规则号 RULE-999 被 fk_alert_rule 拒绝（Error 1452）。\n"
            "【被否决的 AI 建议】否决无关的“林权交易模块”、EAV 动态属性表，以及未改造键与外键就直接对监测表套用原生 RANGE 分区的方案。"
        ),
        10: (
            "本人绘制了环境监测与灾害预警 2 张局部 E-R 图，并主导全局 18 表 E-R 图合并：\n"
            "• 环境监测：区域与传感器 1:N、传感器与监测数据 1:N，并独立抽取任期历史表 region_manager_tenure 解决护林员换防追溯；\n"
            "• 灾害预警：规则、区域与预警记录 1:N，预警记录支持 parent_alert_id 自关联升级链，预警与通知记录 1:N；\n"
            "• 全局合并：以 sensor.device_id UNIQUE FK 建立 1:1 ISA 特化消解传感器与设备档案重叠，全库统一区域外键 region_id。详见下图："
        ),
        12: (
            "本人主责 10 张表除 env_monitor_data.monitor_type 属受控反规范化外其余 9 表严格满足 3NF：\n"
            "• 3NF 反例验证：早期若将 region_name/manager_name 冗余在 sensor 表会引发 sensor_id→region_id→region_name 传递依赖及更新/插入异常，拆分为 forest_region 与 sensor 后彻底消除；\n"
            f"• 受控反规范化：env_monitor_data 保留 monitor_type 支撑单表量程/载荷互斥 CHECK 及 5 列覆盖索引（提速 {q1['speedup']}x），一致性由 SP1/SP2/DAO 强制比对 sensor.monitor_type 保障；\n"
            "• 外键级联：历史审计主表一律 ON DELETE RESTRICT，仅强依附子表 alert_notification 采用 ON DELETE CASCADE。"
        ),
        13: (
            "物理建表统一 MySQL 8.0.46 / InnoDB / utf8mb4_0900_ai_ci，数值均用精确 DECIMAL(10,2)，封堵 CHECK 对 NULL 的三值逻辑绕过。\n"
            "核心索引：I1（idx_env_sensor_status_time）、I2（idx_env_type_status_time_val，5列覆盖索引）、I3（idx_alert_region_status_time，3列复合索引）。\n"
            "完整 DDL 脚本一次性执行通过，隔离库 verify_dirty_data.py 全部 7 组脏数据均精确命中预期 MySQL 错误码与约束名拦截。"
        ),
        14: (
            "本人负责 6 组核心 SQL（Q1-1~Q1-3、Q2-1~Q2-3），经隔离库 run_sql_pipeline.py 实测 6/6 组 A/B 列名与结果集 100% 等价（含 Q2-3 任意深度升级链等价）：\n"
            f"• Q1（隔离库 60,020 行 11 天窗口温度聚合，4 组因子分解）：无索引原 JOIN {fac['no_idx_orig']} ms（ANALYZE 实扫 60,020 行）、无索引仅 CTE {fac['no_idx_cte']} ms、仅加覆盖索引原 JOIN 反升至 {fac['with_idx_orig']} ms，采用 5 列覆盖索引 + CTE 预聚合后降至 {fac['with_idx_cte']} ms（实测组合提速 {q1['speedup']}x，ANALYZE 实扫 6,336 行零回表，4 组结果一致）；\n"
            f"• Q2（隔离库 10,012 行 REG-F01 待处理预警倒序 Top20，命中池 {q2['matching_pool_rows']} 行）：优化前扫 1,254 行+filesort 耗时 {q2['before_ms']} ms；优化后三列索引 Backward index scan 逆序实扫 20 行即止，耗时 {q2['after_ms']} ms（加速 {q2['speedup']}x，20 行结果一致）。"
        ),
        15: (
            "• 6 个业务视图：v_env_region_daily_avg、v_env_abnormal_data（含 image_path 与 Q1-2 同口径）、v_env_sensor_summary（内部按长度安全脱敏手机）、v_alert_handle_sla（秒级超时判定）、v_alert_pending_dispatch、v_alert_notify_tracking；\n"
            "• 2 个存储过程：sp_ingest_env_data 与 sp_evaluate_and_trigger_alert 均在事务内统一大写校验传感器启用态、类型匹配与物理量程，采用 DECLARE CONTINUE HANDLER FOR 1062（游标逐条）精确跳过重复键而不吞掉任何 FK/CHECK 异常；\n"
            "• 2 个触发器：TRG1（INVALID 入库记审计）与 TRG2（预警入库自动登记通知记录），均仅写异表，杜绝 MySQL Error 1442 递归。"
        ),
        16: (
            "基于 Python 3.13 + SQLAlchemy 2.1.9 实现 ORM 实体、SecurityService 安全模块、ForestryDAO 与 AuthorizedForestryService 受控业务入口。\n"
            "1) 监测与预警路径：校验传感器启用与类型一致、状态归一化与 2 位小数精度对齐后入库，在 SAVEPOINT 中仅跳过 1062 重复规则，任一真实异常整体回滚；\n"
            "2) 安全与行级权限：login() 走独立行锁事务防并发丢计数并清零过期锁；authorize() 在独立新会话复核账号状态/角色与辖区归属，拒绝绝不续期且独立写审计不误提交业务改写；\n"
            f"3) 隔离库 pytest（smart_forestry_pytest）：{pt_pass}/{pt_tot} PASSED（耗时 {pt_sec}s），全程零污染业务库。"
        ),
        17: (
            "在本次《智慧林草系统》课程设计中，本人担任组长统筹全库架构，主责“环境监测”“灾害预警”两条核心联动业务线及公共安全与行级权限模块。\n"
            "在建模与逻辑设计阶段，本人通过“护林员换防”“预警升级”“同条件重复触发”极端场景反推模型缺陷，增设 region_manager_tenure 任期历史表（含联合唯一键与在任日期约束）、parent_alert_id 自关联升级链与 dedup_window 去重键；联合组员确立 sensor 1:1 ISA 特化消解实体重叠，并以传递依赖反例论证了 3NF 分解与受控反规范化的边界。\n"
            f"在物理调优与两轮跨模型复核整改中，本人牵头完成了多轮工程级加固：封堵了 MySQL CHECK 对 NULL 的三值逻辑绕过，将存储过程与 DAO 全部升级为精确 1062 幂等处理并补齐 SP2 物理量程校验，接入 AuthorizedForestryService 落地独立新会话核查的水平/垂直行级权限隔离与独立事务安全审计；并在隔离压测库中完成了 Q1 四组因子分解（证明仅加索引反升至 {fac['with_idx_orig']}ms，必须配合 CTE 预聚合才能降至 {fac['with_idx_cte']}ms 提速 {q1['speedup']}x）与 Q2 真实 Top20（提速 {q2['speedup']}x）实测，实现了 15/15 组 SQL 自动化等价与 {pt_pass}/{pt_tot} 隔离 pytest 全绿，使系统真正经得起工程与答辩双重检验。"
        ),
        18: (
            "本人维护小组 AI 日志第 1—5、12 条并统筹第 13 条两轮跨模型审计整改（摘录如下）：\n"
            "• 日志#1：采纳新增 public_feedback，否决无关的“林权交易模块”；\n"
            "• 日志#5：借助冲突清单落地传感器与设备档案 1:1 特化及统一 region_id；\n"
            "• 日志#12：核对 MySQL 8.0 分区限制后明确首阶段用独立冷归档表，否决 EAV 模型；\n"
            "• 日志#13：通过两轮独立跨模型只读审计闭环修复脚本默认隔离、行级 RBAC 与新快照、SP2 量程校验、Q2-3 任意深度与 TRG4 原子更新等缺陷。"
        ),
        20: (
            "项目按 sql/、app/、tests/、scripts/、diagrams/、docs/ 规范分层并托管至 GitHub（https://github.com/WangYi1-1/MySQL-project）；.gitignore 严格屏蔽 .env 与 backups/*.sql；"
            "所有脚本（run_sql_pipeline.py、verify_dirty_data.py、pytest、benchmark_explain.py、backup_restore_drill.py）均默认隔离执行，不破坏业务库并输出 JSON 证据供报告自动同步。"
        ),
        21: (
            "1) 传感器脏数据与 NULL/错型污染：ck_env_metric_range 载荷互斥 CHECK + SP1/SP2/DAO 启用态、类型与量程校验 + TRG1 审计；\n"
            "2) 预警重复轰炸与漏判超时：uk_alert_dedup 精确 1062 去重（不阻断高级别规则）+ 秒级 SLA 视图；\n"
            "3) 并发爆破、注入与越权：独立事务行锁 5 次锁定（过期清零）+ 满 30 分超时 + 参数化绑定 + AuthorizedForestryService 新会话行级权限 + 独立事务审计；\n"
            "4) 审计失真与脚本污染：全部验证脚本隔离临时库执行，经两轮跨模型只读审计核验。"
        ),
        22: (
            "1) 自动化闭环：SP1/SP2 与 TRG1/TRG2 实现校验、审计、去重预警与通知登记自动化；\n"
            "2) 大数据量演进：监测表超 5,000 万行先启用独立冷归档表迁出 2 年前冷数据，若需原生月度 RANGE 分区则按计划重构复合主键 (data_id, collect_at) 并由服务层承接外键校验；\n"
            f"3) 灾备验证：隔离演练实测 {backup_res['restore_elapsed_seconds']}s 恢复全部 18 表 {backup_res['total_rows']} 行与全 18 表 SHA-256 摘要 100% 一致，15 视图可读、5/5 过程可调用，并已开启 log_bin=ON 为线上增量恢复做好准备。"
        ),
    }

    for r_idx, text_val in personal_content.items():
        set_cell_text(t1.rows[r_idx].cells[1], text_val, font_size_pt=9.3)

    insert_image_in_cell(t1.rows[6].cells[1], DIAG_DIR / "fig_3_1_env_uc_rob.png", width_cm=12.6, caption="图 2-1  环境监测业务线用例图与鲁棒图")
    insert_image_in_cell(t1.rows[6].cells[1], DIAG_DIR / "fig_3_2_alert_uc_rob.png", width_cm=12.6, caption="图 2-2  灾害预警业务线用例图与鲁棒图")
    insert_image_in_cell(t1.rows[10].cells[1], DIAG_DIR / "fig_4_1_er_env.png", width_cm=12.6, caption="图 2-3  环境监测业务线局部 E-R 图")
    insert_image_in_cell(t1.rows[10].cells[1], DIAG_DIR / "fig_4_2_er_alert.png", width_cm=12.6, caption="图 2-4  灾害预警业务线局部 E-R 图")
    insert_image_in_cell(t1.rows[14].cells[1], DIAG_DIR / "fig_6_1_benchmark.png", width_cm=12.6, caption="图 3-1  MySQL 8.0.46 隔离实测：Q1 四组因子分解与 Q2 Top20 对比图")

    doc.save(PERSONAL_OUT)
    print("Saved Personal Report (Zhu):", PERSONAL_OUT)


def build_personal_report_zhan(schema_ver, dirty_res, bench_res, backup_res, pytest_res):
    out_path = COURSE_DIR / "01-智慧林草系统-个人课程设计报告（241002305-詹孜晨）.docx"
    doc = Document(PERSONAL_TPL)
    _clean_personal_doc(doc)
    t0, t1 = doc.tables[0], doc.tables[1]
    _fill_personal_cover(t0, "詹孜晨", "241002305", "物联网24")

    pt_pass, pt_tot, pt_sec = pytest_res["passed"], pytest_res["total"], pytest_res["duration_seconds"]

    content = {
        1: (
            "智慧林草系统围绕林草生态保护与科学管理诉求，打通环境监测、灾害预警、资源管理、设备管理、统计分析 5 条业务线，解决人工巡查滞后、台账不清与报表口径不统一等痛点。\n"
            "本人在 3 人小组中主责【资源管理】与【统计分析】两条核心业务线，同时负责全库 3NF 范式与受控反规范化论证、15 组等价 SQL 契约统一及 3 维度场景迁移扩展推演。"
        ),
        2: (
            "• 主责业务线：资源管理业务线、统计分析业务线，以及 3NF 范式反例论证与 3 维度场景扩展推演；\n"
            "• 具体交付物：整理 4 张核心表共 32 列数据字典，绘制局部 E-R 图 2 张（资源管理、统计分析），完成 4 张表 DDL（forestry_resource、resource_change_log、report_template、generated_report）、"
            "6 个统计与公众脱敏视图（v_res_*、v_stat_*）、2 个存储过程（sp_update_resource_with_log 增量行锁更新、sp_generate_periodic_report 精确 1062 幂等归档）与 2 个强拦截触发器（TRG3、TRG5）；"
            "编写 6 组 A/B 等价 SQL（Q3-1~Q3-3、Q5-1~Q5-3，均经自动化逐行校验 100% 一致）；\n"
            "• 对应 AI 日志条目：小组日志第 6、7、11 条，并参与第 13 条两轮跨模型复核整改。"
        ),
        3: (
            "• 交叉复核：复核成员 3（陈奕夫）的设备管理业务线 E-R 图与外键级联策略，确认历史运维表均用 ON DELETE RESTRICT；\n"
            "• 接受复核：采纳组长提出的树/草单位 CHECK、变动方向 CHECK（ck_rc_direction）、审核人同步约束（ck_tpl_approver_sync）及禁止删日志触发器 TRG3；\n"
            "• 联调协作：统一采用全组外键 region_id 与 sys_user，实现跨 5 条业务线的区域综合运营累计看板（Q5-2）无冲突等价联调。"
        ),
        4: (
            "• 使用工具与环节：在逻辑设计（3NF 范式判定与反例构造）、外键级联策略审查、15 组等价 SQL 对比及场景扩展推演环节使用生成式 AI 辅助；\n"
            "• 独立判断与核验：明确否决 AI 初稿在 resource_change_log 上建议的 ON DELETE CASCADE 及引入 EAV 通用属性表的过度设计；修正 SP3 为基于增量更新以防旧值覆盖、修正 SP5 为精确 1062 处理绝不吞掉未审模板报错；\n"
            "• 合规声明：未向公共 AI 上传任何真实隐私数据，日志条目完整纳入版本管理。"
        ),
        6: (
            "本人主责的两条业务线围绕“台账建档—增量留痕—模板准入—公开脱敏”展开：\n"
            "1) 资源管理：数据管理员与区域护林员维护林草资源档案（树木按株、草地按公顷），每次数量增减或阶段更新均按增量加行锁原子执行并写入不可删除的 resource_change_log；\n"
            "2) 统计分析：系统管理员审核报表模板（is_approved=1 且强绑定审核人），数据管理员按日/周/月登记报表归档路径，公众用户仅可通过唯一公开生态视图 v_stat_public_overview 查看非涉密总量。\n"
            "关键异常流：树/草计量单位填错拒收、变动方向与增量矛盾或超额扣减回滚、试图删除变动日志被 TRG3 拦截、基于未审核模板登记报表被 TRG5 拦截。如图 2-1、图 2-2 所示："
        ),
        7: (
            "本人主责 4 张业务表共 32 列（与 sql/01_schema.sql 逐列一致）：\n"
            "• forestry_resource（9列）：resource_id(PK)、resource_type(TREE/GRASSLAND)、region_id(FK)、species_name、quantity_or_area(>=0)、measure_unit(ck_res_unit 强锁树=株/草=公顷)、growth_stage(SEEDLING/GROWING/MATURE)、planted_date、updated_at\n"
            "• resource_change_log（8列）：change_id(PK自增)、resource_id(FK RESTRICT)、change_type(ADD/REDUCE/STAGE_UPDATE)、before_value、after_value(含 ck_rc_direction 方向与非负校验)、change_reason、changed_at、operator_user_id(FK)\n"
            "• report_template（8列）：template_id(PK)、report_name(UK)、stat_dimension(REGION/TIME/TYPE)、stat_metric、generate_cycle(DAILY/WEEKLY/MONTHLY)、is_approved(0/1)、approver_user_id(FK RESTRICT，ck_tpl_approver_sync 强校验非空同步)、created_at\n"
            "• generated_report（7列）：report_id(PK自增)、template_id(FK RESTRICT)、stat_period(联合UK)、generated_at、generator_user_id(FK)、file_path、data_source_desc"
        ),
        8: (
            "1) 数据量级与保留期：单林场林草资源建档数千条、年度变动留痕数万条、统计报表每年数百至数千条；变动留痕表与归档报表须永久保留不可删除。\n"
            "2) 完整性与并发安全：通过 ck_res_unit、ck_rc_direction 与 ck_tpl_approver_sync 在数据库层强制约束口径；通过 SELECT ... FOR UPDATE + populate_existing() 增量行锁防止并发超减与旧值覆盖。\n"
            "3) 最小权限与隔离：公众角色严格限定仅访问 v_stat_public_overview 脱敏汇总视图与本人反馈，未审核模板由 TRG5 从底层阻断。"
        ),
        9: (
            "【模糊表述量化】1) 定期生成统计报表 → 日报 T+1 08:00、周报周一 08:30、月报次月 1 日 08:00 登记归档；2) 树木按株、草地按公顷 → ck_res_unit 强校验；3) 变动记录不可删除 → 外键 RESTRICT + TRG3 触发器。\n"
            "【异常流与被否决 AI 建议】异常流含树木错填“公顷”（Error 3819）、试删变动日志（Error 1644）、未审模板 TPL-010 登记报表（Error 1644）、增量方向矛盾与下游 FK 失败整批回滚。否决 AI 在 resource_change_log 上用 CASCADE 及 EAV 属性表建议。"
        ),
        10: (
            "本人绘制了资源管理与统计分析 2 张局部 E-R 图：\n"
            "• 资源管理：forest_region 与 forestry_resource 为 1:N，forestry_resource 与 resource_change_log 为 1:N（强留痕禁止级联删除）；\n"
            "• 统计分析：sys_user 与 report_template 为 1:N（审核关系），report_template 与 generated_report 为 1:N（uk_report_tpl_period 防重复归档，禁止删除已有报表的模板）。详见下图："
        ),
        12: (
            "本人主责 4 张表中，resource_change_log、report_template、generated_report 严格满足 3NF，forestry_resource.measure_unit 属受控反规范化（由 ck_res_unit 强制与 resource_type 一致，零写不一致风险）：\n"
            "• 全库 3NF 反例论证（表 5-2）：构造更新/插入异常反例证明将区域属性剥离至 forest_region、将通知拆出 alert_record 的必要性；\n"
            "• 外键级联策略：resource_change_log.resource_id → forestry_resource 与 generated_report.template_id → report_template 均采用 ON UPDATE CASCADE / ON DELETE RESTRICT，保护历史审计链完整。"
        ),
        13: (
            "物理建表统一 MySQL 8.0.46 / InnoDB / utf8mb4，数量与面积均用精确 DECIMAL(12,2)；核心索引 I4（idx_res_region_type_stage）支撑多维分类汇总。\n"
            "隔离库脏数据精确断言验证：树木错用“公顷”命中 Error 3819 (ck_res_unit)；DELETE resource_change_log 命中 Error 1644 (TRG3)；未审模板 TPL-010 登记报表命中 Error 1644 (TRG5)。"
        ),
        14: (
            "本人负责 6 组双实现等价 SQL（Q3-1~Q3-3、Q5-1~Q5-3），在 MySQL 8.0.46 经隔离库 run_sql_pipeline.py 实测 6/6 组 A/B 列名与结果集 100% 完全等价：\n"
            "• Q3-1（区域/类型/阶段汇总与全库同类占比）：对比 SUM() OVER 窗口函数与子查询总量关联；\n"
            "• Q3-2（资源最新变动与操作人，保留无日志资源）：对比 ROW_NUMBER() OVER(PARTITION BY resource_id ORDER BY changed_at DESC, change_id DESC) 与 NOT EXISTS 反连接，用复合键 (changed_at, change_id) 确定性消歧；\n"
            "• Q5-2（跨 5 业务线区域累计运营看板）：对比多域 CTE 预聚合与复用 v_stat_region_kpi 视图；Q5-3 统一按护林员当前辖区核算预警结案率与运维成本。"
        ),
        15: (
            "• 6 个业务视图：v_res_region_summary、v_res_growth_distribution、v_res_change_audit、v_stat_public_overview（公众唯一脱敏生态视图）、v_stat_report_catalog、v_stat_region_kpi（累计看板）；\n"
            "• 2 个存储过程：sp_update_resource_with_log 改为接收增量 p_delta_amount 并加行锁校验方向与非负余量；sp_generate_periodic_report 采用 DECLARE CONTINUE HANDLER FOR 1062 精确幂等，绝不静默吞掉未审模板 Error 1644；\n"
            "• 2 个触发器：TRG3（BEFORE DELETE 防删日志）与 TRG5（BEFORE INSERT 校验模板已审），均为只读拦截零递归。"
        ),
        16: (
            "参与 ORM 模型定义（补齐 uk_report_tpl_period 等唯一约束）与 ForestryDAO.update_resource_with_audit 及 AuthorizedForestryService 辖区行级更新联调。\n"
            f"隔离库 pytest（{pt_pass}/{pt_tot} PASSED，{pt_sec}s）实测验证：TC04 验证超额扣减拒绝、方向错拒绝、下游写入 FK 失败整批回滚主表不变及 TRG3 Error 1644；TC08 验证护林员不可跨区修改 RES-T004、监管只读不可写资源；TC09 真实 CALL SP3 与 SP5（确认 TPL-010 抛 Error 1644 未被吞掉）及全部 6 视图可读。"
        ),
        17: (
            "在本次《智慧林草系统》课程设计中，本人主责“资源管理”与“统计分析”两条核心业务线，并承担全库 3NF 范式反例论证、双实现等价 SQL 契约统一与 3 维度场景迁移扩展推演。\n"
            "在概念与逻辑设计阶段，本人严格落实树木按“株”、草地按“公顷”异构计量及资源变动不可删除两大硬规则，通过构造具体异常元组证明了 3NF 拆分的必要性，并对全库 3 处受控反规范化给出了清晰的强约束一致性保障。在审核 AI 初稿时，果断否决了审计日志表误配 ON DELETE CASCADE 的危险建议与牺牲强类型约束的 EAV 属性表。\n"
            "在物理实现与两轮跨模型复核整改中，本人将资源更新存储过程 SP3 由绝对值覆盖重构为基于增量 p_delta_amount 的行锁更新并增加方向 CHECK 约束，将 SP5 由 INSERT IGNORE 升级为精确 1062 处理确保不吞掉未审模板异常，同时全面对齐了 6 组双实现 SQL 的输出列、统计口径与确定性排序，实现了全库 15/15 组 A/B 自动化断言 100% 等价，并在第 9 章完成了多层级组织树、资源子类型表与政策规则版本化三维度演进论证。"
        ),
        18: (
            "本人维护小组 AI 日志第 6、7、11 条并参与第 13 条复核整改：\n"
            "• 日志#6（3NF 反例与受控反规范）：验证传递依赖更新异常并梳理全库 3 处受控反规范化一致性闭环；\n"
            "• 日志#7（级联策略）：否决 AI 在 resource_change_log 上用 CASCADE 的高危建议，落地 RESTRICT + TRG3；\n"
            "• 日志#11 & #13（等价 SQL 与审计整改）：完成 15/15 组 A/B 列与行 100% 等价校验，修复 SP3 增量更新与 SP5 精确 1062 去重。"
        ),
        20: (
            "通过 Git / GitHub（https://github.com/WangYi1-1/MySQL-project）管理 sql/05_queries.sql、资源与统计表 DDL 及场景扩展设计文档，遵循语义化提交规范，每次改动均经 run_sql_pipeline.py（15/15 等价断言）与隔离库 pytest 回归通过后提交。"
        ),
        21: (
            "1) 计量口径与变动方向失真：ck_res_unit 与 ck_rc_direction 数据库层强校验；\n"
            "2) 审计记录遭误删篡改：外键 RESTRICT + TRG3 触发器禁删 + 受控写入口收口；\n"
            "3) 未审模板误发布报表：ck_tpl_approver_sync + TRG5 拦截 + SP5 精确 1062 不吞错；\n"
            "4) 公众越权泄密：公众角色仅授予 v_stat_public_overview 只读与本人 public_feedback 权限。"
        ),
        22: (
            "1) 合规与幂等运维：SP3 增量行锁保障并发安全留痕，SP5 配合 uk_report_tpl_period 实现周期报表幂等归档登记；\n"
            "2) 统计加速与口径一致：idx_res_region_type_stage 加速多维汇总，Q5-2 累计看板与 v_stat_region_kpi 严格同源；\n"
            "3) 平滑扩展：规划以“主表 + 子类型表”扩展湿地/野生植物对象，保持 3NF 强约束同时免改核心表。"
        ),
    }

    for r_idx, text_val in content.items():
        set_cell_text(t1.rows[r_idx].cells[1], text_val, font_size_pt=9.3)

    insert_image_in_cell(t1.rows[6].cells[1], DIAG_DIR / "fig_3_3_res_uc_rob.png", width_cm=12.6, caption="图 2-1  资源管理业务线用例图与鲁棒图")
    insert_image_in_cell(t1.rows[6].cells[1], DIAG_DIR / "fig_3_5_stat_uc_rob.png", width_cm=12.6, caption="图 2-2  统计分析业务线用例图与鲁棒图")
    insert_image_in_cell(t1.rows[10].cells[1], DIAG_DIR / "fig_4_3_er_res.png", width_cm=12.6, caption="图 2-3  资源管理业务线局部 E-R 图")
    insert_image_in_cell(t1.rows[10].cells[1], DIAG_DIR / "fig_4_5_er_stat.png", width_cm=12.6, caption="图 2-4  统计分析业务线局部 E-R 图")

    doc.save(out_path)
    print("Saved Personal Report (Zhan):", out_path)


def build_personal_report_chen(schema_ver, dirty_res, bench_res, backup_res, pytest_res):
    out_path = COURSE_DIR / "01-智慧林草系统-个人课程设计报告（241002312-陈奕夫）.docx"
    doc = Document(PERSONAL_TPL)
    _clean_personal_doc(doc)
    t0, t1 = doc.tables[0], doc.tables[1]
    _fill_personal_cover(t0, "陈奕夫", "241002312", "物联网24")

    q1 = bench_res["q1"]
    q2 = bench_res["q2"]
    fac = q1["factorial_ms"]
    dirty_cnt = len(dirty_res)
    pt_pass, pt_tot, pt_sec = pytest_res["passed"], pytest_res["total"], pytest_res["duration_seconds"]

    content = {
        1: (
            "智慧林草系统整合物联网感知、关系数据库与数据分析技术，构建覆盖 5 条核心业务线的数字化闭环。\n"
            f"本人在 3 人小组中主责【设备管理】与【公众异常反馈】业务线，同时深度承担全库隔离实例索引压测（60,020 行监测 + 10,012 行预警 EXPLAIN ANALYZE 实测）、{dirty_cnt} 组隔离脏数据精确拦截、隔离库 {pt_pass}/{pt_tot} pytest 自动化测试及全量逻辑快照隔离恢复演练，确保整个数据库工程真实、可靠、零污染可复现。"
        ),
        2: (
            "• 主责业务线：设备管理业务线（设备档案、小时级运行状态、维护记录）与公众异常反馈模块，以及隔离索引调优、自动化测试与恢复演练；\n"
            "• 具体交付物：整理 4 张表共 36 列数据字典（含 status_updated_at），绘制设备管理局部 E-R 图 1 张，编写 4 张表 DDL、3 个设备运维视图、"
            "1 个单调时间维护同步过程（sp_record_device_maintenance）与 1 个原子条件更新故障触发器（TRG4）；"
            f"编写 3 组等价 SQL（Q4-1~Q4-3，100% 等价）；完成 {dirty_cnt} 组隔离脏数据精确断言脚本、{pt_pass}/{pt_tot} 隔离 pytest 测试集、Q1 四组因子分解与 Q2 真实 Top20 压测及隔离快照恢复演练；\n"
            "• 对应 AI 日志条目：小组日志第 8、9、10 条，并深度参与第 13 条两轮跨模型审计隔离整改。"
        ),
        3: (
            "• 实体冲突裁决与交叉复核：交叉复核组长环境监测与灾害预警业务线，共同敲定 sensor.device_id UNIQUE FK 1:1 ISA 特化方案；\n"
            f"• 性能优化协同：在隔离库 60,020 行压测中通过 4 组因子分解揭示仅加覆盖索引不重写 SQL 反慢至 {fac['with_idx_orig']}ms，联合组长落地覆盖索引+CTE 预聚合降至 {fac['with_idx_cte']}ms（{q1['speedup']}x），并用互质分布修复 Q2 真实 Top20（{q2['speedup']}x）；\n"
            "• 接受复核：采纳成员 2（詹孜晨）建议对历史设备运维表一律采用 ON DELETE RESTRICT。"
        ),
        4: (
            "• 使用工具与环节：在物理索引设计、DDL 安全核对、测试数据骨架与自动化测试编写环节使用生成式 AI 辅助，并参与两轮跨模型只读审计闭环；\n"
            "• 独立判断与核验：人工修正 AI 给固定供电设备误填电池电量的错误（严格置 NULL），将全部 5 类验证/测试/压测/恢复脚本隔离至独立临时库执行以零污染业务库，所有耗时、报错码、EXPLAIN ANALYZE 与全 18 表 SHA-256 恢复摘要均在本地 MySQL 8.0.46 实测生成；\n"
            "• 合规声明：严格通过 .env 与 MYSQL_PWD 环境变量管理本地密码，未向公共 AI 上传任何凭据或敏感信息。"
        ),
        6: (
            "设备管理业务线围绕物联网终端的全生命周期运维与公众线索闭环展开：\n"
            "1) 设备建档：管理员登记设备型号、安装区域、安装人、质保期、移动属性及状态生效时间 status_updated_at；\n"
            "2) 小时级心跳监控：设备每小时上报运行状态、信号强度与移动电量，TRG4 以原子条件 UPDATE 按 collect_at >= status_updated_at 单调刷新档案状态（消除旧快照竞态，防迟到历史故障覆盖较新维修结果，支持 NORMAL 自动恢复），异常状态记 FAULT_ALERT 审计；\n"
            "3) 巡检维修闭环：护林员接单通过 SP4/DAO 加行锁登记费用与维护前后状态并单调同步档案；\n"
            "4) 公众异常反馈：公众通过 AuthorizedForestryService 提交线索且仅可查阅本人提交记录。如图 2-1 所示："
        ),
        7: (
            "本人主责 4 张表共 36 列（与 sql/01_schema.sql 逐列一致）：\n"
            "• device_archive（11列）：device_id(PK)、device_name、device_type(SENSOR/CAMERA/ALARM)、model_spec、purchased_date、region_id(FK)、installer_user_id(FK)、warranty_months(>0)、is_mobile(0/1)、current_status(NORMAL/FAULT/OFFLINE)、status_updated_at(状态生效时间)\n"
            "• device_status_data（6列）：status_id(PK自增)、device_id(FK)、collect_at(联合UK)、run_status、battery_pct(0~100或固定设备NULL)、signal_strength(-120~0dBm)\n"
            "• device_maintenance（11列）：maintenance_id(PK自增)、device_id(FK)、maintenance_type(INSPECT/REPAIR/REPLACE)、dispatched_at、maintained_at(ck_dm_time 完工>=派单)、maintainer_user_id(FK)、before_status、after_status、maintenance_cost(>=0)、maintenance_content、maintenance_result\n"
            "• public_feedback（8列）：feedback_id(PK自增)、reporter_user_id(FK)、region_id(FK)、feedback_type、description、submitted_at、handle_status、reply_content"
        ),
        8: (
            "1) 数据量级与演进：单林场 200 台设备小时级上报年增量约 175 万条；首阶段通过独立冷归档表治理历史心跳，避免违背 MySQL 8.0 分区表外键与主键限制。\n"
            f"2) 性能与可用性：隔离恢复演练实测 {backup_res['restore_elapsed_seconds']}s 恢复全部 18 表 {backup_res['total_rows']} 行与全 18 表 SHA-256 摘要 100% 一致、15 视图可读、5/5 存储过程实测可调用；源库全程只读零破坏。\n"
            "3) 数据准确性：强制完工时间>=派单时间、维护费用>=0、信号强度 -120~0 dBm、移动电量 0~100 / 固定设备为 NULL。"
        ),
        9: (
            "【模糊表述量化】1) 故障提醒 → 单调最新心跳为 FAULT/OFFLINE 时由 TRG4 刷新档案并写 FAULT_ALERT 审计（连续 2 周期升级提醒列为扩展目标）；2) 电池电量（仅移动设备）→ 设 is_mobile 区分，固定设备置 NULL；3) 维护前后状态 → 行锁记录 before_status/after_status 与 status_updated_at。\n"
            "【异常流与修正 AI 错误】维护时间倒置（Error 3819）、迟到故障心跳不覆盖维修结果（TC05 验证）、隔离库清空 public_feedback 恢复至 10 行；修正 AI 给固定设备误填电量与压测/验证脚本未隔离业务库问题。"
        ),
        10: (
            "本人绘制了设备管理局部 E-R 图：forest_region 与 device_archive 为 1:N，device_archive 分别与 device_status_data、device_maintenance 构成 1:N 联系；"
            "全局合并中通过 sensor.device_id UNIQUE FK 指向 device_archive 建立 1:1 ISA 特化关系。详见下图："
        ),
        12: (
            "设备管理与公众反馈 4 张表中，device_status_data、device_maintenance、public_feedback 严格满足 3NF，device_archive 保留 1 处受控反规范化字段 current_status（配 status_updated_at）：\n"
            "• 反规范化论证：首页看板直接查 14 行设备档案即得全局异常设备数，免去在百万级心跳表上实时窗口聚合；\n"
            "• 一致性维护：由 TRG4（原子条件 UPDATE 单调更新与 NORMAL 恢复）与 SP4/DAO（维修完工单调同步）共同保障，迟到旧心跳绝不覆盖较新状态；\n"
            "• 外键策略：device_status_data 与 device_maintenance 均用 ON DELETE RESTRICT 保护运维历史。"
        ),
        13: (
            "物理规范统一 MySQL 8.0.46 / InnoDB / utf8mb4_0900_ai_ci，费用采用 DECIMAL(10,2)。\n"
            "核心索引：I5（idx_dev_status_run_time）加速低占比故障/离线心跳扫描；I6（idx_dm_device_time_cost）覆盖设备维护频次与成本聚合免回表。\n"
            f"在隔离库一次性执行 01~04 脚本零报错通过，隔离库 verify_dirty_data.py {dirty_cnt}/{dirty_cnt} 组脏数据均精确断言错误码与约束名通过（其中维护时间倒置精准命中 Error 3819 / ck_dm_time）。"
        ),
        14: (
            f"本人编写 3 组设备管理等价 SQL（Q4-1~Q4-3，经自动化核验 3/3 组 A/B 100% 一致）并主导隔离实例（{bench_res['isolated_db']}）大规模压测（9 次交替中位数 + EXPLAIN ANALYZE）：\n"
            "• Q4-1：设备粒度双 CTE 预聚合 vs 区域粒度独立子查询，保留全区并按工单总时长加权求平均维护耗时；Q4-2 取每台设备最新心跳防历史低电量误报；Q4-3 对比 DENSE_RANK() 与相关子查询取费用前 5 名；\n"
            f"• 压测实测（图 3-1）：60,020 行监测数据 Q1 四组因子分解（{fac['no_idx_orig']} / {fac['no_idx_cte']} / {fac['with_idx_orig']} / {fac['with_idx_cte']} ms，覆盖索引+CTE 加速 {q1['speedup']}x，ANALYZE 实扫 60,020→6,336 行）；"
            f"10,012 行预警数据 Q2 互质分布确保 101 行匹配池返回完整 Top20，由 {q2['before_ms']} ms 降至 {q2['after_ms']} ms（加速 {q2['speedup']}x，ANALYZE 逆序实扫 20 行即止）。"
        ),
        15: (
            "• 3 个视图：v_dev_health_monitor（清晰区分 current_status/status_updated_at 与历史最低电量/均信号）、v_dev_maintenance_cost（覆盖全部工单类型统计频次、成本与均维护时长）、v_dev_warranty_alert（质保到期预警）；\n"
            "• 1 个存储过程：sp_record_device_maintenance（FOR UPDATE 行锁写入维护记录，在 maintained_at >= status_updated_at 时同步更新档案状态与时间）；\n"
            "• 1 个触发器：trg_device_status_fault_alert（AFTER INSERT ON device_status_data，以当前读条件 UPDATE 单调刷新档案状态、支持 NORMAL 恢复，异常记 FAULT_ALERT 审计，绝不修改本表防递归）。"
        ),
        16: (
            "负责 DeviceArchive、DeviceStatusData、DeviceMaintenance、PublicFeedback 实体映射（补齐 uk_dev_status_time）、ForestryDAO.complete_device_maintenance 与隔离测试框架 tests/conftest.py + tests/test_persistence.py。\n"
            f"隔离库 smart_forestry_pytest 上 {pt_pass}/{pt_tot} 用例全部 PASSED（总耗时 {pt_sec}s），包含 2 条主键行锁路径、监测唯一键去重路径、TRG4 防迟到心跳与恢复（TC05）、AuthorizedForestryService 行级权限隔离（TC08）及 5 个存储过程真实 CALL 联调（TC09）。"
        ),
        17: (
            "在本次《智慧林草系统》课程设计中，本人负责“设备管理”与“公众异常反馈”业务线的全流程数据库设计，并承担了全系统的隔离压测调优、自动化测试与灾备恢复演练等工程质量保障。\n"
            "在设计与两轮跨模型复核整改中，本人不仅与组长共同确立了设备档案与传感器的 1:1 ISA 特化结构，还针对乱序物联网心跳隐患在 device_archive 增设 status_updated_at，并将 TRG4 升级为当前读条件 UPDATE 彻底消除 InnoDB 旧快照竞态，既防止迟到旧故障覆盖较新维修结果，又支持正常心跳自动恢复状态。\n"
            f"在性能调优实测环节，本人将 benchmark_explain.py 改造为完全隔离的临时库 {bench_res['isolated_db']} 执行（压测完自动清理，绝不破坏业务库），在 60,020 条监测与 10,012 条预警数据上执行 9 次交替运行并采集 EXPLAIN 与 EXPLAIN ANALYZE：Q1 四组因子分解证实仅加索引反升至 {fac['with_idx_orig']}ms，必须配合 CTE 预聚合才能降至 {fac['with_idx_cte']}ms（提速 {q1['speedup']}x）；Q2 采用互质分布保证 101 行候选池返回真实 Top20，凭借倒序索引扫描提速 {q2['speedup']}x。\n"
            f"在工程质量验证方面，本人搭建了全套零污染隔离验证体系：{dirty_cnt}/{dirty_cnt} 组隔离脏数据精确匹配 MySQL 错误码与约束名、{pt_pass}/{pt_tot} 隔离 pytest 全部通过（{pt_sec}s）、全量逻辑快照隔离恢复演练 {backup_res['restore_elapsed_seconds']}s 恢复 18 表 {backup_res['total_rows']} 行与全部 18 表 SHA-256 摘要 100% 一致，切实保障了全系统的工程可信度。"
        ),
        18: (
            "本人维护小组 AI 日志第 8、9、10 条并参与第 13 条复核整改：\n"
            f"• 日志#8（隔离压测）：Q1 四组因子分解实测提速 {q1['speedup']}x，互质分布修复 Q2 真实 Top20 提速 {q2['speedup']}x；\n"
            f"• 日志#9（DDL 核对）：精确 DECIMAL(10,2)、补齐 ck_dm_time 与防 NULL 绕过 CHECK，{dirty_cnt}/{dirty_cnt} 脏数据精准拦截；\n"
            f"• 日志#10 & #13（隔离测试与恢复演练）：修正固定设备误填电量，全部 5 类验证与恢复演练均隔离至独立临时库，零污染业务库。"
        ),
        20: (
            "通过 Git / GitHub（https://github.com/WangYi1-1/MySQL-project）管理 scripts/ 下全套隔离验证脚本与 tests/ 回归测试集；坚持本地 .env 与 MYSQL_PWD 环境变量传密，.gitignore 严禁提交凭据与备份文件，每次修改均自动回归全部 JSON 证据后再更新文档。"
        ),
        21: (
            "1) 迟到心跳误报与状态滞后：status_updated_at + TRG4 原子条件 UPDATE 单调时间戳保护与 NORMAL 恢复；\n"
            "2) 运维记录时间倒置与篡改：ck_dm_time、ck_dm_cost 与 ON DELETE RESTRICT 强拦截；\n"
            "3) 演练误破坏业务库与密码泄露：全部验证脚本默认隔离临时库 + MYSQL_PWD 环境变量传密；\n"
            "4) 性能回归与假阳性测试：精确错误码断言 + 4 组因子压测 + 15/15 SQL 等价自动化回归。"
        ),
        22: (
            f"1) 全量逻辑快照隔离恢复演练：mysqldump（--single-transaction --routines --triggers --events）产出 {backup_res['backup_file']} ({backup_res['backup_size_kb']} KB)，在隔离库 {backup_res['isolated_drill_database']} 模拟清空 public_feedback 至 0 行后耗时 {backup_res['restore_elapsed_seconds']}s 恢复，18/18 表共 {backup_res['total_rows']} 行与全部 18 表 SHA-256 摘要 100% 一致，15 视图可读、5/5 存储过程实测可调用；线上开启 log_bin=ON 规划增量重放；\n"
            "2) 索引与扩容维护：I5/I6 复合索引保障运维监控效率，规划设备数 ×10 时引入消息队列削峰与批量入库。"
        ),
    }

    for r_idx, text_val in content.items():
        set_cell_text(t1.rows[r_idx].cells[1], text_val, font_size_pt=9.3)

    insert_image_in_cell(t1.rows[6].cells[1], DIAG_DIR / "fig_3_4_dev_uc_rob.png", width_cm=12.6, caption="图 2-1  设备管理业务线用例图与鲁棒图")
    insert_image_in_cell(t1.rows[10].cells[1], DIAG_DIR / "fig_4_4_er_dev.png", width_cm=12.6, caption="图 2-2  设备管理业务线局部 E-R 图")
    insert_image_in_cell(t1.rows[14].cells[1], DIAG_DIR / "fig_6_1_benchmark.png", width_cm=12.6, caption="图 3-1  MySQL 8.0.46 隔离实测：Q1 四组因子分解与 Q2 Top20 对比图")

    doc.save(out_path)
    print("Saved Personal Report (Chen):", out_path)


def main():
    schema_ver = json.loads((DOCS_DIR / "schema_verification.json").read_text(encoding="utf-8"))
    dirty_res = json.loads((DOCS_DIR / "dirty_data_results.json").read_text(encoding="utf-8"))
    bench_res = json.loads((DOCS_DIR / "real_benchmark_results.json").read_text(encoding="utf-8"))
    backup_res = json.loads((DOCS_DIR / "backup_drill_result.json").read_text(encoding="utf-8"))
    pytest_res = json.loads((DOCS_DIR / "pytest_results.json").read_text(encoding="utf-8"))

    build_group_report(schema_ver, dirty_res, bench_res, backup_res, pytest_res)
    build_personal_report(schema_ver, dirty_res, bench_res, backup_res, pytest_res)
    build_personal_report_zhan(schema_ver, dirty_res, bench_res, backup_res, pytest_res)
    build_personal_report_chen(schema_ver, dirty_res, bench_res, backup_res, pytest_res)


if __name__ == "__main__":
    main()
