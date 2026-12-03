# -*- coding: utf-8 -*-
"""
Generate a clean, plain-language 10-slide 16:9 widescreen Defense Deck (Forest & Moss theme)
for Smart Forestry System (智慧林草系统), tailored for 3 students presenting naturally via
"PPT Navigation <-> Live Web Console Demo" without cryptic jargon or stiff report phrasing.
"""
import json
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION

COURSE_DIR = Path(r"c:\Users\lenovo\Desktop\数据库\课设")
PROJ_DIR = COURSE_DIR / "smart_forestry_system"
DIAG_DIR = PROJ_DIR / "diagrams"
DOCS_DIR = PROJ_DIR / "docs"
OUT_PPT = COURSE_DIR / "智慧林草-答辩PPT.pptx"

C_FOREST_DARK = RGBColor(0x1B, 0x43, 0x32)
C_FOREST_MID  = RGBColor(0x2D, 0x6A, 0x4F)
C_MOSS        = RGBColor(0x40, 0x91, 0x6C)
C_SAGE_TINT   = RGBColor(0xEE, 0xF6, 0xF1)
C_DEMO_BG     = RGBColor(0xE6, 0xF4, 0xEA)
C_SOFT_GRAY   = RGBColor(0xF5, 0xF7, 0xF6)
C_AMBER       = RGBColor(0xB4, 0x53, 0x09)
C_RED         = RGBColor(0xB9, 0x1C, 0x1C)
C_RED_BG      = RGBColor(0xFE, 0xF2, 0xF2)
C_TEXT_DARK   = RGBColor(0x1F, 0x29, 0x37)
C_TEXT_MUTED  = RGBColor(0x4B, 0x55, 0x63)
C_WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
C_BORDER      = RGBColor(0xD1, 0xDF, 0xD7)

FONT_CN = "Microsoft YaHei"


def set_bg(slide, color: RGBColor):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_box(slide, x, y, w, h, fc=None, ec=None, rounded=True, line_pt=1.0, radius=0.06):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        sh.adjustments[0] = radius
    if fc is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fc
    else:
        sh.fill.background()
    if ec is not None:
        sh.line.color.rgb = ec
        sh.line.width = Pt(line_pt)
    else:
        sh.line.fill.background()
    sh.shadow.inherit = False
    return sh


def add_text(slide, x, y, w, h, text, size=14, bold=False, color=C_TEXT_DARK,
             align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, line_spacing=1.24, space_after=4):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.03)
    tf.margin_right = Inches(0.03)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    lines = text.split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after if idx < len(lines) - 1 else 0)
        r = p.add_run()
        r.text = line
        r.font.name = FONT_CN
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color
    return tb


def add_slide_header(slide, section_tag: str, title: str, speaker_badge: str, page_num: int):
    pill_w = max(2.65, min(4.8, 0.50 + sum(0.165 if ord(ch) > 127 else 0.09 for ch in section_tag)))
    add_box(slide, 0.65, 0.40, pill_w, 0.34, fc=C_SAGE_TINT, ec=None, rounded=True, radius=0.45)
    add_text(slide, 0.65, 0.41, pill_w, 0.32, section_tag, size=11, bold=True,
             color=C_FOREST_MID, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, space_after=0)

    badge_bg = C_FOREST_DARK if "朱家纬" in speaker_badge else (C_FOREST_MID if "詹孜晨" in speaker_badge else C_MOSS)
    add_box(slide, 9.85, 0.40, 2.83, 0.34, fc=badge_bg, ec=None, rounded=True, radius=0.45)
    add_text(slide, 9.85, 0.41, 2.83, 0.32, speaker_badge, size=11, bold=True,
             color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, space_after=0)

    add_text(slide, 0.65, 0.82, 12.0, 0.56, title, size=26, bold=True, color=C_FOREST_DARK, space_after=0)

    add_text(slide, 0.65, 7.04, 8.8, 0.28, "智慧林草系统 · AAA数据库一组 · 北京林业大学数据库课程设计",
             size=10, color=C_TEXT_MUTED, space_after=0)
    add_text(slide, 11.90, 7.04, 0.78, 0.28, f"{page_num:02d} / 11", size=10.5, bold=True,
             color=C_TEXT_MUTED, align=PP_ALIGN.RIGHT, space_after=0)


def add_demo_cue(slide, x, y, w, h, title: str, steps: str, body_size: float = 11.0):
    add_box(slide, x, y, w, h, fc=C_DEMO_BG, ec=C_MOSS, rounded=True, line_pt=1.5, radius=0.09)
    add_text(slide, x + 0.18, y + 0.10, w - 0.36, 0.28, title, size=12.2, bold=True,
             color=C_FOREST_DARK, space_after=0)
    add_text(slide, x + 0.18, y + 0.42, w - 0.36, h - 0.50, steps, size=body_size,
             color=C_TEXT_DARK, line_spacing=1.30, space_after=2)


def add_notes(slide, notes_text: str):
    slide.notes_slide.notes_text_frame.text = notes_text


def style_table_cell(cell, text, size=10.5, bold=False, color=C_TEXT_DARK, bg=None, align=PP_ALIGN.LEFT):
    if bg is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = bg
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.08)
    cell.margin_right = Inches(0.08)
    cell.margin_top = Inches(0.04)
    cell.margin_bottom = Inches(0.04)
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = str(text)
    r.font.name = FONT_CN
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color


def main():
    schema_ver = json.loads((DOCS_DIR / "schema_verification.json").read_text(encoding="utf-8"))
    dirty_res = json.loads((DOCS_DIR / "dirty_data_results.json").read_text(encoding="utf-8"))
    bench_res = json.loads((DOCS_DIR / "real_benchmark_results.json").read_text(encoding="utf-8"))
    backup_res = json.loads((DOCS_DIR / "backup_drill_result.json").read_text(encoding="utf-8"))
    pytest_res = json.loads((DOCS_DIR / "pytest_results.json").read_text(encoding="utf-8"))
    pitr_res = json.loads((DOCS_DIR / "pitr_verification.json").read_text(encoding="utf-8"))
    pitr_rows = sum(pitr_res["table_counts"].values())

    ab_ms_vals = [
        v for d in schema_ver.get("ab_pair_details", [])
        for v in (d.get("median_ms", {}).get("A"), d.get("median_ms", {}).get("B"))
        if v is not None
    ]
    ab_min_ms = min(ab_ms_vals) if ab_ms_vals else 0.0
    ab_max_ms = max(ab_ms_vals) if ab_ms_vals else 0.0
    ab_runs = schema_ver["ab_pair_details"][0].get("median_ms", {}).get("runs", 9)

    q1 = bench_res["q1"]
    q2 = bench_res["q2"]
    fac = q1["factorial_ms"]
    pt_pass, pt_tot, pt_sec = pytest_res["passed"], pytest_res["total"], pytest_res["duration_seconds"]
    u_pass = pytest_res.get("unit_passed", 6)
    i_pass = pytest_res.get("integration_passed", 14)
    dirty_cnt = len(dirty_res)

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # =========================================================================
    # SLIDE 1: Cover
    # =========================================================================
    s1 = prs.slides.add_slide(blank)
    set_bg(s1, C_FOREST_DARK)
    c1 = s1.shapes.add_shape(MSO_SHAPE.OVAL, Inches(9.5), Inches(-1.1), Inches(5.1), Inches(5.1))
    c1.fill.solid(); c1.fill.fore_color.rgb = C_FOREST_MID; c1.line.fill.background()
    c2 = s1.shapes.add_shape(MSO_SHAPE.OVAL, Inches(10.6), Inches(3.3), Inches(3.9), Inches(3.9))
    c2.fill.solid(); c2.fill.fore_color.rgb = C_MOSS; c2.line.fill.background()

    add_box(s1, 0.85, 1.05, 4.45, 0.44, fc=C_MOSS, ec=None, rounded=True, radius=0.45)
    add_text(s1, 0.85, 1.08, 4.45, 0.38, "北京林业大学信息学院 · 2026 AI 融合版",
             size=13, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, space_after=0)

    add_text(s1, 0.85, 1.85, 8.8, 1.45, "智慧林草系统\n数据库设计与实景演示",
             size=44, bold=True, color=C_WHITE, line_spacing=1.18, space_after=0)
    add_text(s1, 0.85, 3.60, 8.6, 0.90,
             "18 张数据表 · 15 个视图 · 6 个存储过程 · 7 个触发器\nMySQL 8.0.46 + Python + 实时连库网页工作台",
             size=16, color=RGBColor(0xD8, 0xF3, 0xDC), line_spacing=1.42)

    add_box(s1, 0.85, 5.05, 8.60, 1.62, fc=RGBColor(0x14, 0x33, 0x26), ec=C_MOSS, rounded=True, line_pt=1.0)
    add_text(s1, 1.10, 5.24, 8.15, 1.28,
             "课程名称：《数据库原理及应用》课程设计　　指导教师：崔晓晖\n"
             "汇报小组：AAA数据库一组（3 人接力：PPT 讲思路 ↔ 网页现场演示）\n"
             "小组成员：朱家纬（组长，240411107）、詹孜晨（241002305）、陈奕夫（241002312）",
             size=13.5, color=C_WHITE, line_spacing=1.50)

    add_notes(s1, "【第 1 棒 · 朱家纬，0:00-0:08】崔老师好，我们是 AAA 数据库一组，我是组长朱家纬，另外两位组员是詹孜晨和陈奕夫。今天我们三个人接力汇报一下《智慧林草系统》这个课设，先介绍整个系统能做什么、怎么分工，再边翻 PPT 边切网页演示。")

    # =========================================================================
    # SLIDE 2 (NEW): Whole-System Functional Panorama (5 Business Lines + 5 Roles)
    # =========================================================================
    s_sys = prs.slides.add_slide(blank)
    set_bg(s_sys, C_WHITE)
    add_slide_header(s_sys, "01 · 整体系统功能", "这套智慧林草系统能做什么：五大业务完整闭环", "开场总览 · 朱家纬", 2)

    modules = [
        ("01", "环境监测", "采数据 · 拦坏值", C_FOREST_DARK,
         "• 分钟级采集温湿度、烟雾、风速与林区图像\n"
         "• 支持按区域查最新测点快照与历史有效样本\n"
         "• 超量程和空值数据入库前直接拦下并留审计"),
        ("02", "灾害预警", "自动判 · 闭环处", C_FOREST_MID,
         "• 数据超阈值自动生成火险 / 旱情 / 大风预警\n"
         "• 同规则 1 小时去重不刷屏，但升级照常报\n"
         "• 站内信直达护林员，签收处置结案全跟踪"),
        ("03", "林草资源", "分计量 · 防删改", C_MOSS,
         "• 林木按「株」、草地按「公顷」分计量建档\n"
         "• 登记树种与长势，修改数量加行锁防并发错\n"
         "• 每次变动自动记入历史留痕，只能增不能删改"),
        ("04", "设备管理", "盯心跳 · 走工单", C_FOREST_MID,
         "• 管传感器和监控台账、质保期与供电方式\n"
         "• 每小时收运行心跳，防旧故障覆盖最新维修\n"
         "• 一键巡检超 2 小时离线设备，走巡检维修工单"),
        ("05", "统计与公众", "出报表 · 公开查", C_FOREST_DARK,
         "• 报表模板经审批后自动生成和下载 CSV 报表\n"
         "• 15 个业务视图按角色授权隔离，手机号脱敏\n"
         "• 公众可浏览公开生态概览、提交并追踪反馈"),
    ]
    for i, (num, title_m, sub_m, col_m, desc_m) in enumerate(modules):
        x = 0.65 + i * 2.44
        add_box(s_sys, x, 1.56, 2.26, 3.24, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
        add_box(s_sys, x, 1.56, 2.26, 0.72, fc=col_m, ec=None, rounded=True, radius=0.06)
        add_text(s_sys, x + 0.14, 1.62, 1.98, 0.34, f"{num}  {title_m}", size=13.5, bold=True, color=C_WHITE, space_after=0)
        add_text(s_sys, x + 0.14, 1.96, 1.98, 0.26, sub_m, size=10.2, color=RGBColor(0xD8, 0xF3, 0xDC), space_after=0)
        add_text(s_sys, x + 0.14, 2.40, 1.98, 2.28, desc_m, size=10.4, color=C_TEXT_DARK, line_spacing=1.32, space_after=6)
        if i < 4:
            add_text(s_sys, x + 2.26, 3.00, 0.18, 0.36, "→", size=14, bold=True, color=C_MOSS,
                     align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, space_after=0)

    add_box(s_sys, 0.65, 5.02, 12.03, 1.80, fc=C_SAGE_TINT, ec=C_MOSS, rounded=True, line_pt=1.2)
    add_text(s_sys, 0.86, 5.14, 11.60, 0.32,
             "同一套网页按 5 类用户角色自动切换权限与界面（底层的生态总览 + RBAC 权限 + 安全审计全程兜底）",
             size=12.6, bold=True, color=C_FOREST_DARK, space_after=0)

    roles_info = [
        ("系统管理员", "管账号、预警规则、设备台账、模板审核与审计"),
        ("数据管理员", "录监测数据、改林草台账、生成并发布统计报表"),
        ("区域护林员", "只看只改本人辖区的预警、资源、维保与反馈"),
        ("监管人员", "全域只读核验、查看 15 视图与全库审计流水"),
        ("公众用户", "仅看脱敏公开生态概览，提交并查本人反馈"),
    ]
    for i, (rname, rdesc) in enumerate(roles_info):
        rx = 0.86 + i * 2.34
        add_box(s_sys, rx, 5.54, 2.22, 1.12, fc=C_WHITE, ec=C_BORDER, rounded=True)
        add_text(s_sys, rx + 0.12, 5.62, 1.98, 0.28, rname, size=11.4, bold=True, color=C_FOREST_MID, space_after=0)
        add_text(s_sys, rx + 0.12, 5.92, 1.98, 0.68, rdesc, size=9.8, color=C_TEXT_DARK, line_spacing=1.22, space_after=0)

    add_notes(s_sys, "【第 1 棒 · 朱家纬，0:08-0:23】先花十来秒整体介绍一下我们这套智慧林草系统是干什么的。它围绕林场的真实业务做了 5 条完整闭环：前面靠环境监测分钟级采温湿度、烟雾、风速和图像，坏数据直接拦掉；一旦超阈值，灾害预警自动触发并给护林员发站内信闭环处置；林草资源管林木和草地台账、每次增减都留痕；设备管理盯着传感器心跳，超 2 小时没上报自动标离线走维修工单；最后统计与公众模块负责审模板出 CSV 报表，并让公众看脱敏生态概览、报异常线索。底下这 5 类角色登同一套网页，看到的菜单和能点的操作都会按权限自动隔开。")

    # =========================================================================
    # SLIDE 3: Plain-Language Overview, Division & 5-Min Relay Order
    # =========================================================================
    s2 = prs.slides.add_slide(blank)
    set_bg(s2, C_WHITE)
    add_slide_header(s2, "02 · 规模与分工", "项目规模、3 人分工与 5 分钟演示顺序", "开场总览 · 朱家纬", 3)

    # 4 crystal-clear, zero-jargon stat cards!
    kpis = [
        ("18 张数据表", "共 158 个字段", "覆盖 5 条业务线 + 账号权限审计"),
        ("15 个视图", "加 6 个过程 + 7 个触发器", "脱敏查看 + 自动预警/防删改"),
        ("15 组双写法查询", "共 30 条 SQL 全部一致", f"每组都测了 {ab_runs} 次中位数耗时"),
        (f"最快快 {q2['speedup']} 倍", "万级数据 SQL 压测", f"温度快 {q1['speedup']} 倍 · 预警快 {q2['speedup']} 倍"),
    ]
    for i, (num, lbl, sub) in enumerate(kpis):
        x = 0.65 + i * 3.06
        add_box(s2, x, 1.56, 2.86, 1.36, fc=C_SAGE_TINT, ec=C_BORDER, rounded=True)
        add_text(s2, x + 0.16, 1.68, 2.54, 0.46, num, size=22, bold=True, color=C_FOREST_DARK, space_after=0)
        add_text(s2, x + 0.16, 2.18, 2.54, 0.28, lbl, size=12.0, bold=True, color=C_FOREST_MID, space_after=0)
        add_text(s2, x + 0.16, 2.50, 2.54, 0.30, sub, size=10.2, color=C_TEXT_MUTED, space_after=0)

    relays = [
        ("第 1 棒 · 朱家纬（组长）", "0:00 – 2:00", C_FOREST_DARK,
         "线1 环境监测 + 线2 灾害预警 + 安全",
         "• 做了：10 张表、全局 E-R 图、6 个视图、3 过程、2 触发器\n"
         "• 复核：帮詹孜晨查了资源和报表；维护 AI 日志 #1–#5、#12–#14",
         "▶ 切网页演：先看「生态总览」全景 → 录入湿度 150 报错 / 42.5 出火险 → 预警与权限自检"),
        ("第 2 棒 · 詹孜晨（组员）", "2:00 – 3:30", C_FOREST_MID,
         "线3 林草资源 + 线5 统计报表(合做)",
         "• 做了：4 张表、6 个视图、2 过程、4 防删改触发器（线5统计部分）\n"
         "• 复核：帮陈奕夫查了设备；负责 3NF 论证、扩展规划与 AI 说明",
         "▶ 切网页演：资源台账与留痕 → 报表审核/生成 CSV 与 15 视图 → 切公众账号看加锁 403"),
        ("第 3 棒 · 陈奕夫（组员）", "3:30 – 5:00", C_MOSS,
         "线4 设备管理 + 线5 公众反馈(合做)",
         f"• 做了：4 张表、3 个视图、防旧心跳覆盖（线5公众反馈部分）\n"
         f"• 复核：帮组长查了预警；负责 {dirty_cnt} 脏数据、{pt_tot} 测试、压测与灾备",
         "▶ 切网页演：登 admin_zhu 看设备档案与 2 小时巡检 → 维保工单与公众反馈 → 回 PPT 讲压测"),
    ]
    for i, (who, tslot, col, duty, deliv, demo) in enumerate(relays):
        x = 0.65 + i * 4.10
        add_box(s2, x, 3.16, 3.84, 3.66, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
        add_box(s2, x + 0.18, 3.34, 2.42, 0.36, fc=col, ec=None, rounded=True, radius=0.45)
        add_text(s2, x + 0.18, 3.35, 2.42, 0.34, who, size=12, bold=True, color=C_WHITE,
                 align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, space_after=0)
        add_text(s2, x + 2.66, 3.37, 1.02, 0.30, tslot, size=11, bold=True, color=C_AMBER,
                 align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, space_after=0)
        add_text(s2, x + 0.18, 3.82, 3.48, 0.36, duty, size=11.4, bold=True, color=C_FOREST_DARK, space_after=0)
        add_text(s2, x + 0.18, 4.22, 3.48, 1.28, deliv, size=10.6, color=C_TEXT_DARK, line_spacing=1.30, space_after=4)
        add_box(s2, x + 0.16, 5.62, 3.52, 1.02, fc=C_DEMO_BG, ec=C_MOSS, rounded=True, line_pt=1.0, radius=0.12)
        add_text(s2, x + 0.28, 5.72, 3.28, 0.84, demo, size=10.3, bold=True, color=C_FOREST_DARK,
                 line_spacing=1.25, valign=MSO_ANCHOR.MIDDLE, space_after=0)

        if i < 2:
            add_text(s2, x + 3.84, 4.75, 0.26, 0.40, "→", size=20, bold=True, color=C_MOSS,
                     align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, space_after=0)

    add_notes(s2, "【第 1 棒 · 朱家纬，0:10-0:25】整个系统一共建了 18 张表、15 个视图、6 个存储过程和 7 个触发器，写了 15 组双写法等价查询，压测最快提速 3.52 倍。5 条业务线我们三人这样分：我负责第 1、2 条（环境监测、灾害预警）加登录安全；第 3 条林草资源归詹孜晨，第 4 条设备管理归陈奕夫；第 5 条统计分析与公众服务由他俩合做——詹孜晨做统计报表，陈奕夫做公众反馈和后面的压测恢复。我先讲完切网页演一遍，再交给詹孜晨和陈奕夫。")

    # =========================================================================
    # SLIDE 4: Speaker 1 (Zhu) — Plain-Language Env/Alert/Security + Global E-R
    # =========================================================================
    s3 = prs.slides.add_slide(blank)
    set_bg(s3, C_WHITE)
    add_slide_header(s3, "03 · 线 1&2 建模与防坑", "环境监测、灾害预警和 18 张表总图", "第一棒 · 朱家纬（组长）", 4)

    pts_s3 = [
        ("① 合并总图：解决传感器和设备重复",
         "传感器其实就是设备的一种，用 device_id 唯一外键做成 1 对 1 关联，不重复录台账；护林员会换防，单独拆了任期历史表不覆盖旧人。"),
        ("② 拦脏数据 + 防空值漏洞",
         "MySQL 的 CHECK 遇到空值会放行，我们显式写死数值非空和量程；正式入库遇无效样本直接剔除（主表不加行、只记审计）。"),
        ("③ 预警防刷屏 + 登录和越权拦截",
         "同一规则同一林区 1 小时只报一次，但真升温触发更高级别照常报；密码加盐存储、错 5 次锁 15 分钟、护林员只能改自己辖区。"),
    ]
    for idx, (pt_t, pt_d) in enumerate(pts_s3):
        y = 1.54 + idx * 1.09
        add_box(s3, 0.65, y, 4.65, 0.99, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
        add_text(s3, 0.82, y + 0.06, 4.32, 0.26, pt_t, size=12.0, bold=True, color=C_FOREST_DARK, space_after=0)
        add_text(s3, 0.82, y + 0.34, 4.32, 0.60, pt_d, size=10.2, color=C_TEXT_DARK, line_spacing=1.20, space_after=0)

    add_demo_cue(
        s3, 0.65, 4.88, 4.65, 1.92,
        "▶ 马上切网页现场演示（约 60 秒）",
        "1) 登 data_zhan 先看「生态总览」：五大业务线 + 实时看板\n"
        "2) 环境监测「录入监测数据」：150 报错 3819 → 42.5 出火险\n"
        "3) 灾害预警：查看刚生成的火险预警及处理闭环\n"
        "4) 安全审计：看权限矩阵 → 点①「角色权限隔离校验」弹 403",
        body_size=10.0,
    )

    add_box(s3, 5.52, 1.56, 7.16, 5.24, fc=C_WHITE, ec=C_BORDER, rounded=True)
    s3.shapes.add_picture(str(DIAG_DIR / "fig_4_6_er_global.png"), Inches(5.64), Inches(1.68), width=Inches(6.92))
    add_text(s3, 5.64, 6.26, 6.92, 0.44,
             "图：18 张表全局 E-R 总图（用 draw.io https://app.diagrams.net/ 按标准工程规范重绘）",
             size=9.8, color=C_TEXT_MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, space_after=0)

    add_notes(s3, "【第 1 棒 · 朱家纬，0:35-2:00，严格按左栏 ①→②→③ 聊完切网页】\n"
                  "①先看合并总图：传感器其实就是设备的一种，把 sensor.device_id 设成唯一外键连到设备档案上做成 1 对 1，不用重复录台账；全库统一了区域编号，护林员会换防就单独拆了任期历史表。\n"
                  "②拦脏数据+防空值：MySQL 的 CHECK 遇到空值会直接放行，我们把数值非空和量程写死了；正式入库遇到无效样本直接剔除、主表不加行、只记审计。\n"
                  "③预警防刷屏+安全：一小时只报一次不轰炸，真升温触发更高级别照常报；密码加盐错 5 次锁 15 分钟、护林员只能改自己辖区。\n"
                  "▶切网页演示（60s）：点数据管理员 data_zhan 登录 → 先停「生态总览」8 秒介绍左边五大业务线和实时看板 → 环境监测右上角点「录入监测数据」（手填湿度 150 报错 3819 → 42.5 触发火险）→ 灾害预警看记录 → 安全审计看权限矩阵并点①「角色权限隔离校验」弹 403！交棒詹孜晨。")

    # =========================================================================
    # SLIDE 4: Speaker 2 (Zhan) — Plain-Language 3NF & 3 Intentional Extra Columns
    # =========================================================================
    s4 = prs.slides.add_slide(blank)
    set_bg(s4, C_WHITE)
    add_slide_header(s4, "04 · 线 3 资源 + 线 5 统计（合做）", "林草资源、统计报表与 3NF 范式取舍", "第二棒 · 詹孜晨（组员）", 5)

    add_box(s4, 0.65, 1.56, 5.85, 3.64, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
    add_text(s4, 0.88, 1.72, 5.40, 0.36, "为什么要按 3NF 拆表？（举个反例）", size=15, bold=True, color=C_FOREST_DARK, space_after=0)
    add_text(s4, 0.88, 2.16, 5.40, 2.90,
             "• 反例：以前要是图省事，把区域名直接抄进传感器表\n"
             "  就会出现传递依赖（传感器 → 区域编号 → 区域名）\n"
             "• 出了啥问题：改区域名漏改一行数据就打架（更新异常）；\n"
             "  没装传感器的新林区根本录不进去（插入异常）→ 必须拆！\n"
             "• 拆完结果：全库除了右边 3 个故意多留的字段，全满足 3NF。\n"
             "• 留痕保护：资源变动记录表外键禁止级联删 + 两个触发器，\n"
             "  只能新增，谁都不能改也不能删。",
             size=11.8, color=C_TEXT_DARK, line_spacing=1.34, space_after=3)

    add_box(s4, 6.78, 1.56, 5.90, 3.64, fc=C_SAGE_TINT, ec=C_BORDER, rounded=True)
    add_text(s4, 7.00, 1.72, 5.46, 0.36, "故意多留的 3 个字段（查得快，且有硬锁防错）", size=14.6, bold=True, color=C_FOREST_DARK, space_after=0)
    denorms = [
        ("① 监测表留「监测类型 monitor_type」",
         f"单表就能查量程、走覆盖索引快 {q1['speedup']} 倍；入库时强制核对类型一致。"),
        ("② 资源表留「计量单位 measure_unit」",
         "报表直出单位不用转换；CHECK 锁死树木='株'、草地='公顷'，绝不混算。"),
        ("③ 设备表留「当前状态 current_status」",
         "看板直接读设备表不用扫心跳大表；触发器和维修入口按最新时间自动同步。"),
    ]
    for idx, (dt, dd) in enumerate(denorms):
        y = 2.18 + idx * 0.96
        add_box(s4, 7.00, y, 5.46, 0.86, fc=C_WHITE, ec=C_BORDER, rounded=True)
        add_text(s4, 7.16, y + 0.06, 5.14, 0.26, dt, size=11.5, bold=True, color=C_FOREST_MID, space_after=0)
        add_text(s4, 7.16, y + 0.34, 5.14, 0.46, dd, size=10.3, color=C_TEXT_DARK, line_spacing=1.20, space_after=0)

    add_demo_cue(
        s4, 0.65, 5.42, 12.03, 1.38,
        "▶ 马上切网页现场演示（约 30 秒 · 重点演示不同角色看到的视图差别！）",
        "1) 用数据管理员 data_zhan 进「林草资源」：看树木按株/草地按公顷、行锁改数量，以及只能新增不能删改的变动记录\n"
        "2) 进「报表与视图」：看报表模板必须先审核才能生成，以及 15 个 SQL 视图按角色隔离与脱敏\n"
        "3) 点左下角「切换角色」换成公众账号 pub_zhou → 看公开概览能看、内部视图全加锁，点一下直接弹 403！",
        body_size=10.6,
    )

    add_notes(s4, "【第 2 棒 · 詹孜晨，1:55-2:50】老师好，我是詹孜晨，负责第 3 条林草资源线，还和陈奕夫合做第 5 条业务线——我做统计分析与报表这部分（共 4 张表、6 个视图、2 个过程、4 个防删改触发器、6 组双写法 SQL，并复核了陈奕夫的设备模块）。\n"
                  "左栏：拿早期把区域名抄进传感器表举反例，改名漏改数据就打架、空林区也录不进去，所以必须拆表；资源变动记录表设禁止级联删再加两个触发器，只能加不能改不能删。\n"
                  "右栏：除右边这 3 个为了查得快故意多留的字段外全满足 3NF，而且这 3 个都有 CHECK 或触发器看着不会出错。\n"
                  "▶切网页（30s）：林草资源看树=株/草=公顷和留痕 → 报表与视图看审核和脱敏 → 左下角切公众账号 pub_zhou，点加锁内部视图弹 403 演示角色视图差别！")

    # =========================================================================
    # SLIDE 5: Speaker 2 (Zhan) — Plain-Language 3-Dim Extension & Big Data Plan
    # =========================================================================
    s5 = prs.slides.add_slide(blank)
    set_bg(s5, C_WHITE)
    add_slide_header(s5, "05 · 以后怎么扩容", "未来业务变大时的 3 个扩展方案与海量数据规划", "第二棒 · 詹孜晨（组员）", 6)

    exts = [
        ("01", "管理变多级", "单一林场 → 多级单位",
         "• 新增组织机构表 sys_org\n• 核心表加上所属机构编号\n• 支持市—区—管护站分级汇总\n• 后端按机构自动隔开数据"),
        ("02", "对象变丰富", "树/草 → 湿地/古树名木",
         "• 用「主表 + 子类型表」扩展\n• 保留强类型和数值范围检查\n• 不用会破坏约束的 EAV 万能表\n• 不影响现有统计视图"),
        ("03", "规则按年变", "改配置不改代码",
         "• 预警规则表加版本号和生效期\n• 每年政策调阈值只需改配置\n• 不用改代码、平滑切换新规则\n• 历史预警还能查回当时的标准"),
    ]
    for i, (num, et, esub, ed) in enumerate(exts):
        x = 0.65 + i * 4.10
        add_box(s5, x, 1.60, 3.84, 3.20, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
        add_box(s5, x + 0.20, 1.80, 0.56, 0.56, fc=C_FOREST_MID, ec=None, rounded=True, radius=0.5)
        add_text(s5, x + 0.20, 1.82, 0.56, 0.52, num, size=15, bold=True, color=C_WHITE,
                 align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, space_after=0)
        add_text(s5, x + 0.88, 1.77, 2.78, 0.32, et, size=14, bold=True, color=C_FOREST_DARK, space_after=0)
        add_text(s5, x + 0.88, 2.10, 2.78, 0.26, esub, size=11, bold=True, color=C_MOSS, space_after=0)
        add_text(s5, x + 0.22, 2.54, 3.42, 2.10, ed, size=12.0, color=C_TEXT_DARK, line_spacing=1.40, space_after=4)

    add_box(s5, 0.65, 5.06, 12.03, 1.74, fc=C_SAGE_TINT, ec=C_MOSS, rounded=True, line_pt=1.2)
    add_text(s5, 0.90, 5.20, 11.55, 0.34,
             "监测数据以后真上亿条了怎么办？（200 个测点每分钟采一次 ≈ 1.05 亿条/年）",
             size=14, bold=True, color=C_FOREST_DARK, space_after=0)
    add_text(s5, 0.90, 5.60, 11.55, 1.10,
             "• 第一步（超 5,000 万行时启用，现在测试库不启）：建一张独立的历史冷归档表，把 2 年前的旧数据定期搬过去，外键完好、业务不用改。\n"
             "• 第二步（如果以后要上 MySQL 8.0 原生按月分区）：MySQL 官方规定分区表不支持外键、且主键必须带上时间列，得先改主键再把外键校验挪到代码里。",
             size=11.6, color=C_TEXT_DARK, line_spacing=1.35, space_after=3)

    add_notes(s5, "【第 2 棒 · 詹孜晨，2:50-3:00】切回 PPT 简单说一下扩展：以后要是林场变多级、或者加湿地和名木、再或者政策阈值按年调，我们规划了组织表、子类型表和规则版本化，没用会破坏约束的 EAV 万能表；数据真上亿的话，因为 MySQL 8.0 原生分区不支持外键，第一步先用独立的冷归档表。")

    # =========================================================================
    # SLIDE 6: Speaker 2 (Zhan) — MANDATORY "AI 使用说明" Slide (Plain Language)
    # =========================================================================
    s6 = prs.slides.add_slide(blank)
    set_bg(s6, C_WHITE)
    add_slide_header(s6, "06 · AI 使用说明（必讲专页）", "我们怎么用 AI、怎么验证、否决了什么", "第二棒 · 詹孜晨（组员）", 7)

    pills = [
        ("14 条日志全留痕", "从需求、画图、建表、测试到扩展全过程记录，放进 Git 仓库随时可查"),
        ("不传隐私 · 实测为准", "没传过密码和真实隐私；AI 给的每条建议都在本地 MySQL 跑通才算数"),
        ("有判断 · 否决 5 项", "6 张 E-R 图全人工按标准重绘并留对照图；明确否决了 5 条坑人的建议"),
    ]
    for i, (pt_t, pt_d) in enumerate(pills):
        x = 0.65 + i * 4.10
        add_box(s6, x, 1.56, 3.84, 1.18, fc=C_SAGE_TINT, ec=C_BORDER, rounded=True)
        add_text(s6, x + 0.18, 1.66, 3.48, 0.30, pt_t, size=13, bold=True, color=C_FOREST_DARK, space_after=0)
        add_text(s6, x + 0.18, 2.00, 3.48, 0.68, pt_d, size=10.6, color=C_TEXT_DARK, line_spacing=1.24, space_after=0)

    add_box(s6, 0.65, 2.96, 5.86, 3.82, fc=C_SOFT_GRAY, ec=C_MOSS, rounded=True, line_pt=1.5)
    add_text(s6, 0.90, 3.12, 5.36, 0.38, "AI 帮我们发现的「最有价值的问题」", size=15, bold=True, color=C_FOREST_DARK, space_after=0)
    add_text(s6, 0.90, 3.58, 5.36, 3.06,
             "★ 补漏和拆冲突：帮我们发现任务书里其实漏建了「公众异常反馈」这张表，还指出了传感器与设备档案重叠、护林员换防覆盖旧人。\n\n"
             "• 帮着查代码漏洞：后面做交叉复查时，揪出了 MySQL CHECK 遇到 NULL 会放行、脚本改写业务库、15 组 SQL 口径微差等挺隐蔽的坑，我们全修好重测了。",
             size=12.0, color=C_TEXT_DARK, line_spacing=1.38, space_after=4)

    add_box(s6, 6.82, 2.96, 5.86, 3.82, fc=C_RED_BG, ec=C_RED, rounded=True, line_pt=1.5)
    add_text(s6, 7.06, 3.12, 5.38, 0.38, "AI 犯的「最危险的错误」和 5 项否决", size=15, bold=True, color=C_RED, space_after=0)
    add_text(s6, 7.06, 3.58, 5.38, 3.06,
             "★ 最危险错误：AI 初稿给资源变动记录表写了 ON DELETE CASCADE（级联删除）——删一条资源会把历史留痕全连带删光！我们立刻否决，改成 RESTRICT 加两个触发器防删改。\n\n"
             "• 顺手否决的另外 4 条：无关的「林权交易」模块、破坏约束的 EAV 万能表、给固定设备乱填电池电量、没改主键就直接硬上原生分区。",
             size=12.0, color=C_TEXT_DARK, line_spacing=1.38, space_after=4)

    add_notes(s6, "【第 2 棒 · 詹孜晨，3:00-3:25】最后说一下我们用 AI 的情况：全过程记了 14 条日志放在 Git 里，没传过密码和真实隐私，结论都在本地 MySQL 跑过才算数。\n"
                  "最有用的一次，是 AI 帮我们发现传感器和设备重叠、补出了漏建的公众异常反馈表，后面代码复查还揪出了 CHECK 遇 NULL 放行这种很隐蔽的漏洞。\n"
                  "最危险的一次，是 AI 一上来给资源变动记录表写了级联删除，删资源会把审计记录全删光，我们立马否决改成 RESTRICT 加双触发器防删改，也否决了林权交易、EAV、固定设备电量和直接原生分区。下面请陈奕夫讲设备、压测和测试恢复。")

    # =========================================================================
    # SLIDE 7: Speaker 3 (Chen) — Plain-Language Device Ops & Isolation
    # =========================================================================
    s7 = prs.slides.add_slide(blank)
    set_bg(s7, C_WHITE)
    add_slide_header(s7, "07 · 线 4 设备 + 线 5 公众反馈（合做）", "防止旧心跳覆盖维修、公众反馈隔离与临时库测试", "第三棒 · 陈奕夫（组员）", 8)

    pts_s7 = [
        ("① 防止迟到的旧故障覆盖最新维修",
         "设备表多记一个「状态生效时间」；昨天迟到的故障心跳今天才传进来，触发器比一下时间发现更旧就忽略，不会把刚修好的正常状态改回故障。"),
        ("② 硬件规则硬拦 + 2 小时离线巡检",
         "固定供电设备如果乱填电池电量会被直接拦住；维护完工时间早于派单时间会报错；网页支持一键扫出超 2 小时没心跳的离线设备。"),
        ("③ 公众反馈隐私 + 所有脚本不碰源库",
         "普通公众登录只能看自己提的反馈；我写的所有压测、脏数据、pytest 和恢复脚本全在独立临时库跑完自动删，绝不弄乱真实业务库。"),
    ]
    for idx, (pt_t, pt_d) in enumerate(pts_s7):
        y = 1.56 + idx * 1.18
        add_box(s7, 0.65, y, 5.95, 1.06, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
        add_text(s7, 0.84, y + 0.07, 5.58, 0.28, pt_t, size=12.4, bold=True, color=C_FOREST_DARK, space_after=0)
        add_text(s7, 0.84, y + 0.37, 5.58, 0.62, pt_d, size=10.5, color=C_TEXT_DARK, line_spacing=1.22, space_after=0)

    add_demo_cue(
        s7, 0.65, 5.18, 5.95, 1.62,
        "▶ 马上切网页现场演示（约 20 秒）",
        "1) 用系统管理员 admin_zhu 进「设备与反馈」：看每台设备当前状态和生效时间\n"
        "2) 点右上角「执行 2 小时离线巡检」演示自动标离线\n"
        "3) 点上方标签切到「巡检维修记录」和「公众异常反馈」",
        body_size=10.6,
    )

    add_box(s7, 6.84, 1.56, 5.84, 5.24, fc=C_WHITE, ec=C_BORDER, rounded=True)
    s7.shapes.add_picture(str(DIAG_DIR / "fig_4_4_er_dev.png"), Inches(6.98), Inches(1.76), width=Inches(5.56))
    add_text(s7, 6.98, 6.26, 5.56, 0.44,
             "图：设备管理局部 E-R 图（设备台账 / 每小时心跳 / 维保工单三张表）",
             size=10.0, color=C_TEXT_MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, space_after=0)

    add_notes(s7, "【第 3 棒 · 陈奕夫，3:25-4:00】老师好，我是陈奕夫，负责第 4 条设备管理线，还和詹孜晨合做第 5 条业务线——我负责公众异常反馈以及后面的 SQL 压测、测试与备份恢复（4 张表、3 个视图，复核了组长的环境预警模块）。\n"
                  "设备这块最关键是加了状态生效时间，防止昨天迟到的故障心跳覆盖刚修好的正常状态，也拦住了固定设备填电量和完工早于派单；另外我写的测试、压测、恢复脚本全在独立临时库跑完自动删。\n"
                  "▶切网页（20s）：用 admin_zhu 进设备与反馈看设备台账 → 点右上角「执行 2 小时离线巡检」→ 点上面标签切到「巡检维修记录」和「公众异常反馈」。")

    # =========================================================================
    # SLIDE 8: Speaker 3 (Chen) — Plain-Language SQL Benchmark Chart
    # =========================================================================
    s8 = prs.slides.add_slide(blank)
    set_bg(s8, C_WHITE)
    add_slide_header(s8, "08 · SQL 优化实测", "灌入 6 万监测 + 1 万预警数据，优化前后耗时实测", "第三棒 · 陈奕夫（组员）", 9)

    chart_data = CategoryChartData()
    chart_data.categories = [
        f"温度聚合压测\n({bench_res['env_rows']:,}行)",
        f"待处理预警Top20\n({bench_res['alert_rows']:,}行)",
    ]
    chart_data.add_series("优化前（ms）", (q1["before_ms"], q2["before_ms"]))
    chart_data.add_series("优化后（ms）", (q1["after_ms"], q2["after_ms"]))
    chart_shape = s8.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.65), Inches(1.62), Inches(5.90), Inches(5.12), chart_data
    )
    chart = chart_shape.chart
    chart.has_title = True
    chart.chart_title.text_frame.text = "隔离库连跑 9 遍取中位数对比（毫秒，越低越快）"
    chart.chart_title.text_frame.paragraphs[0].font.name = FONT_CN
    chart.chart_title.text_frame.paragraphs[0].font.size = Pt(12.5)
    chart.chart_title.text_frame.paragraphs[0].font.bold = True
    chart.chart_title.text_frame.paragraphs[0].font.color.rgb = C_FOREST_DARK
    chart.category_axis.tick_labels.font.name = FONT_CN
    chart.category_axis.tick_labels.font.size = Pt(11.5)
    chart.value_axis.tick_labels.font.name = FONT_CN
    chart.value_axis.tick_labels.font.size = Pt(10.5)
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    chart.series[0].format.fill.solid(); chart.series[0].format.fill.fore_color.rgb = C_RED
    chart.series[1].format.fill.solid(); chart.series[1].format.fill.fore_color.rgb = C_FOREST_MID
    for s in chart.series:
        s.has_data_labels = True
        s.data_labels.show_value = True
        s.data_labels.font.name = FONT_CN
        s.data_labels.font.size = Pt(11.5)
        s.data_labels.font.bold = True

    add_box(s8, 6.82, 1.62, 5.86, 2.12, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
    add_text(s8, 7.06, 1.72, 5.38, 0.32, f"温度查询的「反转」：快了 {q1['speedup']} 倍（Bench-Q1）",
             size=13.0, bold=True, color=C_FOREST_DARK, space_after=0)
    add_text(s8, 7.06, 2.08, 5.38, 1.56,
             f"• 优化前（无索引全表扫 6 万行）：{fac['no_idx_orig']} ms\n"
             f"• 只建 5 列覆盖索引但没改 SQL：优化器反复回表，反而变慢到 {fac['with_idx_orig']} ms！\n"
             f"• 覆盖索引 + CTE 先算完再连小表：降到 {fac['with_idx_cte']} ms（少扫 89% 且不回表）",
             size=11.0, color=C_TEXT_DARK, line_spacing=1.28, space_after=3)

    add_box(s8, 6.82, 3.88, 5.86, 2.02, fc=C_SAGE_TINT, ec=C_BORDER, rounded=True)
    add_text(s8, 7.06, 3.98, 5.38, 0.32, f"待处理预警取前 20 条：快了 {q2['speedup']} 倍（Bench-Q2）",
             size=13.0, bold=True, color=C_FOREST_DARK, space_after=0)
    add_text(s8, 7.06, 4.34, 5.38, 1.48,
             f"• 优化前（单列索引）：要扫 1,254 行再排序（filesort），耗时 {q2['before_ms']} ms。\n"
             f"• 优化后（三列复合索引）：从队尾倒着扫 20 行直接结束、不用排序，降到 {q2['after_ms']} ms。\n"
             f"• 前后返回的前 20 条结果完全一致，全程在临时库跑完不碰源库。",
             size=11.0, color=C_TEXT_DARK, line_spacing=1.28, space_after=3)

    add_box(s8, 6.82, 6.04, 5.86, 0.70, fc=C_DEMO_BG, ec=C_MOSS, rounded=True, line_pt=1.0, radius=0.14)
    add_text(s8, 7.02, 6.10, 5.48, 0.58,
             f"另外全库 15 组双写法查询也都实测了 {ab_runs} 次中位数耗时（{ab_min_ms:.2f}–{ab_max_ms:.2f} ms，详见报告表 6-5）",
             size=10.5, bold=True, color=C_FOREST_DARK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.22, space_after=0)

    add_notes(s8, f"【第 3 棒 · 陈奕夫，4:00-4:25】隔离库灌了 6 万条监测和 1 万条预警，每查 9 遍取中位数。\n"
                  f"左柱（温度查询反转）：无索引 {fac['no_idx_orig']}ms；一开始只建 5 列覆盖索引没改 SQL，优化器走小表驱动反复回表，反而变慢到 {fac['with_idx_orig']}ms！改成先用 CTE 在覆盖索引上算完再连小表，直接降到 {fac['with_idx_cte']}ms，快了 {q1['speedup']} 倍还不回表。\n"
                  f"右柱（预警 Top20）：建三列复合索引后倒着扫 20 行消掉排序，从 {q2['before_ms']}ms 降到 {q2['after_ms']}ms，快了 {q2['speedup']} 倍。")

    # =========================================================================
    # SLIDE 9: Speaker 3 (Chen) — Plain-Language Testing & Backup Drills
    # =========================================================================
    s9 = prs.slides.add_slide(blank)
    set_bg(s9, C_WHITE)
    add_slide_header(s9, "09 · 质量测试与备份恢复", f"{dirty_cnt} 种脏数据拦截 · {pt_pass}/{pt_tot} 测试全绿 · 两次恢复演练", "第三棒 · 陈奕夫（组员）", 10)

    add_text(s9, 0.65, 1.54, 7.35, 0.34, f"{dirty_cnt} 种错误数据实测拦截（全部精准命中对应的 MySQL 错误码）", size=13.2, bold=True, color=C_FOREST_MID, space_after=0)
    tbl_shape = s9.shapes.add_table(8, 3, Inches(0.65), Inches(1.94), Inches(7.35), Inches(4.82))
    t = tbl_shape.table
    t.columns[0].width = Inches(3.10)
    t.columns[1].width = Inches(2.20)
    t.columns[2].width = Inches(2.05)
    for ci, htxt in enumerate(["故意塞进去的错误数据", "拦住它的约束 / 触发器", "MySQL 实测结果"]):
        style_table_cell(t.cell(0, ci), htxt, size=10.8, bold=True, color=C_WHITE, bg=C_FOREST_DARK)
    dirty_brief = [
        ("湿度填 150%（超出 0–100%）", "量程检查 ck_env_metric_range", "拒绝 (Error 3819)"),
        ("预警填不存在的规则 RULE-999", "外键约束 fk_alert_rule", "拒绝 (Error 1452)"),
        ("维修完工时间早于派单时间", "时间检查 ck_dm_time", "拒绝 (Error 3819)"),
        ("树木的单位误填成“公顷”", "单位检查 ck_res_unit", "拒绝 (Error 3819)"),
        ("尝试删掉资源变动记录", "防删触发器 TRG3", "拒绝 (Error 1644)"),
        ("拿没审核的模板去出报表", "模板准入触发器 TRG5", "拒绝 (Error 1644)"),
        ("湿度数值故意传空值 NULL", "防空值检查 ck_env_metric_range", "拒绝 (Error 3819)"),
    ]
    for ri, row_d in enumerate(dirty_brief, 1):
        bg = C_WHITE if ri % 2 == 1 else C_SOFT_GRAY
        for ci, v in enumerate(row_d):
            col = C_RED if ci == 2 else C_TEXT_DARK
            style_table_cell(t.cell(ri, ci), v, size=10.2, bold=(ci == 2), color=col, bg=bg)

    add_box(s9, 8.24, 1.94, 4.44, 2.28, fc=C_SAGE_TINT, ec=C_BORDER, rounded=True)
    add_text(s9, 8.46, 2.06, 4.00, 0.32, "20 项自动化测试全部通过", size=13.5, bold=True, color=C_FOREST_DARK, space_after=0)
    add_text(s9, 8.46, 2.44, 4.00, 1.66,
             f"• 15 组双写法查询结果全一致、都测了耗时\n"
             f"• pytest 全量：{pt_pass} / {pt_tot} 全绿（{pt_sec} 秒）\n"
             f"  含 {u_pass} 项不连数据库的纯单元测试 + {i_pass} 项隔离库集成测试",
             size=11.0, color=C_TEXT_DARK, line_spacing=1.30, space_after=3)

    add_box(s9, 8.24, 4.40, 4.44, 2.36, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
    add_text(s9, 8.46, 4.52, 4.00, 0.32, "两次独立备份恢复演练", size=13.5, bold=True, color=C_FOREST_DARK, space_after=0)
    add_text(s9, 8.46, 4.90, 4.00, 1.76,
             f"• 全量快照恢复：{backup_res['restore_elapsed_seconds']} 秒还原 {backup_res['total_rows']} 行数据、6 过程 7 触发器，18 张表哈希全一致\n"
             f"• 指定时点恢复（PITR）：重放 {pitr_res['verified_binlogs']} 份离线 binlog，精准还原故障前的 {pitr_rows} 行",
             size=10.8, color=C_TEXT_DARK, line_spacing=1.30, space_after=3)

    add_notes(s9, f"【第 3 棒 · 陈奕夫，4:25-4:45】测试和容灾也全在隔离库跑通了：左边 7 种脏数据（包括湿度 150%、数值传空值、删留痕、未审模板）100% 命中对应的 MySQL 错误码；右边 15 组双写法 SQL 全部等价并测了中位数耗时，pytest 跑了 {pt_pass} 项全绿（{u_pass} 项不连数据库的纯单元测试 + {i_pass} 项隔离库集成测试）；备份恢复跑了两次独立演练，全量快照 {backup_res['restore_elapsed_seconds']} 秒还原 {backup_res['total_rows']} 行且 18 张表哈希全一致，双实例重放 2 份离线 binlog 做指定时点恢复精准还原故障前的 {pitr_rows} 行。")

    # =========================================================================
    # SLIDE 10: Closing — Plain-Language Teamwork & Thank You
    # =========================================================================
    s10 = prs.slides.add_slide(blank)
    set_bg(s10, C_FOREST_DARK)
    c3 = s10.shapes.add_shape(MSO_SHAPE.OVAL, Inches(-1.2), Inches(4.3), Inches(4.5), Inches(4.5))
    c3.fill.solid(); c3.fill.fore_color.rgb = C_FOREST_MID; c3.line.fill.background()
    c4 = s10.shapes.add_shape(MSO_SHAPE.OVAL, Inches(10.0), Inches(-1.2), Inches(4.6), Inches(4.6))
    c4.fill.solid(); c4.fill.fore_color.rgb = C_FOREST_MID; c4.line.fill.background()

    add_text(s10, 1.0, 0.95, 11.33, 0.85, "感谢各位老师聆听！", size=44, bold=True,
             color=C_WHITE, align=PP_ALIGN.CENTER, space_after=0)
    add_text(s10, 1.0, 1.92, 11.33, 0.48, "代码、图表与实测全已上传可复现 · 欢迎老师批评指正", size=18,
             color=RGBColor(0xB7, 0xE4, 0xC7), align=PP_ALIGN.CENTER, space_after=0)

    collab_cards = [
        ("代码全在 GitHub 可复现", "SQL、Python、网页、6 份 .drawio 源图、18 表数据字典和实测结果全已入库，密码文件严格隔离"),
        ("真实开了 3 次小组讨论", "11/26 定选题分工 · 11/30 查错整改 · 12/03 终审与 E-R 重绘（详见附录 B）"),
        ("三个人互相复核查错", "朱查詹（留痕禁删 + 树草单位）· 詹查陈（防旧心跳 + 压测造数）· 陈查朱（1对1合并 + 防空值）"),
    ]
    for i, (ct, cd) in enumerate(collab_cards):
        x = 0.95 + i * 3.88
        add_box(s10, x, 2.75, 3.64, 1.90, fc=RGBColor(0x14, 0x33, 0x26), ec=C_MOSS, rounded=True, line_pt=1.0)
        add_text(s10, x + 0.20, 2.92, 3.24, 0.34, ct, size=14, bold=True, color=RGBColor(0xD8, 0xF3, 0xDC), space_after=0)
        add_text(s10, x + 0.20, 3.34, 3.24, 1.18, cd, size=11.2, color=C_WHITE, line_spacing=1.32, space_after=0)

    add_box(s10, 0.95, 5.05, 11.40, 1.38, fc=RGBColor(0x14, 0x33, 0x26), ec=C_MOSS, rounded=True, line_pt=1.0)
    add_text(s10, 1.20, 5.20, 10.90, 1.10,
             "AAA数据库一组 · 朱家纬（组长，240411107）、詹孜晨（241002305）、陈奕夫（241002312）\n"
             "GitHub 仓库：https://github.com/WangYi1-1/MySQL-project",
             size=14, color=C_WHITE, align=PP_ALIGN.CENTER, line_spacing=1.50)

    add_notes(s10, "【第 3 棒 · 陈奕夫，4:45-5:00】最后总结一下，我们全套建表脚本、代码、网页、18 张表数据字典、6 份 E-R 源图和 14 条 AI 日志都传到了 GitHub，也开了 3 次讨论、做了全员交叉复核，随时可以一键复现。谢谢崔老师聆听，我们的汇报到此结束！")

    try:
        prs.save(OUT_PPT)
        print("Saved Defense PPT:", OUT_PPT)
    except PermissionError:
        alt = OUT_PPT.with_name("智慧林草-答辩PPT_口语新版.pptx")
        prs.save(alt)
        print("LOCKED_ORIGINAL; Saved fallback:", alt)


if __name__ == "__main__":
    main()
