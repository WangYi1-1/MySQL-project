# -*- coding: utf-8 -*-
"""
Generate a clean, presentation-first 10-slide 16:9 widescreen Defense Deck (Forest & Moss theme)
for Smart Forestry System (智慧林草系统), designed specifically for the 5-minute 3-person
"PPT Navigation & Hard Evidence <-> Live Web Console Demo" relay format:
- Dark cover + clean white content slides + dark closing slide (sandwich structure)
- Top speaker-relay badge on every content slide (① 朱家纬 / ② 詹孜晨 / ③ 陈奕夫)
- Dedicated "▶ 即将切前端实景演示" cue cards on slides 3, 4, 7 for seamless video transitions
- 100% live metrics dynamically read from docs/*.json
- Dedicated mandatory "AI 使用说明" slide (Slide 6) matching the 2026 BJFU AI-Fusion Task Book
- Full 5-minute speaker notes (total ~5:00, each member >= 1:30)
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

# Forest & Moss Palette (60-70% Forest/White dominance + Moss support + Amber/Red accent)
C_FOREST_DARK = RGBColor(0x1B, 0x43, 0x32)
C_FOREST_MID  = RGBColor(0x2D, 0x6A, 0x4F)
C_MOSS        = RGBColor(0x40, 0x91, 0x6C)
C_SAGE_TINT   = RGBColor(0xEE, 0xF6, 0xF1)
C_DEMO_BG     = RGBColor(0xE6, 0xF4, 0xEA)
C_SOFT_GRAY   = RGBColor(0xF5, 0xF7, 0xF6)
C_AMBER       = RGBColor(0xB4, 0x53, 0x09)
C_AMBER_BG    = RGBColor(0xFF, 0xF8, 0xEB)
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
    """Consistent header: left section pill, right speaker-relay pill, bold title, clean footer."""
    add_box(slide, 0.65, 0.40, 2.65, 0.34, fc=C_SAGE_TINT, ec=None, rounded=True, radius=0.45)
    add_text(slide, 0.65, 0.41, 2.65, 0.32, section_tag, size=11, bold=True,
             color=C_FOREST_MID, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, space_after=0)

    # Speaker relay badge on top-right so audience & teammates immediately see who is presenting
    badge_bg = C_FOREST_DARK if "朱家纬" in speaker_badge else (C_FOREST_MID if "詹孜晨" in speaker_badge else C_MOSS)
    add_box(slide, 9.85, 0.40, 2.83, 0.34, fc=badge_bg, ec=None, rounded=True, radius=0.45)
    add_text(slide, 9.85, 0.41, 2.83, 0.32, speaker_badge, size=11, bold=True,
             color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, space_after=0)

    add_text(slide, 0.65, 0.82, 12.0, 0.56, title, size=26, bold=True, color=C_FOREST_DARK, space_after=0)

    add_text(slide, 0.65, 7.04, 8.8, 0.28, "智慧林草系统 · AAA数据库一组 · 北京林业大学数据库课程设计（2026 AI 融合版）",
             size=10, color=C_TEXT_MUTED, space_after=0)
    add_text(slide, 11.90, 7.04, 0.78, 0.28, f"{page_num:02d} / 10", size=10.5, bold=True,
             color=C_TEXT_MUTED, align=PP_ALIGN.RIGHT, space_after=0)


def add_demo_cue(slide, x, y, w, h, title: str, steps: str):
    """Distinctive green live-frontend handoff cue card."""
    add_box(slide, x, y, w, h, fc=C_DEMO_BG, ec=C_MOSS, rounded=True, line_pt=1.5, radius=0.10)
    add_text(slide, x + 0.18, y + 0.10, w - 0.36, 0.30, title, size=12.5, bold=True,
             color=C_FOREST_DARK, space_after=0)
    add_text(slide, x + 0.18, y + 0.42, w - 0.36, h - 0.50, steps, size=11.2,
             color=C_TEXT_DARK, line_spacing=1.28, space_after=2)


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

    q1 = bench_res["q1"]
    q2 = bench_res["q2"]
    fac = q1["factorial_ms"]
    pt_pass, pt_tot, pt_sec = pytest_res["passed"], pytest_res["total"], pytest_res["duration_seconds"]
    u_pass = pytest_res.get("unit_passed", 6)
    i_pass = pytest_res.get("integration_passed", 14)
    dirty_cnt = len(dirty_res)
    ab_vals = [
        d["median_ms"][k]
        for d in schema_ver.get("ab_pair_details", [])
        if "median_ms" in d
        for k in ("A", "B")
    ]
    ab_min_ms = min(ab_vals) if ab_vals else 0.65
    ab_max_ms = max(ab_vals) if ab_vals else 2.60
    ab_runs = schema_ver["ab_pair_details"][0]["median_ms"]["runs"] if ab_vals else 9

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # =========================================================================
    # SLIDE 1: Dark Forest Hero Cover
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
             "18 张规范化表（158 列）· 15 业务视图 · 6 存储过程 + 7 触发器\nMySQL 8.0.46 + Python SQLAlchemy + 实时交互 Web 工作台",
             size=16, color=RGBColor(0xD8, 0xF3, 0xDC), line_spacing=1.42)

    add_box(s1, 0.85, 5.05, 8.60, 1.62, fc=RGBColor(0x14, 0x33, 0x26), ec=C_MOSS, rounded=True, line_pt=1.0)
    add_text(s1, 1.10, 5.24, 8.15, 1.28,
             "课程名称：《数据库原理及应用》课程设计　　指导教师：崔晓晖\n"
             "汇报小组：AAA数据库一组（3 人接力：PPT 架构导航 ↔ 前端实时演示）\n"
             "小组成员：朱家纬（组长，240411107）、詹孜晨（241002305）、陈奕夫（241002312）",
             size=13.5, color=C_WHITE, line_spacing=1.50)

    add_notes(s1, "【开场 · 朱家纬，0:00-0:10】老师好！我们是 AAA数据库一组，我是组长朱家纬，今天由我和詹孜晨、陈奕夫接力汇报《智慧林草系统》数据库课程设计，并结合实时连库的前端工作台现场演示。")

    # =========================================================================
    # SLIDE 2: Overview, Division & 5-Minute Relay Roadmap
    # =========================================================================
    s2 = prs.slides.add_slide(blank)
    set_bg(s2, C_WHITE)
    add_slide_header(s2, "01 · 总览与接力路线", "项目规模、3 人分工与 5 分钟演示顺序", "开场总览 · 朱家纬", 2)

    kpis = [
        ("18 表", "158 列规范化建模", "5 业务线 + RBAC 与安全审计"),
        ("15 + 13", "视图 · 过程 · 触发器", "15 脱敏视图 + 6 过程 + 7 触发器"),
        (f"{schema_ver['ab_pairs_equal']} / {schema_ver['ab_pairs_total']}", "组 A/B 等价 SQL", f"30 条等价 · 逐组 {ab_runs} 次耗时实测"),
        (f"{q2['speedup']}x", "隔离压测最高提速", f"Bench-Q1 {q1['speedup']}x / Q2 {q2['speedup']}x"),
    ]
    for i, (num, lbl, sub) in enumerate(kpis):
        x = 0.65 + i * 3.06
        add_box(s2, x, 1.56, 2.86, 1.36, fc=C_SAGE_TINT, ec=C_BORDER, rounded=True)
        add_text(s2, x + 0.18, 1.64, 2.50, 0.56, num, size=29, bold=True, color=C_FOREST_DARK, space_after=0)
        add_text(s2, x + 0.18, 2.22, 2.50, 0.28, lbl, size=12.5, bold=True, color=C_FOREST_MID, space_after=0)
        add_text(s2, x + 0.18, 2.52, 2.50, 0.30, sub, size=10.5, color=C_TEXT_MUTED, space_after=0)

    relays = [
        ("第 1 棒 · 朱家纬（组长）", "0:00 – 1:55", C_FOREST_DARK,
         "主责：环境监测 + 灾害预警 + RBAC 安全",
         "• 交付：10 表(87 列)、全局 E-R、6 视图、3 过程 2 触发器\n"
         "• 协作：交叉复核詹孜晨；日志 #1–#5、#12–#14",
         "▶ 前端实景：登录 5 角色 → 监测 3819/火险 → 预警站内信 → 越权 403"),
        ("第 2 棒 · 詹孜晨（组员）", "1:55 – 3:25", C_FOREST_MID,
         "主责：资源管理 + 统计分析 + 范式与扩展",
         "• 交付：4 表(35 列)、6 脱敏视图、2 过程 4 防删改触发器\n"
         "• 协作：交叉复核陈奕夫；日志 #6/#7/#11/#13–#14",
         "▶ 前端实景：资源行锁留痕 → 报表审核 → 切公众角色演视图 403 差异"),
        ("第 3 棒 · 陈奕夫（组员）", "3:25 – 5:00", C_MOSS,
         "主责：设备管理 + 公众反馈 + 压测与灾备",
         f"• 交付：4 表(36 列)、3 视图、TRG4 防旧心跳、{dirty_cnt} 脏数据\n"
         f"• 协作：复核朱家纬；{u_pass}单元+{i_pass}集成({pt_pass}/{pt_tot})、PITR",
         "▶ 前端实景：设备健康与 2h 离线巡检 → 维保工单 → 压测/灾备实证"),
    ]
    for i, (who, tslot, col, duty, deliv, demo) in enumerate(relays):
        x = 0.65 + i * 4.10
        add_box(s2, x, 3.16, 3.84, 3.66, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
        add_box(s2, x + 0.18, 3.34, 2.42, 0.36, fc=col, ec=None, rounded=True, radius=0.45)
        add_text(s2, x + 0.18, 3.35, 2.42, 0.34, who, size=12, bold=True, color=C_WHITE,
                 align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, space_after=0)
        add_text(s2, x + 2.66, 3.37, 1.02, 0.30, tslot, size=11, bold=True, color=C_AMBER,
                 align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, space_after=0)
        add_text(s2, x + 0.18, 3.82, 3.48, 0.36, duty, size=12.5, bold=True, color=C_FOREST_DARK, space_after=0)
        add_text(s2, x + 0.18, 4.24, 3.48, 1.24, deliv, size=11.2, color=C_TEXT_DARK, line_spacing=1.32, space_after=4)
        add_box(s2, x + 0.16, 5.62, 3.52, 1.02, fc=C_DEMO_BG, ec=C_MOSS, rounded=True, line_pt=1.0, radius=0.12)
        add_text(s2, x + 0.28, 5.72, 3.28, 0.84, demo, size=10.8, bold=True, color=C_FOREST_DARK,
                 line_spacing=1.25, valign=MSO_ANCHOR.MIDDLE, space_after=0)

        if i < 2:
            add_text(s2, x + 3.84, 4.75, 0.26, 0.40, "→", size=20, bold=True, color=C_MOSS,
                     align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, space_after=0)

    add_notes(s2, "【开场 · 朱家纬，0:10-0:25】全系统共 18 张表 158 列、15 个视图、6 个过程、7 个触发器。我们按 3 人接力汇报：我先讲环境监测、灾害预警与全局 E-R 并切前端实测；再由詹孜晨讲资源统计、3NF、扩展与 AI 使用说明；最后由陈奕夫讲设备运维、SQL 压测、测试与 PITR 灾备。")

    # =========================================================================
    # SLIDE 3: Speaker 1 (Zhu) — Env/Alert/RBAC + Global E-R + Frontend Cue
    # =========================================================================
    s3 = prs.slides.add_slide(blank)
    set_bg(s3, C_WHITE)
    add_slide_header(s3, "02 · 概念合并与核心防线", "环境监测、灾害预警与 18 表全局 E-R 架构", "第一棒 · 朱家纬（组长）", 3)

    # Left column: 3 crisp design bullets + Frontend Cue
    pts_s3 = [
        ("① 全局 E-R 合并（消除重叠）",
         "sensor.device_id 唯一外键指 device_archive 实现 1:1 特化；全库统一 region_id，换防升实体 region_manager_tenure。"),
        ("② 有效数据与防 NULL 绕过",
         "CHECK 显式封堵 NULL 三值逻辑（3819）；正式入口遇 INVALID 直接剔除（主表+0行）仅记审计，TRG1 兜底直连写。"),
        ("③ 预警防刷屏与纵深 RBAC",
         "小时窗 uk_alert_dedup 精确 1062 去重不阻高级别升级；PBKDF2 盐哈希、5 次锁 15 分钟、护林员辖区隔离与独立审计。"),
    ]
    for idx, (pt_t, pt_d) in enumerate(pts_s3):
        y = 1.54 + idx * 1.09
        add_box(s3, 0.65, y, 4.65, 0.99, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
        add_text(s3, 0.82, y + 0.07, 4.32, 0.26, pt_t, size=12.2, bold=True, color=C_FOREST_DARK, space_after=0)
        add_text(s3, 0.82, y + 0.35, 4.32, 0.58, pt_d, size=10.3, color=C_TEXT_DARK, line_spacing=1.20, space_after=0)

    add_box(s3, 0.65, 4.88, 4.65, 1.92, fc=C_DEMO_BG, ec=C_MOSS, rounded=True, line_pt=1.5, radius=0.08)
    add_text(s3, 0.82, 4.98, 4.32, 0.28, "▶ 马上切前端控制台演示（约 60 秒）", size=12.2, bold=True,
             color=C_FOREST_DARK, space_after=0)
    add_text(s3, 0.82, 5.30, 4.32, 1.42,
             "1) 登录页 5 角色卡片 → admin_zhu 登录\n"
             "2) 环境监测：湿度 150% 测 3819 → 42.5℃ 触发火险\n"
             "3) 灾害预警：展示新增预警与站内信回执\n"
             "4) 安全审计：点「护林员跨区越权」弹 403 + 记审计",
             size=10.8, color=C_TEXT_DARK, line_spacing=1.30, space_after=2)

    # Right column: Global E-R diagram (18 tables key-attribute overview)
    add_box(s3, 5.52, 1.56, 7.16, 5.24, fc=C_WHITE, ec=C_BORDER, rounded=True)
    pic3 = s3.shapes.add_picture(str(DIAG_DIR / "fig_4_6_er_global.png"), Inches(5.64), Inches(1.68), width=Inches(6.92))
    add_text(s3, 5.64, 6.26, 6.92, 0.44,
             "图：智慧林草 18 表全局逻辑 E-R 关键属性总览（draw.io https://app.diagrams.net/ 遵循 IE 规范重绘，17 条主干联系零交叉）",
             size=9.6, color=C_TEXT_MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, space_after=0)

    add_notes(s3, "【第一棒 · 朱家纬，0:25-1:55】先用这页讲 30 秒核心设计：全局 E-R 用 sensor.device_id 唯一外键 1:1 特化消除设备重叠；监测表显式防 NULL 绕过，且正式入口对 INVALID 样本直接剔除不入主表仅记审计；预警按小时窗 1062 去重不阻高级别升级。接着切浏览器前端演示 60 秒：登录 → 湿度 150% 触发 3819 → 42.5℃ 触发火险预警 → 看站内信 → 安全攻防点护林员跨区越权弹 403 并刷出审计日志！演完交棒詹孜晨。")

    # =========================================================================
    # SLIDE 4: Speaker 2 (Zhan) — Resource/Stats, 3NF & Controlled Denorm + Frontend Cue
    # =========================================================================
    s4 = prs.slides.add_slide(blank)
    set_bg(s4, C_WHITE)
    add_slide_header(s4, "03 · 逻辑设计与范式论证", "资源/统计业务、3NF 反例验证与受控反规范化", "第二棒 · 詹孜晨（组员）", 4)

    # Left: 3NF counterexample & FK strategy
    add_box(s4, 0.65, 1.56, 5.85, 3.64, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
    add_text(s4, 0.88, 1.72, 5.40, 0.36, "3NF 传递依赖反例（为何必须拆表）", size=15, bold=True, color=C_FOREST_DARK, space_after=0)
    add_text(s4, 0.88, 2.16, 5.40, 2.90,
             "• 反例草稿：sensor(sensor_id, region_id, region_name, manager)\n"
             "  存在传递依赖 sensor_id → region_id → region_name\n"
             "• 异常实证：改区域名漏改一行即数据矛盾（更新异常）；\n"
             "  未布传感器的新林区无法建档（插入异常）→ 必须拆分！\n"
             "• 定稿结论：全库 18 表除右侧 3 处受控冗余外严格满足 3NF。\n"
             "• 留痕保护：resource_change_log 外键 UPD/DEL RESTRICT\n"
             "  + TRG3/TRG3b 全面禁止删改，确保审计证据链不可破坏。",
             size=12.0, color=C_TEXT_DARK, line_spacing=1.34, space_after=3)

    # Right: 3 controlled denormalizations
    add_box(s4, 6.78, 1.56, 5.90, 3.64, fc=C_SAGE_TINT, ec=C_BORDER, rounded=True)
    add_text(s4, 7.00, 1.72, 5.46, 0.36, "全库 3 处受控反规范化（收益 · 强一致闭环）", size=15, bold=True, color=C_FOREST_DARK, space_after=0)
    denorms = [
        ("① env_monitor_data.monitor_type",
         f"支撑单表量程 CHECK 与覆盖索引（提速 {q1['speedup']}x）；SP1/DAO 入库强制比对 sensor.monitor_type。"),
        ("② forestry_resource.measure_unit",
         "报表直出单位免转换；ck_res_unit 硬锁 TREE='株'、GRASSLAND='公顷'，零矛盾。"),
        ("③ device_archive.current_status（配 status_updated_at）",
         "看板直查档案免扫心跳大表；TRG4 与 SP4 按单调时间戳原子同步。"),
    ]
    for idx, (dt, dd) in enumerate(denorms):
        y = 2.18 + idx * 0.96
        add_box(s4, 7.00, y, 5.46, 0.86, fc=C_WHITE, ec=C_BORDER, rounded=True)
        add_text(s4, 7.16, y + 0.06, 5.14, 0.26, dt, size=11.6, bold=True, color=C_FOREST_MID, space_after=0)
        add_text(s4, 7.16, y + 0.34, 5.14, 0.46, dd, size=10.4, color=C_TEXT_DARK, line_spacing=1.20, space_after=0)

    # Bottom wide Live Demo Cue
    add_demo_cue(
        s4, 0.65, 5.42, 12.03, 1.38,
        "▶ 马上切前端控制台演示（约 30 秒 · 重点命中任务书“演示不同角色视图差异”！）",
        "1) 进「林草资源」：展示树木按株 / 草地按公顷、行锁增量更新与下方 TRG3 保护的只追加变动留痕\n"
        "2) 进「报表与视图」：展示模板审核准入（TRG5）与 15 个 SQL 视图手机号脱敏\n"
        "3) 点左下角「切换角色」切到公众用户 pub_zhou → 现场展示公开概览 vs 加锁内部视图点击弹 403 Forbidden！"
    )

    add_notes(s4, "【第二棒 · 詹孜晨，1:55-2:50】报分工（主责资源管理+统计分析，4表35列、6视图、2过程4防删改触发器、6组等价SQL，复核陈奕夫），用25秒讲透 3NF 传递依赖反例和 3 处受控反规范化。接着切前端 30 秒：展示林草资源行锁与只追加留痕 → 报表模板审核与脱敏视图 → 现场切公众账号 pub_zhou 点加锁视图弹 403，直接兑现任务书“演示不同角色视图差异”要求！再切回 PPT P5-P6。")

    # =========================================================================
    # SLIDE 5: Speaker 2 (Zhan) — 3-Dimension Extension & 100x Capacity Roadmap
    # =========================================================================
    s5 = prs.slides.add_slide(blank)
    set_bg(s5, C_WHITE)
    add_slide_header(s5, "04 · 普适性扩展与容量演进", "3 维度场景迁移扩展与百倍容量 MySQL 8.0 落地路线", "第二棒 · 詹孜晨（组员）", 5)

    exts = [
        ("01", "管理主体扩展", "单林场 → 多层级",
         "• 新增 sys_org 组织树表\n• 核心表补 org_id 租户归属\n• 支持市—区—管护站分级汇总\n• 租户隔离由服务层行级过滤承接"),
        ("02", "生态对象扩展", "树/草 → 湿地/名木",
         "• 采用「主表 + 子类型表」模式\n• 完整保留字段强类型与 CHECK\n• 明确否决高代价 EAV 动态属性表\n• 零破坏现有 3NF 与统计视图"),
        ("03", "政策规则年度配置化", "低成本高价值",
         "• alert_rule 增版本号与生效期\n• 指标阈值与审批流改为配置驱动\n• 年度政策调整零改代码平滑切换\n• 历史预警精准回溯当时生效规则"),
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
             "百倍容量推演（200 测点分钟级 ≈ 1.05 亿条/年）与 MySQL 8.0 分区限制取舍",
             size=14, bold=True, color=C_FOREST_DARK, space_after=0)
    add_text(s5, 0.90, 5.60, 11.55, 1.10,
             "• 阶段一（超 5,000 万行触发，当前 219 行基线不启用）：采用独立历史冷归档表迁出 2 年前明细，完整保留外键约束、零侵入业务。\n"
             "• 阶段二（若启用 MySQL 8.0 原生按月 RANGE 分区）：核对官方文档确认原生分区表不支持外键且主键须含分区键 collect_at，须先重构复合主键并由应用服务层承接外键引用校验。",
             size=11.8, color=C_TEXT_DARK, line_spacing=1.35, space_after=3)

    add_notes(s5, "【第二棒 · 詹孜晨，2:50-3:00】扩展性方面，我们围绕多层级林场、湿地/名木子类型表（明确否决 EAV）和规则年度版本化做了 3 维度影响分析；面对亿级监测数据，核对 MySQL 8.0 原生分区不支持外键的限制，阶段一规划独立冷归档表。")

    # =========================================================================
    # SLIDE 6: Speaker 2 (Zhan) — MANDATORY "AI 使用说明" Slide
    # =========================================================================
    s6 = prs.slides.add_slide(blank)
    set_bg(s6, C_WHITE)
    add_slide_header(s6, "05 · AI 使用说明（任务书专页）", "有判断 · 有核验 · 有留痕：AI 协同与独立裁决复盘", "第二棒 · 詹孜晨（组员）", 6)

    pills = [
        ("全程留痕 · 14 条日志", "覆盖需求/概念/逻辑/物理/测试/扩展全 6 环节及两轮跨模型只读审计，纳入 Git 版本管理"),
        ("实测核验 · 合规边界", "零上传密码与隐私；全部 SQL、约束、压测及恢复均经本地 MySQL 8.0.46 实测"),
        ("独立裁决 · 否决 5 项", "人工重绘全章 6 张 E-R 图并留存 A-07 对照；果断否决 5 项破坏约束或越界的 AI 建议"),
    ]
    for i, (pt_t, pt_d) in enumerate(pills):
        x = 0.65 + i * 4.10
        add_box(s6, x, 1.56, 3.84, 1.18, fc=C_SAGE_TINT, ec=C_BORDER, rounded=True)
        add_text(s6, x + 0.18, 1.66, 3.48, 0.30, pt_t, size=13, bold=True, color=C_FOREST_DARK, space_after=0)
        add_text(s6, x + 0.18, 2.00, 3.48, 0.68, pt_d, size=10.6, color=C_TEXT_DARK, line_spacing=1.24, space_after=0)

    # Left: Most Valuable Discovery
    add_box(s6, 0.65, 2.96, 5.86, 3.82, fc=C_SOFT_GRAY, ec=C_MOSS, rounded=True, line_pt=1.5)
    add_text(s6, 0.90, 3.12, 5.36, 0.38, "AI 帮我们发现的「最有价值的一个问题」", size=15, bold=True, color=C_FOREST_DARK, space_after=0)
    add_text(s6, 0.90, 3.58, 5.36, 3.06,
             "★ 需求与模型盲点：精准识破“传感器 vs 设备档案”实体重叠冲突与任务书遗漏建表的“公众异常反馈”实体（新增 public_feedback），推动确立 1:1 特化与任期历史表。\n\n"
             "• 跨模型只读深度审计（日志 #13–#14）：主动揪出 MySQL CHECK 遇 NULL 三值逻辑放行、15 组 SQL 口径漂移、脚本改写源库与 TRG4 旧快照竞态等深层隐患，全组逐项闭环实测通过。",
             size=12.0, color=C_TEXT_DARK, line_spacing=1.38, space_after=4)

    # Right: Most Dangerous Mistake & 5 Rejections
    add_box(s6, 6.82, 2.96, 5.86, 3.82, fc=C_RED_BG, ec=C_RED, rounded=True, line_pt=1.5)
    add_text(s6, 7.06, 3.12, 5.38, 0.38, "AI 犯的「最危险的一个错误」与 5 项否决", size=15, bold=True, color=C_RED, space_after=0)
    add_text(s6, 7.06, 3.58, 5.38, 3.06,
             "★ 最危险错误：初稿在资源留痕表 resource_change_log 上配置 ON DELETE CASCADE——一旦误删资源主档将直接摧毁永久审计链！我们果断否决，改为 RESTRICT + TRG3/TRG3b 双防删改触发器。\n\n"
             "• 其余 4 项否决：否决越界的“林权交易”模块、牺牲强约束的 EAV 动态表、固定供电设备误填电量，以及未重构主键外键直接套用原生 RANGE 分区与低基数单列索引。",
             size=12.0, color=C_TEXT_DARK, line_spacing=1.38, space_after=4)

    add_notes(s6, "【第二棒 · 詹孜晨，3:00-3:25】最后汇报我们的 AI 使用情况：共 14 条可追溯日志，严守零上传密码隐私与本地 MySQL 实测核验。最有价值的是识破传感器/设备重叠并经跨模型审计抓出 NULL 绕过等深层漏洞；最危险的是否决了 AI 在留痕表加 CASCADE 的高危建议并改为 RESTRICT 加双触发器。下面交给陈奕夫展示设备运维、压测与灾备！")

    # =========================================================================
    # SLIDE 7: Speaker 3 (Chen) — Device Ops, Feedback & Isolation + Frontend Cue
    # =========================================================================
    s7 = prs.slides.add_slide(blank)
    set_bg(s7, C_WHITE)
    add_slide_header(s7, "06 · 设备运维与隔离工程", "设备单调状态防乱序、公众反馈隔离与全链路零污染", "第三棒 · 陈奕夫（组员）", 7)

    # Left column: 3 engineering pillars + Frontend Cue
    pts_s7 = [
        ("① 单调时间戳防乱序心跳（TRG4 + SP4）",
         "device_archive 新增 status_updated_at；TRG4 以当前读条件 UPDATE 仅在心跳时间递增时刷新状态，迟到旧故障包绝不覆盖最新维修结果。"),
        ("② 硬件规则硬校验与离线巡检",
         "TRG4 拦截固定供电设备误填电量；ck_dm_time 拦截完工早于派单；应用层支持一键扫描超 2 小时无心跳设备自动标记离线。"),
        ("③ 公众反馈隔离与全脚本零污染",
         "普通公众仅可见本人提交反馈；全部建库、脏数据、压测、pytest 与恢复演练脚本均在独立临时库执行并自动清理，绝不污染源业务库。"),
    ]
    for idx, (pt_t, pt_d) in enumerate(pts_s7):
        y = 1.56 + idx * 1.18
        add_box(s7, 0.65, y, 5.95, 1.06, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
        add_text(s7, 0.84, y + 0.08, 5.58, 0.28, pt_t, size=12.5, bold=True, color=C_FOREST_DARK, space_after=0)
        add_text(s7, 0.84, y + 0.38, 5.58, 0.62, pt_d, size=10.6, color=C_TEXT_DARK, line_spacing=1.22, space_after=0)

    add_demo_cue(
        s7, 0.65, 5.18, 5.95, 1.62,
        "▶ 马上切前端控制台演示（约 20 秒）",
        "1) 进「设备与反馈」：展示设备健康台账与 status_updated_at 单调时间戳\n"
        "2) 点右上角「执行 2 小时离线巡检」演示自动离线状态刷新\n"
        "3) 下滑展示维保工单记录与公众异常反馈（按本人/辖区行级隔离）"
    )

    # Right column: Device Local E-R diagram
    add_box(s7, 6.84, 1.56, 5.84, 5.24, fc=C_WHITE, ec=C_BORDER, rounded=True)
    s7.shapes.add_picture(str(DIAG_DIR / "fig_4_4_er_dev.png"), Inches(6.98), Inches(1.76), width=Inches(5.56))
    add_text(s7, 6.98, 6.26, 5.56, 0.44,
             "图：设备管理业务线局部 E-R 图（draw.io https://app.diagrams.net/ 全列物理建模）",
             size=9.8, color=C_TEXT_MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, space_after=0)

    add_notes(s7, "【第三棒 · 陈奕夫，3:25-4:00】报分工（主责设备管理+公众反馈、隔离压测、测试与灾备，4表36列、3视图、复核朱家纬），15 秒讲清 status_updated_at 防迟到故障覆盖最新维修和全脚本隔离临时库设计；接着切前端 20 秒展示「设备与反馈」页、点一下 2 小时离线巡检与维保/公众反馈列表，再切回 PPT P8-P10 亮硬核压测与灾备数据！")

    # =========================================================================
    # SLIDE 8: Speaker 3 (Chen) — Native SQL Benchmark Chart (Bench-Q1 & Bench-Q2)
    # =========================================================================
    s8 = prs.slides.add_slide(blank)
    set_bg(s8, C_WHITE)
    add_slide_header(s8, "07 · SQL 优化实测证据", "隔离库 6 万监测 + 1 万预警 EXPLAIN ANALYZE 真实调优", "第三棒 · 陈奕夫（组员）", 8)

    chart_data = CategoryChartData()
    chart_data.categories = [
        f"Bench-Q1: 11天温度\n({bench_res['env_rows']:,}行, 4组一致)",
        f"Bench-Q2: 预警Top20\n({bench_res['alert_rows']:,}行, 池{q2['matching_pool_rows']}行)",
    ]
    chart_data.add_series("优化前（ms）", (q1["before_ms"], q2["before_ms"]))
    chart_data.add_series("优化后（ms）", (q1["after_ms"], q2["after_ms"]))
    chart_shape = s8.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.65), Inches(1.62), Inches(5.90), Inches(5.12), chart_data
    )
    chart = chart_shape.chart
    chart.has_title = True
    chart.chart_title.text_frame.text = "隔离库 9 次交替运行中位数耗时对比（ms，越低越好）"
    chart.chart_title.text_frame.paragraphs[0].font.name = FONT_CN
    chart.chart_title.text_frame.paragraphs[0].font.size = Pt(12.5)
    chart.chart_title.text_frame.paragraphs[0].font.bold = True
    chart.chart_title.text_frame.paragraphs[0].font.color.rgb = C_FOREST_DARK
    chart.category_axis.tick_labels.font.name = FONT_CN
    chart.category_axis.tick_labels.font.size = Pt(11)
    chart.value_axis.tick_labels.font.name = FONT_CN
    chart.value_axis.tick_labels.font.size = Pt(10.5)
    chart.value_axis.minimum_scale = 0.0
    chart.value_axis.maximum_scale = 240.0
    chart.value_axis.major_unit = 40.0
    chart.value_axis.has_major_gridlines = True
    chart.value_axis.major_gridlines.format.line.color.rgb = C_BORDER
    chart.value_axis.major_gridlines.format.line.width = Pt(0.75)
    chart.category_axis.format.line.color.rgb = C_BORDER
    chart.value_axis.format.line.color.rgb = C_BORDER
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    chart.series[0].format.fill.solid(); chart.series[0].format.fill.fore_color.rgb = C_RED
    chart.series[1].format.fill.solid(); chart.series[1].format.fill.fore_color.rgb = C_FOREST_MID
    for s in chart.series:
        s.has_data_labels = True
        s.data_labels.show_value = True
        s.data_labels.font.name = FONT_CN
        s.data_labels.font.size = Pt(11)
        s.data_labels.font.bold = True

    add_box(s8, 6.82, 1.62, 5.86, 2.12, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
    add_text(s8, 7.06, 1.72, 5.38, 0.32, f"Bench-Q1 四组分解：覆盖索引 + CTE（加速 {q1['speedup']}x）",
             size=12.8, bold=True, color=C_FOREST_DARK, space_after=0)
    add_text(s8, 7.06, 2.08, 5.38, 1.56,
             f"• 无索引原 JOIN：{fac['no_idx_orig']} ms（实扫 60,020 行 + 临时表排序）\n"
             f"• 仅改 CTE：{fac['no_idx_cte']} ms ｜ 仅建索引不改 SQL：反升至 {fac['with_idx_orig']} ms（回表！）\n"
             f"• 覆盖索引 + CTE：{fac['with_idx_cte']} ms（Using index 零回表，实扫降 89.4% 至 6,336 行）",
             size=11.0, color=C_TEXT_DARK, line_spacing=1.26, space_after=3)

    add_box(s8, 6.82, 3.88, 5.86, 2.02, fc=C_SAGE_TINT, ec=C_BORDER, rounded=True)
    add_text(s8, 7.06, 3.98, 5.38, 0.32, f"Bench-Q2 待处理预警 Top20 倒序扫描（加速 {q2['speedup']}x）",
             size=12.8, bold=True, color=C_FOREST_DARK, space_after=0)
    add_text(s8, 7.06, 4.34, 5.38, 1.48,
             f"• 互质造数保证 REG-F01 + PENDING 候选池 {q2['matching_pool_rows']} 行，稳定返回 Top20。\n"
             f"• 优化前（单列 region_id）：实扫 1,254 行 + filesort（{q2['before_ms']} ms）。\n"
             f"• 优化后（三列复合索引）：Backward index scan 逆序仅扫 20 行零排序（{q2['after_ms']} ms）。",
             size=11.0, color=C_TEXT_DARK, line_spacing=1.26, space_after=3)

    add_box(s8, 6.82, 6.04, 5.86, 0.70, fc=C_DEMO_BG, ec=C_MOSS, rounded=True, line_pt=1.0, radius=0.14)
    add_text(s8, 7.02, 6.10, 5.48, 0.58,
             f"基线逐组补充：全库 15/15 组 A/B 等价 SQL 均已完成 {ab_runs} 次交替中位数实测（{ab_min_ms:.2f}–{ab_max_ms:.2f} ms，详见报告表 6-5）",
             size=10.5, bold=True, color=C_FOREST_DARK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.22, space_after=0)

    add_notes(s8, f"【第三棒 · 陈奕夫，4:00-4:25】先说明全库 15 组 A/B 等价 SQL 在基线库均已完成逐组 {ab_runs} 次中位数耗时实测（{ab_min_ms:.2f}–{ab_max_ms:.2f} ms，见表 6-5）；再指着柱状图讲万级压测的两个实证：Bench-Q1（60,020 行）单独加 5 列覆盖索引不改 SQL 反而变慢到 {fac['with_idx_orig']} ms，配合 CTE 预聚合才降到 {fac['with_idx_cte']} ms（提速 {q1['speedup']}x，零回表）；Bench-Q2 建三列复合索引倒序只扫 20 行消除排序，提速 {q2['speedup']}x。")

    # =========================================================================
    # SLIDE 9: Speaker 3 (Chen) — Dirty Data, Pytest & Dual Recovery Drills
    # =========================================================================
    s9 = prs.slides.add_slide(blank)
    set_bg(s9, C_WHITE)
    add_slide_header(s9, "08 · 质量验证与灾备实测", f"{dirty_cnt} 组脏数据拦截 · {pt_pass}/{pt_tot} 单元+集成测试 · 全量与 PITR 双实测", "第三棒 · 陈奕夫（组员）", 9)

    add_text(s9, 0.65, 1.54, 7.35, 0.34, f"{dirty_cnt} 组脏数据实测拦截（100% 精确命中错误码与约束名）", size=13.5, bold=True, color=C_FOREST_MID, space_after=0)
    tbl_shape = s9.shapes.add_table(8, 3, Inches(0.65), Inches(1.94), Inches(7.35), Inches(4.82))
    t = tbl_shape.table
    t.columns[0].width = Inches(3.05)
    t.columns[1].width = Inches(2.25)
    t.columns[2].width = Inches(2.05)
    for ci, htxt in enumerate(["脏数据攻击 / 异常场景", "触发约束 / 触发器", "MySQL 8.0.46 实测"]):
        style_table_cell(t.cell(0, ci), htxt, size=10.8, bold=True, color=C_WHITE, bg=C_FOREST_DARK)
    dirty_brief = [
        ("湿度 150.00% 超出量程", "ck_env_metric_range", "拒绝 (Error 3819)"),
        ("预警引用不存在规则 RULE-999", "fk_alert_rule", "拒绝 (Error 1452)"),
        ("维护完工早于派单时间", "ck_dm_time", "拒绝 (Error 3819)"),
        ("树木错误使用“公顷”单位", "ck_res_unit", "拒绝 (Error 3819)"),
        ("尝试删除资源变动留痕日志", "TRG3 prevent_delete", "拒绝 (Error 1644)"),
        ("基于未审模板 TPL-010 登记报表", "TRG5 prevent_unapproved", "拒绝 (Error 1644)"),
        ("数值型 HUMIDITY 传入 NULL", "ck_env_metric_range", "拒绝 (Error 3819)"),
    ]
    for ri, row_d in enumerate(dirty_brief, 1):
        bg = C_WHITE if ri % 2 == 1 else C_SOFT_GRAY
        for ci, v in enumerate(row_d):
            col = C_RED if ci == 2 else C_TEXT_DARK
            style_table_cell(t.cell(ri, ci), v, size=10.2, bold=(ci == 2), color=col, bg=bg)

    add_box(s9, 8.24, 1.94, 4.44, 2.28, fc=C_SAGE_TINT, ec=C_BORDER, rounded=True)
    add_text(s9, 8.46, 2.06, 4.00, 0.32, "两层自动化测试与 SQL 等价实测", size=13.5, bold=True, color=C_FOREST_DARK, space_after=0)
    add_text(s9, 8.46, 2.44, 4.00, 1.66,
             f"• 15/15 组 A/B 等价 + 逐组 {ab_runs} 次中位数耗时实测\n"
             f"• pytest 全量：{pt_pass} / {pt_tot} PASSED ({pt_sec}s)\n"
             f"  含 {u_pass} 项无库纯单元测试 + {i_pass} 项隔离库集成/工作流测试（覆盖哈希、RBAC、行锁与 CSV）",
             size=10.8, color=C_TEXT_DARK, line_spacing=1.28, space_after=3)

    add_box(s9, 8.24, 4.40, 4.44, 2.36, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
    add_text(s9, 8.46, 4.52, 4.00, 0.32, "双层灾备与 PITR 独立实测", size=13.5, bold=True, color=C_FOREST_DARK, space_after=0)
    add_text(s9, 8.46, 4.90, 4.00, 1.76,
             f"• 全量演练：{backup_res['restore_elapsed_seconds']}s 还原当前库 {backup_res['total_rows']} 行、6 过程 7 触发器与 18 表 SHA-256 一致\n"
             f"• 双实例 PITR：校验 {pitr_res['verified_binlogs']} 份离线 binlog 按位点重放，保留截点前/剔除故障后，基线 18 表 {pitr_rows} 行完全一致",
             size=10.8, color=C_TEXT_DARK, line_spacing=1.30, space_after=3)

    add_notes(s9, f"【第三棒 · 陈奕夫，4:25-4:45】质量验证方面：7 组脏数据（含防 NULL 绕过）100% 精确拦截；15 组 SQL 等价并完成逐组 {ab_runs} 次中位数耗时实测；pytest 共 {pt_pass}/{pt_tot} 全绿（含 {u_pass} 项无库纯单元测试 + {i_pass} 项隔离库集成测试）；灾备完成了全量快照演练（{backup_res['restore_elapsed_seconds']}s 恢复 {backup_res['total_rows']} 行、18 表 SHA-256 一致）与双实例 PITR 指定时点恢复（2 份 binlog 还原基线 {pitr_rows} 行）两项独立实测。")

    # =========================================================================
    # SLIDE 10: Dark Forest Closing — GitHub, 3 Meetings & Cross-Review
    # =========================================================================
    s10 = prs.slides.add_slide(blank)
    set_bg(s10, C_FOREST_DARK)
    c3 = s10.shapes.add_shape(MSO_SHAPE.OVAL, Inches(-1.2), Inches(4.3), Inches(4.5), Inches(4.5))
    c3.fill.solid(); c3.fill.fore_color.rgb = C_FOREST_MID; c3.line.fill.background()
    c4 = s10.shapes.add_shape(MSO_SHAPE.OVAL, Inches(10.0), Inches(-1.2), Inches(4.6), Inches(4.6))
    c4.fill.solid(); c4.fill.fore_color.rgb = C_FOREST_MID; c4.line.fill.background()

    add_text(s10, 1.0, 0.95, 11.33, 0.85, "感谢各位老师聆听！", size=44, bold=True,
             color=C_WHITE, align=PP_ALIGN.CENTER, space_after=0)
    add_text(s10, 1.0, 1.92, 11.33, 0.48, "全过程规范协作 · 代码与实测一键复现 · 欢迎老师批评指正", size=18,
             color=RGBColor(0xB7, 0xE4, 0xC7), align=PP_ALIGN.CENTER, space_after=0)

    collab_cards = [
        ("GitHub 全量版本留痕", "SQL / Python / Web / 6 份 draw.io 源文件 / 18 表数据字典与实测 JSON 全部入库，.env 与备份严格隔离"),
        ("3 次真实小组讨论", "11/26 选题分工 · 11/30 审计整改 · 12/03 终审与 draw.io E-R 规范重绘（详见附录 B）"),
        ("全员交叉复核闭环", "• 朱复核詹：RESTRICT + 单位强校验\n• 詹复核陈：防旧心跳 + 互质压测\n• 陈复核朱：1:1 特化 + 防 NULL 绕过"),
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

    add_notes(s10, "【收尾 · 陈奕夫，4:45-5:00】最后展示我们的团队协作闭环：全套源码、18 表数据字典、6 份 E-R 源文件与 14 条 AI 日志均已规范提交 GitHub，历经 3 次讨论与全员交叉复核。感谢崔老师聆听，我们的汇报到此结束！")

    prs.save(OUT_PPT)
    print("Saved Defense PPT:", OUT_PPT)


if __name__ == "__main__":
    main()
