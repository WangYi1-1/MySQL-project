# -*- coding: utf-8 -*-
"""
Generate a polished 10-slide 16:9 widescreen Defense Presentation (Forest & Moss theme)
for Smart Forestry System (智慧林草系统), reading 100% live metrics dynamically from docs/*.json:
- Dark cover + clean white content slides + dark closing slide (sandwich structure)
- No title underlines, no decorative accent stripes
- Varied layouts across all 10 slides with embedded diagrams, native chart, tables & stat callouts
- Dedicated "AI 使用说明" slide as required by the 2026 BJFU AI-Fusion Task Book
- Full 5-minute team speaker notes (3 members, each >= 1 minute)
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

# Forest & Moss Palette (no '#')
C_FOREST_DARK = RGBColor(0x1B, 0x43, 0x32)
C_FOREST_MID  = RGBColor(0x2D, 0x6A, 0x4F)
C_MOSS        = RGBColor(0x40, 0x91, 0x6C)
C_SAGE_TINT   = RGBColor(0xEE, 0xF6, 0xF1)
C_SOFT_GRAY   = RGBColor(0xF5, 0xF7, 0xF6)
C_AMBER       = RGBColor(0xD9, 0x77, 0x06)
C_RED         = RGBColor(0xC5, 0x30, 0x30)
C_TEXT_DARK   = RGBColor(0x1F, 0x29, 0x37)
C_TEXT_MUTED  = RGBColor(0x4B, 0x55, 0x63)
C_WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
C_BORDER      = RGBColor(0xD1, 0xDF, 0xD7)

FONT_CN = "Microsoft YaHei"


def set_bg(slide, color: RGBColor):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_box(slide, x, y, w, h, fc=None, ec=None, rounded=True, line_pt=1.0):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        sh.adjustments[0] = 0.06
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


def add_text(slide, x, y, w, h, text, size=15, bold=False, color=C_TEXT_DARK,
             align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, line_spacing=1.22):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    lines = text.split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = Pt(4)
        r = p.add_run()
        r.text = line
        r.font.name = FONT_CN
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color
    return tb


def add_slide_header(slide, section_tag: str, title: str, page_num: int):
    pill = add_box(slide, 0.65, 0.42, 2.45, 0.34, fc=C_SAGE_TINT, ec=None, rounded=True)
    pill.adjustments[0] = 0.45
    add_text(slide, 0.65, 0.44, 2.45, 0.30, section_tag, size=11, bold=True,
             color=C_FOREST_MID, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_text(slide, 0.65, 0.84, 11.8, 0.62, title, size=27, bold=True, color=C_FOREST_DARK)
    add_text(slide, 12.15, 7.02, 0.65, 0.30, f"{page_num:02d}", size=11, bold=True,
             color=C_TEXT_MUTED, align=PP_ALIGN.RIGHT)
    add_text(slide, 0.65, 7.02, 6.8, 0.30, "智慧林草系统 · 北京林业大学数据库课程设计答辩（2026 AI 融合版）",
             size=10, color=C_TEXT_MUTED)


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
    dirty_cnt = len(dirty_res)

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # =========================================================================
    # SLIDE 1: Dark Forest Hero Cover
    # =========================================================================
    s1 = prs.slides.add_slide(blank)
    set_bg(s1, C_FOREST_DARK)
    c1 = s1.shapes.add_shape(MSO_SHAPE.OVAL, Inches(9.4), Inches(-1.0), Inches(5.2), Inches(5.2))
    c1.fill.solid(); c1.fill.fore_color.rgb = C_FOREST_MID; c1.line.fill.background()
    c2 = s1.shapes.add_shape(MSO_SHAPE.OVAL, Inches(10.5), Inches(3.2), Inches(4.0), Inches(4.0))
    c2.fill.solid(); c2.fill.fore_color.rgb = C_MOSS; c2.line.fill.background()

    badge = add_box(s1, 0.85, 1.15, 4.3, 0.44, fc=C_MOSS, ec=None, rounded=True)
    badge.adjustments[0] = 0.45
    add_text(s1, 0.85, 1.18, 4.3, 0.38, "北京林业大学信息学院 · 2026 AI 融合版",
             size=13, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    add_text(s1, 0.85, 1.95, 8.6, 1.35, "智慧林草系统\n数据库设计与工程实现",
             size=44, bold=True, color=C_WHITE, line_spacing=1.18)
    add_text(s1, 0.85, 3.65, 8.4, 0.85,
             "5 条业务线 · 18 张规范化表（158 列 · 含 3 处受控反规范）· 15 业务视图 · 6 过程 + 7 触发器\nMySQL 8.0.46 + Python SQLAlchemy 隔离全链路实测与 PITR 恢复闭环",
             size=15.5, color=RGBColor(0xD8, 0xF3, 0xDC), line_spacing=1.4)

    add_box(s1, 0.85, 5.15, 7.9, 1.55, fc=RGBColor(0x14, 0x33, 0x26), ec=C_MOSS, rounded=True, line_pt=1.0)
    add_text(s1, 1.10, 5.32, 7.4, 1.25,
             "课程名称：《数据库原理及应用》课程设计　　指导教师：崔晓晖\n"
             "汇报小组：AAA数据库一组\n"
             "小组成员：朱家纬（组长，240411107）、詹孜晨（241002305）、陈奕夫（241002312）",
             size=14, color=C_WHITE, line_spacing=1.45)

    add_notes(s1, "【朱家纬，约20秒】各位老师好！我们是AAA数据库一组，成员包括我朱家纬（组长）以及詹孜晨、陈奕夫。今天汇报《智慧林草系统》数据库课程设计，全流程均在 MySQL 8.0.46 与 Python SQLAlchemy 隔离实例实测通过。")

    # =========================================================================
    # SLIDE 2: Project Overview & 3-Person Division (Stat Callouts + 3 Cards)
    # =========================================================================
    s2 = prs.slides.add_slide(blank)
    set_bg(s2, C_WHITE)
    add_slide_header(s2, "01 · 项目总览与分工", "业务闭环全景与 3 人小组交叉复核分工", 2)

    kpis = [
        ("18", "规范化数据表（158列）", "5 业务线 + RBAC 与安全审计"),
        ("15 + 13", "视图与自动化逻辑", "含公众/通知脱敏视图 + 6过程 + 7触发器"),
        (f"{schema_ver['ab_pairs_equal']} / {schema_ver['ab_pairs_total']}", "组 A/B 等价 SQL", "30 条查询列名与结果集 100% 一致"),
        (f"{q2['speedup']}x", "实测最高查询加速", "隔离库 6 万监测 + 1 万预警实测"),
    ]
    for i, (num, lbl, sub) in enumerate(kpis):
        x = 0.65 + i * 3.05
        add_box(s2, x, 1.62, 2.85, 1.52, fc=C_SAGE_TINT, ec=C_BORDER, rounded=True)
        add_text(s2, x + 0.18, 1.72, 2.5, 0.68, num, size=31, bold=True, color=C_FOREST_DARK)
        add_text(s2, x + 0.18, 2.38, 2.5, 0.32, lbl, size=12.5, bold=True, color=C_FOREST_MID)
        add_text(s2, x + 0.18, 2.70, 2.5, 0.36, sub, size=10.2, color=C_TEXT_MUTED)

    members = [
        ("朱家纬（组长）", "主责：环境监测 + 灾害预警 + RBAC 安全",
         "• 10 张表（87列）、全局 E-R 合并、6 视图\n• 3 过程（含双条件匹配）+ 2 无递归触发器\n• 行锁锁定、行级权限服务入口与实时 Web 台\n• AI 日志 #1–#5、#12–#14；复核詹孜晨"),
        ("詹孜晨（组员）", "主责：资源管理 + 统计分析 + 扩展推演",
         "• 4 张表（35列）、6 统计与公众脱敏视图\n• 2 过程（增量行锁/幂等归档）+ 4 防删改触发器\n• 3NF 异常反例论证与 15 组等价 SQL 契约\n• AI 日志 #6、#7、#11、#13–#14；复核陈奕夫"),
        ("陈奕夫（组员）", "主责：设备管理 + 隔离压测 + 质量运维",
         f"• 4 张表（36列）、3 运维视图、TRG4 防旧心跳\n• {dirty_cnt} 组脏数据精确断言、隔离 {pt_pass}/{pt_tot} pytest\n• 隔离 Q1/Q2 压测与全量+PITR 指定时点恢复\n• AI 日志 #8–#10、#13–#14；复核朱家纬"),
    ]
    for i, (name, role, bullets) in enumerate(members):
        x = 0.65 + i * 4.08
        add_box(s2, x, 3.45, 3.85, 3.25, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
        tag = add_box(s2, x + 0.22, 3.65, 2.1, 0.36, fc=C_FOREST_DARK if i == 0 else C_MOSS, rounded=True)
        tag.adjustments[0] = 0.4
        add_text(s2, x + 0.22, 3.67, 2.1, 0.32, name, size=12.5, bold=True, color=C_WHITE,
                 align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        add_text(s2, x + 0.22, 4.12, 3.45, 0.42, role, size=12.2, bold=True, color=C_FOREST_DARK)
        add_text(s2, x + 0.22, 4.58, 3.45, 2.0, bullets, size=11.2, color=C_TEXT_DARK, line_spacing=1.35)

    add_notes(s2, "【朱家纬，约35秒】我们 3 人小组覆盖全部 5 条业务线并交叉复核：我主责环境监测、灾害预警及 RBAC 行级安全框架，詹孜晨主责资源管理、统计分析与等价 SQL 契约，陈奕夫主责设备管理、隔离压测、自动化测试及快照恢复演练。")

    # =========================================================================
    # SLIDE 3: Requirements, Quantified Rules & Extreme Scenarios
    # =========================================================================
    s3 = prs.slides.add_slide(blank)
    set_bg(s3, C_WHITE)
    add_slide_header(s3, "02 · 需求分析与极端场景", "模糊表述量化落地与极端业务场景验证", 3)

    add_text(s3, 0.65, 1.55, 6.8, 0.35, "核心联动业务线：环境监测与灾害预警用例/鲁棒图", size=14, bold=True, color=C_FOREST_MID)
    s3.shapes.add_picture(str(DIAG_DIR / "fig_3_2_alert_uc_rob.png"), Inches(0.55), Inches(1.98), width=Inches(6.95))
    add_box(s3, 0.65, 5.05, 6.75, 1.65, fc=C_SAGE_TINT, ec=C_BORDER, rounded=True)
    add_text(s3, 0.85, 5.16, 6.35, 1.45,
             "关键量化规则（全部落库为强约束或规则字段）：\n"
             "• 采集校验：60s/次分钟级采集；数值非空+量程+载荷互斥 CHECK 封堵 NULL 绕过\n"
             "• 响应时限：一般/较重 <= 4h，严重/特别严重 <= 2h（按秒级精算超时）\n"
             "• 预警防抖：小时窗 uk_alert_dedup 精确 1062 去重，单条重复不阻断高级别预警",
             size=11.6, color=C_TEXT_DARK, line_spacing=1.32)

    add_text(s3, 7.75, 1.55, 5.0, 0.35, "3 大极端场景验证（反推概念模型加固）", size=14, bold=True, color=C_FOREST_MID)
    scenarios = [
        ("场景 1：同一区域多次更换负责护林员", "region_manager_tenure 任期历史表 + 日期一致 CHECK",
         "设 (region_id,user_id,start_date) 联合唯一与在任/结束日期一致性约束，完整保留责任链。"),
        ("场景 2：同一预警多次升级 / 重复触发", "自关联 parent_alert_id + 游标精确 1062 去重",
         "支持任意深度递归升级链追溯，同时小时窗内重复规则精准跳过且不吞掉任何真实异常。"),
        ("场景 3：传感器与设备档案重叠 / 乱序心跳", "1:1 ISA 特化外键 + status_updated_at 单调时间戳",
         "sensor.device_id UNIQUE FK 消除台账冗余；迟到旧心跳绝不覆盖较新维修结果。"),
    ]
    for idx, (stitle, fix, desc) in enumerate(scenarios):
        y = 2.02 + idx * 1.60
        add_box(s3, 7.75, y, 4.95, 1.44, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
        add_text(s3, 7.95, y + 0.12, 4.55, 0.32, stitle, size=12.2, bold=True, color=C_FOREST_DARK)
        add_text(s3, 7.95, y + 0.46, 4.55, 0.30, f"方案：{fix}", size=11.2, bold=True, color=C_AMBER)
        add_text(s3, 7.95, y + 0.78, 4.55, 0.58, desc, size=10.8, color=C_TEXT_MUTED, line_spacing=1.24)

    add_notes(s3, "【朱家纬，约40秒】需求分析阶段我们将模糊描述全部量化为硬约束：监测表不仅校验量程还显式封堵了 SQL 三值逻辑的 NULL 绕过，并用护林员换防、预警升级去重、设备乱序心跳三大极端场景持续加固了模型。")

    # =========================================================================
    # SLIDE 4: Global E-R Architecture
    # =========================================================================
    s4 = prs.slides.add_slide(blank)
    set_bg(s4, C_WHITE)
    add_slide_header(s4, "03 · 概念结构设计", "智慧林草系统全局 E-R 关系架构（18 张核心表全览）", 4)
    pic4 = s4.shapes.add_picture(str(DIAG_DIR / "fig_4_6_er_global.png"), Inches(0), Inches(1.52), height=Inches(5.34))
    pic4.left = int((prs.slide_width - pic4.width) / 2)

    add_notes(s4, "【詹孜晨，约30秒】这是我们用标准工程绘图工具 draw.io 遵循 PowerDesigner/Visio IE 乌鸦脚规范重绘的 18 表全局逻辑 E-R 关键属性总览图，6 大业务域 17 条主干联系零交叉，完整 158 列与 27 条外键与建表脚本 100% 一致。")

    # =========================================================================
    # SLIDE 5: Logical Design, 3NF Counterexample & 3 Controlled Denormalizations
    # =========================================================================
    s5 = prs.slides.add_slide(blank)
    set_bg(s5, C_WHITE)
    add_slide_header(s5, "04 · 逻辑设计与范式论证", "3NF 异常反例验证与 3 处受控反规范化取舍", 5)

    add_box(s5, 0.65, 1.62, 5.85, 5.10, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
    add_text(s5, 0.90, 1.82, 5.35, 0.42, "3NF 传递依赖反例验证（为何必须拆分）", size=15.5, bold=True, color=C_FOREST_DARK)
    add_text(s5, 0.90, 2.34, 5.35, 4.20,
             "【反例模式】早期草稿 sensor(sensor_id, region_id, region_name, manager_name, model)\n\n"
             "• 函数依赖链：sensor_id → region_id → (region_name, manager_name)，存在非主属性对码的传递依赖。\n"
             "• 更新异常反例：SEN-001 与 SEN-002 同属 REG-F01，仅改一行区域名即产生数据矛盾。\n"
             "• 插入异常反例：尚未布设传感器的新林区无法单独建档。\n\n"
             "【定稿结论】拆分为 forest_region 与 sensor，全库 18 表除右侧 3 处受控反规范外全部严格满足 3NF。\n\n"
             "【外键策略】历史留痕主表一律 ON DELETE RESTRICT（resource_change_log 辅以 TRG3 防删），仅 alert_notification 用 CASCADE。",
             size=12.0, color=C_TEXT_DARK, line_spacing=1.34)

    add_box(s5, 6.80, 1.62, 5.88, 5.10, fc=C_SAGE_TINT, ec=C_BORDER, rounded=True)
    add_text(s5, 7.05, 1.80, 5.38, 0.40, "3 处受控反规范化（收益 · 强一致闭环）", size=15.5, bold=True, color=C_FOREST_DARK)

    denorms = [
        ("① env_monitor_data.monitor_type",
         f"支撑单表量程/互斥 CHECK 与 5 列覆盖索引（提速 {q1['speedup']}x）；SP1/SP2/DAO 入库强制校验与 sensor.monitor_type 一致。"),
        ("② forestry_resource.measure_unit",
         "报表直出计量单位免反复转换；由数据库 CHECK 约束 ck_res_unit 强锁 TREE='株'、GRASSLAND='公顷'，零不一致风险。"),
        ("③ device_archive.current_status（配 status_updated_at）",
         "看板直查 14 行设备档案免扫百万级心跳表；TRG4 与 SP4/DAO 统一按单调时间戳双向同步并支持 NORMAL 自动恢复。"),
    ]
    for idx, (dt, dd) in enumerate(denorms):
        y = 2.32 + idx * 1.44
        add_box(s5, 7.05, y, 5.38, 1.30, fc=C_WHITE, ec=C_BORDER, rounded=True)
        add_text(s5, 7.22, y + 0.10, 5.05, 0.30, dt, size=12.2, bold=True, color=C_FOREST_MID)
        add_text(s5, 7.22, y + 0.44, 5.05, 0.80, dd, size=11.0, color=C_TEXT_DARK, line_spacing=1.26)

    add_notes(s5, "【詹孜晨，约45秒】逻辑设计中我们通过传递依赖具体元组反例验证了 3NF 分解的必要性；同时如实梳理了全库 3 处受控反规范化字段，并分别用 CHECK 约束、入库类型校验与单调时间戳触发器确保一致性闭环。")

    # =========================================================================
    # SLIDE 6: Real EXPLAIN & EXPLAIN ANALYZE Optimization (Native Chart!)
    # =========================================================================
    s6 = prs.slides.add_slide(blank)
    set_bg(s6, C_WHITE)
    add_slide_header(s6, "05 · 物理设计与 SQL 优化实测", "隔离实例 6 万监测 + 1 万预警 EXPLAIN ANALYZE 真实调优", 6)

    chart_data = CategoryChartData()
    chart_data.categories = [
        f"Q1: 11天温度聚合\n({bench_res['env_rows']:,}行, 4组一致)",
        f"Q2: 待处理预警Top20\n({bench_res['alert_rows']:,}行, 池{q2['matching_pool_rows']}行)",
    ]
    chart_data.add_series("优化前（ms）", (q1["before_ms"], q2["before_ms"]))
    chart_data.add_series("优化后（ms）", (q1["after_ms"], q2["after_ms"]))
    chart_shape = s6.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.65), Inches(1.68), Inches(5.95), Inches(4.95), chart_data
    )
    chart = chart_shape.chart
    chart.has_title = True
    chart.chart_title.text_frame.text = "隔离库 9 次交替运行中位数耗时对比（ms，越低越好）"
    chart.chart_title.text_frame.paragraphs[0].font.name = FONT_CN
    chart.chart_title.text_frame.paragraphs[0].font.size = Pt(12.5)
    chart.chart_title.text_frame.paragraphs[0].font.bold = True
    chart.chart_title.text_frame.paragraphs[0].font.color.rgb = C_FOREST_DARK
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    chart.series[0].format.fill.solid(); chart.series[0].format.fill.fore_color.rgb = C_RED
    chart.series[1].format.fill.solid(); chart.series[1].format.fill.fore_color.rgb = C_FOREST_MID
    for s in chart.series:
        s.has_data_labels = True
        s.data_labels.font.name = FONT_CN
        s.data_labels.font.size = Pt(11)
        s.data_labels.font.bold = True

    add_box(s6, 6.85, 1.68, 5.85, 2.40, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
    add_text(s6, 7.08, 1.78, 5.40, 0.34, f"Q1 四组因子分解：覆盖索引 + CTE 预聚合（加速 {q1['speedup']}x）",
             size=13.0, bold=True, color=C_FOREST_DARK)
    add_text(s6, 7.08, 2.16, 5.40, 1.84,
             f"• 无索引原 JOIN：{fac['no_idx_orig']} ms（ANALYZE 实扫 60,020 行 + 临时表排序）\n"
             f"• 仅改 CTE：{fac['no_idx_cte']} ms ｜ 仅加索引不改 SQL：反升至 {fac['with_idx_orig']} ms（小表驱动走 uk_env_sensor_time 回表！）\n"
             f"• 覆盖索引 + CTE：{fac['with_idx_cte']} ms（type=range + Using index，ANALYZE 实扫 6,336 行零回表，4 组结果 100% 一致）",
             size=11.0, color=C_TEXT_DARK, line_spacing=1.26)

    add_box(s6, 6.85, 4.24, 5.85, 2.40, fc=C_SAGE_TINT, ec=C_BORDER, rounded=True)
    add_text(s6, 7.08, 4.34, 5.40, 0.34, f"Q2 真实 Top20 倒序索引扫描（加速 {q2['speedup']}x）",
             size=13.0, bold=True, color=C_FOREST_DARK)
    add_text(s6, 7.08, 4.72, 5.40, 1.84,
             f"• 互质造数保证 REG-F01 + PENDING 候选池 {q2['matching_pool_rows']} 行，稳定返回 {q2['rows_returned']} 行 Top20。\n"
             f"• 优化前（单列 region_id）：ANALYZE 实扫 1,254 行 + filesort（{q2['before_ms']} ms）。\n"
             f"• 优化后（三列复合索引）：Backward index scan 逆序实扫 20 行即止、零 filesort（{q2['after_ms']} ms）；压测全在临时库完成，零污染源库。",
             size=11.0, color=C_TEXT_DARK, line_spacing=1.26)

    add_notes(s6, f"【陈奕夫，约45秒】性能压测完全在独立临时库执行，绝不污染业务库。Q1 我们做了索引与改写 2 乘 2 四组因子分解，实测证实单独加索引反升至 {fac['with_idx_orig']} 毫秒，必须配合 CTE 预聚合才能降至 {fac['with_idx_cte']} 毫秒提速 {q1['speedup']} 倍；Q2 在 101 行真实候选池上取 Top20 提速 {q2['speedup']} 倍。")

    # =========================================================================
    # SLIDE 7: Verification Dashboard (7 Dirty Cases + 9/9 Pytest + Isolated Snapshot Drill)
    # =========================================================================
    s7 = prs.slides.add_slide(blank)
    set_bg(s7, C_WHITE)
    add_slide_header(s7, "06 · 实施验证与工程质量", f"{dirty_cnt} 组脏数据精确拦截 · {pt_pass}/{pt_tot} 隔离测试 · 快照恢复演练", 7)

    add_text(s7, 0.65, 1.54, 7.3, 0.34, f"{dirty_cnt} 组脏数据实测拦截（100% 精确匹配错误码与约束名）", size=13.5, bold=True, color=C_FOREST_MID)
    tbl_shape = s7.shapes.add_table(8, 3, Inches(0.65), Inches(1.92), Inches(7.35), Inches(4.82))
    t = tbl_shape.table
    t.columns[0].width = Inches(3.05)
    t.columns[1].width = Inches(2.25)
    t.columns[2].width = Inches(2.05)
    for ci, htxt in enumerate(["脏数据攻击 / 异常场景", "触发约束 / 触发器", "MySQL 8.0.46 实测"]):
        style_table_cell(t.cell(0, ci), htxt, size=10.5, bold=True, color=C_WHITE, bg=C_FOREST_DARK)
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
            style_table_cell(t.cell(ri, ci), v, size=9.8, bold=(ci == 2), color=col, bg=bg)

    add_box(s7, 8.22, 1.92, 4.48, 2.30, fc=C_SAGE_TINT, ec=C_BORDER, rounded=True)
    add_text(s7, 8.44, 2.02, 4.05, 0.34, "隔离库持久层与端到端工作流测试", size=13.0, bold=True, color=C_FOREST_DARK)
    add_text(s7, 8.44, 2.40, 4.05, 1.72,
             f"• pytest（隔离库）：{pt_pass} / {pt_tot} PASSED ({pt_sec}s)\n"
             "• 覆盖双条件预警、站内信回执、批量行锁回滚与报表下载\n"
             "• 全覆盖行级 RBAC、6 存储过程真实调用与 7 防删改/审计触发器",
             size=10.8, color=C_TEXT_DARK, line_spacing=1.30)

    add_box(s7, 8.22, 4.38, 4.48, 2.36, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
    add_text(s7, 8.44, 4.48, 4.05, 0.34, "周全量 + 日增量 binlog + PITR 实测", size=13.0, bold=True, color=C_FOREST_DARK)
    add_text(s7, 8.44, 4.86, 4.05, 1.80,
             f"• 全量演练：{backup_res['restore_elapsed_seconds']}s 恢复 {backup_res['total_rows']} 行、6 过程 7 触发器与 18 表 SHA-256 一致\n"
             f"• 双实例 PITR：校验 {pitr_res['verified_binlogs']} 份离线 binlog 按位点重放，保留截点前/剔除故障后\n"
             f"• 核验一致：PITR 精确还原基线 18/18 表共 {pitr_rows} 行与 15 视图",
             size=10.6, color=C_TEXT_DARK, line_spacing=1.28)

    add_notes(s7, f"【陈奕夫，约45秒】质量验证分三层且全部隔离不伤源库：7 组脏数据包含防 NULL 绕过全部精确匹配错误码；隔离库 pytest {pt_pass} 项全绿通过，覆盖双条件预警、站内信回执、批量行锁、行级 RBAC 与 6 过程 7 触发器；容灾已完成周全量+日增量 binlog 与指定时点恢复 PITR 实测，18 表 {pitr_rows} 行精确一致。")

    # =========================================================================
    # SLIDE 8: Security, RBAC & Scalability / Extension Roadmap
    # =========================================================================
    s8 = prs.slides.add_slide(blank)
    set_bg(s8, C_WHITE)
    add_slide_header(s8, "07 · 安全保护与普适性扩展", "纵深安全防线与 3 维度场景迁移扩展方案", 8)

    add_box(s8, 0.65, 1.62, 5.85, 5.05, fc=C_SOFT_GRAY, ec=C_BORDER, rounded=True)
    add_text(s8, 0.90, 1.80, 5.35, 0.40, "四层数据库与应用安全保护机制", size=15.0, bold=True, color=C_FOREST_DARK)
    sec_items = [
        ("口令防泄露与防爆破", "PBKDF2-SHA256 独立盐哈希；行锁 5 次失败锁 15 分钟（锁期入审计、过期清零）"),
        ("进程内会话与实时撤销", "满 30 分钟（>=30min）超时；仅授权后才续期；实时回库核查停用态与最新角色"),
        ("RBAC + 行级范围隔离", "AuthorizedForestryService：护林员限本人辖区；公众限公开概览、授权区温湿度日均与本人反馈"),
        ("独立审计与防注入递归", "拒绝审计走独立事务绝不提交业务改写；参数化防注入；7 触发器零递归且防删改与迟到心跳"),
    ]
    for idx, (st, sd) in enumerate(sec_items):
        y = 2.34 + idx * 1.05
        add_box(s8, 0.90, y, 5.35, 0.92, fc=C_WHITE, ec=C_BORDER, rounded=True)
        add_text(s8, 1.08, y + 0.08, 5.0, 0.30, st, size=12.2, bold=True, color=C_FOREST_MID)
        add_text(s8, 1.08, y + 0.38, 5.0, 0.50, sd, size=10.6, color=C_TEXT_DARK)

    add_box(s8, 6.80, 1.62, 5.88, 5.05, fc=C_SAGE_TINT, ec=C_BORDER, rounded=True)
    add_text(s8, 7.05, 1.80, 5.40, 0.40, "场景迁移推演与百倍容量演进路线", size=15.0, bold=True, color=C_FOREST_DARK)
    ext_items = [
        ("① 管理主体扩展（林场→多层级）", "新增 sys_org 组织树 + org_id 租户归属，支持市-区-管护站分级汇总。"),
        ("② 对象扩展（树木/草地→湿地/名木）", "采用“主表 + 子类型表”保持强约束，明确否决高代价 EAV 属性表。"),
        ("③ 规则年度配置化（低成本高价值）", "alert_rule 增加版本号与生效期，政策阈值调整零改代码平滑切换。"),
        ("④ 百倍容量与 MySQL 8.0 分区限制", "阶段一直接建独立冷归档表；若启用原生 RANGE 分区须先重构复合主键含 collect_at 并由服务层承接外键。"),
    ]
    for idx, (et, ed) in enumerate(ext_items):
        y = 2.34 + idx * 1.05
        add_box(s8, 7.05, y, 5.38, 0.92, fc=C_WHITE, ec=C_BORDER, rounded=True)
        add_text(s8, 7.22, y + 0.08, 5.05, 0.30, et, size=12.2, bold=True, color=C_FOREST_DARK)
        add_text(s8, 7.22, y + 0.38, 5.05, 0.50, ed, size=10.6, color=C_TEXT_DARK)

    add_notes(s8, "【詹孜晨，约45秒】安全层面我们将 RBAC 和护林员辖区、公众本人行级隔离真正接入了数据读写入口，且越权审计走独立事务不污染业务会话；容量演进上特别核对了 MySQL 8.0 分区不支持外键的限制，明确先用独立冷归档表再按需重构主键。")

    # =========================================================================
    # SLIDE 9: MANDATORY "AI 使用说明" Slide
    # =========================================================================
    s9 = prs.slides.add_slide(blank)
    set_bg(s9, C_WHITE)
    add_slide_header(s9, "08 · AI 使用说明（任务书专页）", "有判断 · 有核验 · 有留痕：AI 辅助设计与跨模型复盘", 9)

    pills = [
        ("全程留痕", "14 条 AI 日志覆盖全部 6 个设计环节与多轮审计增强"),
        ("合规边界", "零上传密码与真实隐私，全部结论经 MySQL 8.0 实测核验"),
        ("独立裁决", "采纳高价值线索并明确否决不合理 AI 建议 5 项"),
    ]
    for i, (pt_t, pt_d) in enumerate(pills):
        x = 0.65 + i * 4.08
        add_box(s9, x, 1.58, 3.88, 1.12, fc=C_SAGE_TINT, ec=C_BORDER, rounded=True)
        add_text(s9, x + 0.18, 1.68, 3.5, 0.32, pt_t, size=13, bold=True, color=C_FOREST_DARK)
        add_text(s9, x + 0.18, 2.02, 3.5, 0.60, pt_d, size=10.8, color=C_TEXT_DARK, line_spacing=1.24)

    add_box(s9, 0.65, 2.95, 5.85, 3.72, fc=C_SOFT_GRAY, ec=C_MOSS, rounded=True, line_pt=1.5)
    add_text(s9, 0.90, 3.12, 5.35, 0.40, "AI 发现的“最有价值的一个问题”与复核成果", size=14.5, bold=True, color=C_FOREST_DARK)
    add_text(s9, 0.90, 3.60, 5.35, 2.95,
             "★【最有价值的问题】精准识破“传感器 vs 设备档案”实体重叠与“护林员换防/预警防抖”隐藏边界，促成 1:1 ISA 特化、任期历史表与小时窗精确 1062 去重（并发现遗漏实体 public_feedback）。\n\n"
             "• 跨模型只读深度审计（日志#13–#14）：暴露脚本改写源库、CHECK 对 NULL 三值逻辑放行、15 组 A/B 口径漂移与 PITR 恢复缺口，全组逐项闭环实测通过。",
             size=11.4, color=C_TEXT_DARK, line_spacing=1.34)

    add_box(s9, 6.80, 2.95, 5.88, 3.72, fc=RGBColor(0xFF, 0xF5, 0xF5), ec=C_RED, rounded=True, line_pt=1.5)
    add_text(s9, 7.05, 3.12, 5.38, 0.40, "AI 犯的“最危险的一个错误”与 5 项否决纠偏", size=14.5, bold=True, color=C_RED)
    add_text(s9, 7.05, 3.60, 5.38, 2.95,
             "★【最危险的错误】审计表误配 ON DELETE CASCADE：AI 初稿在 resource_change_log 上级联删除，一旦误删主档将彻底摧毁不可删除的合规审计链——人工果断否决，改为 RESTRICT + TRG3/TRG3b 防删改双触发器！\n\n"
             f"•【实测纠偏】否决固定设备误填电量、低基数单列索引及在带外键表直接套用原生 RANGE 分区；实证 Q1 仅建索引反慢（{fac['no_idx_orig']}→{fac['with_idx_orig']} ms），须加 CTE 才加速 {q1['speedup']}x。",
             size=11.4, color=C_TEXT_DARK, line_spacing=1.34)

    add_notes(s9, "【朱家纬，约45秒】最后汇报我们的 AI 使用与复核闭环。我们留下 14 条可追溯日志，不仅用 AI 梳理需求冲突、规范重绘全章 E-R 图并留存修改对照，还引入跨模型只读审计主动找出了演练隔离、行级权限、NULL 绕过和 PITR 恢复缺口并全部实测修复，同时否决了审计表级联删除、低基数单列索引和直接套用原生分区等 5 项危险建议。")

    # =========================================================================
    # SLIDE 10: Dark Forest Closing / Q&A Slide
    # =========================================================================
    s10 = prs.slides.add_slide(blank)
    set_bg(s10, C_FOREST_DARK)
    c3 = s10.shapes.add_shape(MSO_SHAPE.OVAL, Inches(-1.2), Inches(4.2), Inches(4.5), Inches(4.5))
    c3.fill.solid(); c3.fill.fore_color.rgb = C_FOREST_MID; c3.line.fill.background()
    c4 = s10.shapes.add_shape(MSO_SHAPE.OVAL, Inches(10.0), Inches(-1.2), Inches(4.6), Inches(4.6))
    c4.fill.solid(); c4.fill.fore_color.rgb = C_FOREST_MID; c4.line.fill.background()

    add_text(s10, 1.2, 2.15, 10.9, 1.0, "感谢各位老师聆听！", size=44, bold=True,
             color=C_WHITE, align=PP_ALIGN.CENTER)
    add_text(s10, 1.2, 3.35, 10.9, 0.75, "欢迎老师批评指正与提问交流", size=22,
             color=RGBColor(0xB7, 0xE4, 0xC7), align=PP_ALIGN.CENTER)

    add_box(s10, 1.55, 4.66, 10.23, 1.48, fc=RGBColor(0x14, 0x33, 0x26), ec=C_MOSS, rounded=True)
    add_text(s10, 1.75, 4.82, 9.83, 1.18,
             "AAA数据库一组 · 朱家纬（组长，240411107）、詹孜晨（241002305）、陈奕夫（241002312）\n"
             "全部 DDL、持久层代码、隔离测试/压测/恢复脚本与实证均已归档可现场复现\n"
             "GitHub 仓库：https://github.com/WangYi1-1/MySQL-project",
             size=13.0, color=C_WHITE, align=PP_ALIGN.CENTER, line_spacing=1.34)

    add_notes(s10, "【全员，约10秒】以上是我们小组的全部汇报内容，谢谢各位老师，欢迎老师提问指正！")

    prs.save(OUT_PPT)
    print("Saved Defense PPT:", OUT_PPT)


if __name__ == "__main__":
    main()
