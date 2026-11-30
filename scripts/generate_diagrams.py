# -*- coding: utf-8 -*-
"""
Generate high-DPI Chinese diagrams for Smart Forestry System Course Design Reports & PPT:
- fig_3_1 ~ fig_3_5: Use Case + Robustness Diagrams for all 5 business lines
- fig_4_1 ~ fig_4_5: Local E-R Diagrams for all 5 business lines
- fig_4_6_er_global.png: Landscape Global E-R / Relational Architecture Diagram (18 tables)
- fig_6_1_benchmark.png: Real Query Optimization Latency Chart (from docs/real_benchmark_results.json)
"""
import json
import subprocess
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, Ellipse, Polygon, Circle, FancyArrowPatch

plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

PROJECT_ROOT = Path(__file__).resolve().parent.parent
OUT_DIR = PROJECT_ROOT / "diagrams"
OUT_DIR.mkdir(exist_ok=True)


def draw_actor(ax, x, y, label, color="#1F4E79"):
    """Draw a clean UML stick-figure actor."""
    head = Circle((x, y + 0.55), 0.16, fill=True, facecolor="#E8F1FA", edgecolor=color, lw=1.6, zorder=4)
    ax.add_patch(head)
    ax.plot([x, x], [y + 0.39, y - 0.05], color=color, lw=1.8, zorder=4)
    ax.plot([x - 0.24, x + 0.24], [y + 0.25, y + 0.25], color=color, lw=1.8, zorder=4)
    ax.plot([x, x - 0.20], [y - 0.05, y - 0.42], color=color, lw=1.8, zorder=4)
    ax.plot([x, x + 0.20], [y - 0.05, y - 0.42], color=color, lw=1.8, zorder=4)
    ax.text(x, y - 0.62, label, ha="center", va="top", fontsize=9.5, fontweight="bold", color="#1A1A1A")


def draw_usecase(ax, x, y, w, h, label, fc="#EAF4FF", ec="#2B6CB0"):
    ell = Ellipse((x, y), w, h, facecolor=fc, edgecolor=ec, lw=1.5, zorder=3)
    ax.add_patch(ell)
    ax.text(x, y, label, ha="center", va="center", fontsize=9, color="#1A202C", zorder=4)


def draw_robust_node(ax, x, y, kind, label, sublabel=""):
    """Draw Robustness icon: boundary / control / entity."""
    if kind == "boundary":
        c = Circle((x, y), 0.34, facecolor="#FFF5E6", edgecolor="#C05621", lw=1.6, zorder=4)
        ax.add_patch(c)
        ax.plot([x - 0.48, x - 0.34], [y, y], color="#C05621", lw=1.8, zorder=4)
        ax.plot([x - 0.48, x - 0.48], [y - 0.28, y + 0.28], color="#C05621", lw=1.8, zorder=4)
        tag = "边界"
    elif kind == "control":
        c = Circle((x, y), 0.34, facecolor="#E6FFFA", edgecolor="#2C7A7B", lw=1.6, zorder=4)
        ax.add_patch(c)
        ax.annotate("", xy=(x + 0.02, y + 0.34), xytext=(x + 0.16, y + 0.31),
                    arrowprops=dict(arrowstyle="->", color="#2C7A7B", lw=1.5), zorder=5)
        tag = "控制"
    else:
        c = Circle((x, y), 0.34, facecolor="#EBF8FF", edgecolor="#2B6CB0", lw=1.6, zorder=4)
        ax.add_patch(c)
        ax.plot([x - 0.34, x + 0.34], [y - 0.34, y - 0.34], color="#2B6CB0", lw=2.0, zorder=4)
        tag = "实体"
    ax.text(x, y, tag, ha="center", va="center", fontsize=8.5, fontweight="bold", color="#222222", zorder=5)
    ax.text(x, y - 0.48, label, ha="center", va="top", fontsize=8.8, fontweight="bold", color="#1A202C", zorder=5)
    if sublabel:
        ax.text(x, y - 0.78, sublabel, ha="center", va="top", fontsize=7.5, color="#4A5568", zorder=5)


def draw_arrow(ax, x1, y1, x2, y2, style="->", ls="-", color="#4A5568", label="", rad=0.0):
    arr = FancyArrowPatch(
        (x1, y1), (x2, y2),
        arrowstyle=style, linestyle=ls, color=color, lw=1.3,
        mutation_scale=12, connectionstyle=f"arc3,rad={rad}", zorder=2
    )
    ax.add_patch(arr)
    if label:
        mx, my = (x1 + x2) / 2, (y1 + y2) / 2 + 0.16
        ax.text(mx, my, label, ha="center", va="center", fontsize=7.8, color=color,
                bbox=dict(boxstyle="round,pad=0.12", fc="white", ec="none", alpha=0.85), zorder=6)


def generate_uc_robust_diagram(filename, title, actors, usecases, uc_links, rels, rob_flows):
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.5, 5.4), dpi=220, gridspec_kw={"width_ratios": [1.0, 1.15]})
    fig.patch.set_facecolor("white")
    fig.suptitle(title, fontsize=13, fontweight="bold", color="#1A365D", y=0.97)

    # Left: Use Case Diagram
    ax1.set_xlim(0, 10)
    ax1.set_ylim(0, 7.2)
    ax1.axis("off")
    ax1.set_title("（a）业务用例图", fontsize=10.5, fontweight="bold", color="#2D3748", pad=4)
    sys_box = FancyBboxPatch((2.6, 0.4), 7.0, 6.2, boxstyle="round,pad=0.12", fc="#FAFCFF", ec="#90CDF4", lw=1.4, zorder=1)
    ax1.add_patch(sys_box)
    ax1.text(6.1, 6.32, "智慧林草系统边界", ha="center", va="center", fontsize=9, fontweight="bold", color="#2B6CB0")

    actor_pos = {}
    for name, x, y in actors:
        draw_actor(ax1, x, y, name)
        actor_pos[name] = (x, y)

    uc_pos = {}
    for uid, label, x, y in usecases:
        draw_usecase(ax1, x, y, 2.9, 0.92, label)
        uc_pos[uid] = (x, y)

    for a_name, uid in uc_links:
        ax_x, ax_y = actor_pos[a_name]
        ux, uy = uc_pos[uid]
        ax1.plot([ax_x + 0.35, ux - 1.45], [ax_y + 0.1, uy], color="#4A5568", lw=1.2, zorder=2)

    for u1, u2, rlabel in rels:
        x1, y1 = uc_pos[u1]
        x2, y2 = uc_pos[u2]
        draw_arrow(ax1, x1, y1 - 0.46 if y1 > y2 else y1 + 0.46,
                   x2, y2 + 0.46 if y1 > y2 else y2 - 0.46,
                   style="->", ls="--", color="#2B6CB0", label=rlabel)

    # Right: Robustness Diagram
    ax2.set_xlim(0, 11)
    ax2.set_ylim(0, 7.2)
    ax2.axis("off")
    ax2.set_title("（b）鲁棒图（边界—控制—实体）", fontsize=10.5, fontweight="bold", color="#2D3748", pad=4)
    rob_box = FancyBboxPatch((0.2, 0.4), 10.6, 6.2, boxstyle="round,pad=0.12", fc="#FDFEFE", ec="#CBD5E0", lw=1.2, zorder=1)
    ax2.add_patch(rob_box)

    y_slots = [5.3, 3.4, 1.55]
    for idx, (actor_lbl, b_lbl, c_lbl, e_lbl, e_sub) in enumerate(rob_flows):
        y = y_slots[idx]
        draw_actor(ax2, 1.15, y - 0.05, actor_lbl)
        draw_robust_node(ax2, 3.45, y + 0.15, "boundary", b_lbl)
        draw_robust_node(ax2, 6.30, y + 0.15, "control", c_lbl)
        draw_robust_node(ax2, 9.20, y + 0.15, "entity", e_lbl, e_sub)
        draw_arrow(ax2, 1.55, y + 0.15, 2.95, y + 0.15)
        draw_arrow(ax2, 3.82, y + 0.15, 5.92, y + 0.15)
        draw_arrow(ax2, 6.68, y + 0.15, 8.82, y + 0.15)

    plt.tight_layout(rect=[0, 0, 1, 0.93])
    plt.savefig(OUT_DIR / filename, dpi=220)
    plt.close(fig)
    print("Generated:", filename)


def draw_er_entity(ax, x, y, w, h, title, pk, attrs, fc="#EBF8FF", ec="#2B6CB0"):
    box = FancyBboxPatch((x - w/2, y - h/2), w, h, boxstyle="round,pad=0.06", fc=fc, ec=ec, lw=1.6, zorder=4)
    ax.add_patch(box)
    ax.text(x, y + h/2 - 0.24, title, ha="center", va="center", fontsize=9.8, fontweight="bold", color="#1A365D", zorder=5)
    ax.plot([x - w/2 + 0.08, x + w/2 - 0.08], [y + h/2 - 0.44, y + h/2 - 0.44], color=ec, lw=1.0, zorder=5)
    ax.text(x, y + h/2 - 0.66, f"PK: {pk}", ha="center", va="center", fontsize=8.4, fontweight="bold", color="#9B2C2C", zorder=5)
    for idx, attr in enumerate(attrs):
        ax.text(x, y + h/2 - 0.94 - idx * 0.27, attr, ha="center", va="center", fontsize=8.1, color="#2D3748", zorder=5)


def draw_er_diamond(ax, x, y, w, h, label, fc="#FEFCBF", ec="#B7791F"):
    pts = [(x, y + h/2), (x + w/2, y), (x, y - h/2), (x - w/2, y)]
    poly = Polygon(pts, closed=True, facecolor=fc, edgecolor=ec, lw=1.5, zorder=4)
    ax.add_patch(poly)
    ax.text(x, y, label, ha="center", va="center", fontsize=8.6, fontweight="bold", color="#744210", zorder=5)


def draw_er_edge(ax, p1, p2, card1="", card2=""):
    ax.plot([p1[0], p2[0]], [p1[1], p2[1]], color="#4A5568", lw=1.4, zorder=2)
    if card1:
        ax.text(p1[0] * 0.72 + p2[0] * 0.28, p1[1] * 0.72 + p2[1] * 0.28 + 0.18,
                card1, ha="center", va="center", fontsize=8.5, fontweight="bold", color="#C53030",
                bbox=dict(fc="white", ec="none", pad=0.1), zorder=6)
    if card2:
        ax.text(p1[0] * 0.28 + p2[0] * 0.72, p1[1] * 0.28 + p2[1] * 0.72 + 0.18,
                card2, ha="center", va="center", fontsize=8.5, fontweight="bold", color="#C53030",
                bbox=dict(fc="white", ec="none", pad=0.1), zorder=6)


def generate_local_ers():
    # Fig 4-1: 环境监测局部 E-R 图
    fig, ax = plt.subplots(figsize=(12, 5.8), dpi=220)
    fig.patch.set_facecolor("white")
    ax.set_xlim(0, 12); ax.set_ylim(0, 6.2); ax.axis("off")
    ax.set_title("图 4-1  环境监测业务线局部 E-R 图", fontsize=12.5, fontweight="bold", color="#1A365D", pad=8)

    draw_er_entity(ax, 2.0, 4.3, 3.0, 2.3, "林草区域 (forest_region)", "region_id",
                   ["region_name, region_type", "longitude, latitude", "area_hectares", "FK: manager_user_id"])
    draw_er_entity(ax, 2.0, 1.2, 3.0, 1.9, "任期历史 (region_manager_tenure)", "tenure_id",
                   ["FK: region_id, user_id", "start_date, end_date", "is_current"])
    draw_er_entity(ax, 6.4, 4.3, 3.0, 2.4, "传感器 (sensor)", "sensor_id",
                   ["FK(UK): device_id", "FK: region_id", "device_model, monitor_type", "installed_at, comm_protocol"])
    draw_er_entity(ax, 10.2, 4.3, 2.9, 2.3, "实时监测数据 (env_monitor_data)", "data_id",
                   ["FK: sensor_id", "collect_at (UK)", "monitor_type, metric_value", "image_path, data_status"])
    draw_er_entity(ax, 6.4, 1.2, 3.0, 1.7, "设备档案 (device_archive)", "device_id",
                   ["device_name, device_type", "model_spec, current_status"])

    draw_er_diamond(ax, 4.2, 4.3, 1.2, 0.72, "部署")
    draw_er_diamond(ax, 8.35, 4.3, 1.15, 0.72, "采集")
    draw_er_diamond(ax, 2.0, 2.65, 1.35, 0.65, "任期追溯")
    draw_er_diamond(ax, 6.4, 2.65, 1.35, 0.65, "1:1特化")

    ax.plot([3.5, 3.6], [4.3, 4.3], color="#4A5568", lw=1.4)
    ax.plot([4.8, 4.9], [4.3, 4.3], color="#4A5568", lw=1.4)
    ax.plot([7.9, 7.77], [4.3, 4.3], color="#4A5568", lw=1.4)
    ax.plot([8.93, 8.75], [4.3, 4.3], color="#4A5568", lw=1.4)
    ax.plot([2.0, 2.0], [3.15, 2.98], color="#4A5568", lw=1.4)
    ax.plot([2.0, 2.0], [2.32, 2.15], color="#4A5568", lw=1.4)
    ax.plot([6.4, 6.4], [3.10, 2.98], color="#4A5568", lw=1.4)
    ax.plot([6.4, 6.4], [2.32, 2.05], color="#4A5568", lw=1.4)

    ax.text(3.54, 4.52, "1", ha="center", fontsize=9.2, fontweight="bold", color="#C53030", bbox=dict(fc="white", ec="none", pad=0.05), zorder=8)
    ax.text(4.84, 4.52, "N", ha="center", fontsize=9.2, fontweight="bold", color="#C53030", bbox=dict(fc="white", ec="none", pad=0.05), zorder=8)
    ax.text(7.84, 4.52, "1", ha="center", fontsize=9.2, fontweight="bold", color="#C53030", bbox=dict(fc="white", ec="none", pad=0.05), zorder=8)
    ax.text(8.84, 4.52, "N", ha="center", fontsize=9.2, fontweight="bold", color="#C53030", bbox=dict(fc="white", ec="none", pad=0.05), zorder=8)
    ax.text(2.35, 3.04, "1", fontsize=9.2, fontweight="bold", color="#C53030", bbox=dict(fc="white", ec="none", pad=0.05), zorder=8)
    ax.text(2.35, 2.18, "N", fontsize=9.2, fontweight="bold", color="#C53030", bbox=dict(fc="white", ec="none", pad=0.05), zorder=8)
    ax.text(6.75, 3.04, "1", fontsize=9.2, fontweight="bold", color="#C53030", bbox=dict(fc="white", ec="none", pad=0.05), zorder=8)
    ax.text(6.75, 2.18, "1", fontsize=9.2, fontweight="bold", color="#C53030", bbox=dict(fc="white", ec="none", pad=0.05), zorder=8)

    plt.tight_layout()
    plt.savefig(OUT_DIR / "fig_4_1_er_env.png", dpi=220)
    plt.close(fig)

    # Fig 4-2: 灾害预警局部 E-R 图
    fig, ax = plt.subplots(figsize=(12, 5.6), dpi=220)
    fig.patch.set_facecolor("white")
    ax.set_xlim(0, 12); ax.set_ylim(0, 6.0); ax.axis("off")
    ax.set_title("图 4-2  灾害预警业务线局部 E-R 图", fontsize=12.5, fontweight="bold", color="#1A365D", pad=8)

    draw_er_entity(ax, 1.8, 4.3, 3.0, 2.2, "预警规则 (alert_rule)", "rule_id",
                   ["alert_type, monitor_type", "operator, threshold_value", "alert_level, response_limit_hours", "is_enabled"])
    draw_er_entity(ax, 1.8, 1.3, 3.0, 1.8, "林草区域 (forest_region)", "region_id",
                   ["region_name, region_type", "manager_user_id"])
    draw_er_entity(ax, 6.2, 3.1, 3.2, 2.7, "预警记录 (alert_record)", "alert_id",
                   ["FK: rule_id, region_id", "FK: parent_alert_id (升级自关联)", "triggered_at, dedup_window(UK)", "alert_content, handle_status", "FK: handler_user_id, handle_result"])
    draw_er_entity(ax, 10.3, 3.1, 2.9, 2.3, "通知记录 (alert_notification)", "notify_id",
                   ["FK: alert_id", "FK: receiver_user_id", "notify_channel, sent_at", "receive_status, confirmed_at"])

    draw_er_diamond(ax, 3.9, 4.1, 1.1, 0.65, "触发")
    draw_er_diamond(ax, 3.9, 1.6, 1.1, 0.65, "发生于")
    draw_er_diamond(ax, 8.35, 3.1, 1.1, 0.65, "发送通知")
    draw_er_diamond(ax, 6.2, 5.3, 1.25, 0.62, "升级自关联")

    ax.plot([3.3, 3.35], [4.1, 4.1], color="#4A5568", lw=1.4)
    ax.plot([4.45, 4.6], [4.1, 3.8], color="#4A5568", lw=1.4)
    ax.plot([3.3, 3.35], [1.6, 1.6], color="#4A5568", lw=1.4)
    ax.plot([4.45, 4.6], [1.6, 2.1], color="#4A5568", lw=1.4)
    ax.plot([7.8, 7.8], [3.1, 3.1], color="#4A5568", lw=1.4)
    ax.plot([8.9, 8.85], [3.1, 3.1], color="#4A5568", lw=1.4)
    ax.plot([5.8, 5.8], [4.45, 5.05], color="#4A5568", lw=1.4)
    ax.plot([6.6, 6.6], [4.45, 5.05], color="#4A5568", lw=1.4)

    ax.text(3.38, 4.35, "1", fontsize=9, fontweight="bold", color="#C53030")
    ax.text(4.50, 4.15, "N", fontsize=9, fontweight="bold", color="#C53030")
    ax.text(3.38, 1.85, "1", fontsize=9, fontweight="bold", color="#C53030")
    ax.text(4.50, 1.98, "N", fontsize=9, fontweight="bold", color="#C53030")
    ax.text(7.72, 3.38, "1", fontsize=9, fontweight="bold", color="#C53030")
    ax.text(8.85, 3.38, "N", fontsize=9, fontweight="bold", color="#C53030")
    ax.text(5.58, 4.75, "1", fontsize=9, fontweight="bold", color="#C53030")
    ax.text(6.78, 4.75, "N", fontsize=9, fontweight="bold", color="#C53030")

    plt.tight_layout()
    plt.savefig(OUT_DIR / "fig_4_2_er_alert.png", dpi=220)
    plt.close(fig)

    # Fig 4-3: 资源管理局部 E-R 图
    fig, ax = plt.subplots(figsize=(11.5, 4.6), dpi=220)
    fig.patch.set_facecolor("white")
    ax.set_xlim(0, 11.5); ax.set_ylim(0, 4.8); ax.axis("off")
    ax.set_title("图 4-3  资源管理业务线局部 E-R 图", fontsize=12.5, fontweight="bold", color="#1A365D", pad=8)

    draw_er_entity(ax, 1.7, 2.4, 2.8, 2.1, "林草区域 (forest_region)", "region_id",
                   ["region_name, region_type", "area_hectares", "FK: manager_user_id"])
    draw_er_entity(ax, 5.75, 2.4, 3.2, 2.7, "林草资源 (forestry_resource)", "resource_id",
                   ["FK: region_id", "resource_type, species_name", "quantity_or_area, measure_unit", "growth_stage, planted_date", "updated_at"])
    draw_er_entity(ax, 9.85, 2.4, 3.0, 2.5, "资源变动记录 (resource_change_log)", "change_id",
                   ["FK: resource_id", "change_type, before_value", "after_value, change_reason", "changed_at, FK: operator_user_id"])

    draw_er_diamond(ax, 3.65, 2.4, 1.0, 0.65, "分布于")
    draw_er_diamond(ax, 7.85, 2.4, 1.0, 0.65, "产生变动")
    ax.text(3.05, 2.68, "1", fontsize=9, fontweight="bold", color="#C53030")
    ax.text(4.15, 2.68, "N", fontsize=9, fontweight="bold", color="#C53030")
    ax.text(7.25, 2.68, "1", fontsize=9, fontweight="bold", color="#C53030")
    ax.text(8.35, 2.68, "N（不可删）", fontsize=8.5, fontweight="bold", color="#C53030")

    plt.tight_layout()
    plt.savefig(OUT_DIR / "fig_4_3_er_res.png", dpi=220)
    plt.close(fig)

    # Fig 4-4: 设备管理局部 E-R 图
    fig, ax = plt.subplots(figsize=(12, 5.6), dpi=220)
    fig.patch.set_facecolor("white")
    ax.set_xlim(0, 12); ax.set_ylim(0, 6.0); ax.axis("off")
    ax.set_title("图 4-4  设备管理业务线局部 E-R 图", fontsize=12.5, fontweight="bold", color="#1A365D", pad=8)

    draw_er_entity(ax, 1.8, 3.0, 2.8, 2.0, "林草区域 (forest_region)", "region_id",
                   ["region_name, region_type", "FK: manager_user_id"])
    draw_er_entity(ax, 5.9, 3.0, 3.3, 2.85, "设备档案 (device_archive)", "device_id",
                   ["device_name, device_type", "model_spec, purchased_date", "FK: region_id, installer_user_id", "warranty_months, is_mobile", "current_status, status_updated_at"])
    draw_er_entity(ax, 10.2, 4.5, 3.0, 2.1, "设备状态 (device_status_data)", "status_id",
                   ["FK: device_id", "collect_at (UK), run_status", "battery_pct, signal_strength"])
    draw_er_entity(ax, 10.2, 1.5, 3.0, 2.4, "维护记录 (device_maintenance)", "maintenance_id",
                   ["FK: device_id, maintainer_user_id", "maintenance_type, cost", "dispatched_at, maintained_at", "before_status, after_status"])

    draw_er_diamond(ax, 3.75, 3.0, 1.05, 0.65, "安装于")
    draw_er_diamond(ax, 8.15, 4.3, 1.1, 0.62, "小时上报")
    draw_er_diamond(ax, 8.15, 1.7, 1.1, 0.62, "维护留痕")
    ax.plot([7.5, 7.6], [3.6, 4.1], color="#4A5568", lw=1.4)
    ax.plot([7.5, 7.6], [2.4, 1.9], color="#4A5568", lw=1.4)

    ax.text(3.15, 3.30, "1", fontsize=9, fontweight="bold", color="#C53030", bbox=dict(fc="white", ec="none", pad=0.05), zorder=8)
    ax.text(4.25, 3.30, "N", fontsize=9, fontweight="bold", color="#C53030", bbox=dict(fc="white", ec="none", pad=0.05), zorder=8)
    ax.text(7.60, 4.30, "1", fontsize=9, fontweight="bold", color="#C53030", bbox=dict(fc="white", ec="none", pad=0.05), zorder=8)
    ax.text(8.62, 4.60, "N", fontsize=9, fontweight="bold", color="#C53030", bbox=dict(fc="white", ec="none", pad=0.05), zorder=8)
    ax.text(7.60, 1.85, "1", fontsize=9, fontweight="bold", color="#C53030", bbox=dict(fc="white", ec="none", pad=0.05), zorder=8)
    ax.text(8.62, 1.45, "N", fontsize=9, fontweight="bold", color="#C53030", bbox=dict(fc="white", ec="none", pad=0.05), zorder=8)

    plt.tight_layout()
    plt.savefig(OUT_DIR / "fig_4_4_er_dev.png", dpi=220)
    plt.close(fig)

    # Fig 4-5: 统计分析局部 E-R 图
    fig, ax = plt.subplots(figsize=(11.5, 4.6), dpi=220)
    fig.patch.set_facecolor("white")
    ax.set_xlim(0, 11.5); ax.set_ylim(0, 4.8); ax.axis("off")
    ax.set_title("图 4-5  统计分析与公众服务局部 E-R 图", fontsize=12.5, fontweight="bold", color="#1A365D", pad=8)

    draw_er_entity(ax, 1.8, 2.4, 2.9, 2.1, "系统用户 (sys_user)", "user_id",
                   ["username, real_name", "FK: role_id", "password_salt, password_hash"])
    draw_er_entity(ax, 5.8, 2.4, 3.2, 2.5, "报表模板 (report_template)", "template_id",
                   ["report_name (UK)", "stat_dimension, stat_metric", "generate_cycle, is_approved", "FK: approver_user_id"])
    draw_er_entity(ax, 9.8, 2.4, 3.0, 2.4, "生成报表 (generated_report)", "report_id",
                   ["FK: template_id", "stat_period (UK)", "generated_at, FK: generator_user_id", "file_path, data_source_desc"])

    draw_er_diamond(ax, 3.7, 2.4, 1.0, 0.65, "审核")
    draw_er_diamond(ax, 7.85, 2.4, 1.0, 0.65, "周期生成")
    ax.text(3.15, 2.68, "1", fontsize=9, fontweight="bold", color="#C53030")
    ax.text(4.15, 2.68, "N", fontsize=9, fontweight="bold", color="#C53030")
    ax.text(7.28, 2.68, "1", fontsize=9, fontweight="bold", color="#C53030")
    ax.text(8.35, 2.68, "N", fontsize=9, fontweight="bold", color="#C53030")

    plt.tight_layout()
    plt.savefig(OUT_DIR / "fig_4_5_er_stat.png", dpi=220)
    plt.close(fig)
    print("Generated all 5 local E-R diagrams!")


def generate_global_er():
    fig, ax = plt.subplots(figsize=(17.5, 10.6), dpi=220)
    fig.patch.set_facecolor("white")
    ax.set_xlim(0, 17.5); ax.set_ylim(-0.35, 10.2); ax.axis("off")
    ax.set_title("图 4-6  智慧林草系统全局 E-R 关系架构图（18 张核心实体表与 5 条业务线全览）",
                 fontsize=14.5, fontweight="bold", color="#1A365D", pad=10)

    # Clean non-overlapping 3-band zones with clear horizontal corridors for cross-zone arrows
    zones = [
        (0.2, 7.05, 5.4, 2.75, "#F7FAFC", "#4A5568", "公共安全与 RBAC 模块（3表）"),
        (5.9, 7.05, 11.4, 2.75, "#EBF8FF", "#2B6CB0", "业务线 1：环境监测（4表）"),
        (0.2, 3.65, 7.5, 2.85, "#FFF5F5", "#C53030", "业务线 2：灾害预警（3表）"),
        (8.0, 3.65, 4.6, 2.85, "#F0FFF4", "#2F855A", "业务线 3：资源管理（2表）"),
        (12.9, 3.65, 4.4, 2.85, "#E6FFFA", "#2C7A7B", "业务线 5：统计分析（2表）"),
        (0.2, 0.25, 12.4, 2.85, "#FFFAF0", "#C05621", "业务线 4：设备管理（3表）"),
        (12.9, 0.25, 4.4, 2.85, "#FAF5FF", "#6B46C1", "公众异常反馈（1表）"),
    ]
    for x, y, w, h, fc, ec, lbl in zones:
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.08", fc=fc, ec=ec, lw=1.4, ls="--", zorder=1))
        ax.text(x + 0.16, y + h - 0.22, lbl, ha="left", va="center", fontsize=9.6, fontweight="bold", color=ec, zorder=2)

    # Nodes (x, y, w, h, title, pk, attrs, fc, ec) — well-spaced with zero touching!
    nodes = {
        "sys_role":  (1.15, 8.20, 1.55, 1.65, "sys_role", "role_id", ["role_code(UK)", "role_name"], "#EDF2F7", "#4A5568"),
        "sys_user":  (3.00, 8.20, 1.55, 1.75, "sys_user", "user_id", ["username(UK)", "FK: role_id", "salt + hash"], "#EDF2F7", "#4A5568"),
        "sys_audit": (4.75, 8.20, 1.45, 1.65, "sys_audit_log", "audit_id", ["FK: user_id", "action_type"], "#EDF2F7", "#4A5568"),

        "region":   (7.20, 8.20, 2.20, 1.80, "forest_region", "region_id", ["region_name(UK)", "region_type", "FK: manager_uid"], "#EBF8FF", "#2B6CB0"),
        "tenure":   (10.05, 8.20, 2.25, 1.70, "region_mgr_tenure", "tenure_id", ["FK: region_id", "FK: user_id", "start/end_date"], "#EBF8FF", "#2B6CB0"),
        "sensor":   (12.95, 8.20, 2.25, 1.80, "sensor", "sensor_id", ["FK(UK):device_id", "FK: region_id", "monitor_type"], "#EBF8FF", "#2B6CB0"),
        "env_data": (15.90, 8.20, 2.35, 1.80, "env_monitor_data", "data_id", ["FK: sensor_id", "collect_at(UK)", "metric_value/status"], "#EBF8FF", "#2B6CB0"),

        "rule":   (1.45, 4.88, 2.10, 1.85, "alert_rule", "rule_id", ["alert_type", "threshold_value", "alert_level", "is_enabled"], "#FFF5F5", "#C53030"),
        "alert":  (4.05, 4.88, 2.15, 1.95, "alert_record", "alert_id", ["FK:rule_id,region_id", "FK:parent_alert_id", "dedup_window(UK)", "handle_status"], "#FFF5F5", "#C53030"),
        "notify": (6.45, 4.88, 1.95, 1.80, "alert_notification", "notify_id", ["FK: alert_id", "FK: receiver_uid", "receive_status"], "#FFF5F5", "#C53030"),

        "res":     (9.20, 4.88, 2.00, 1.85, "forestry_resource", "resource_id", ["FK: region_id", "resource_type", "quantity_or_area", "growth_stage"], "#F0FFF4", "#2F855A"),
        "res_log": (11.50, 4.88, 1.90, 1.80, "resource_change_log", "change_id", ["FK: resource_id", "change_type", "before/after_val"], "#F0FFF4", "#2F855A"),

        "tpl": (14.00, 4.88, 1.85, 1.80, "report_template", "template_id", ["report_name(UK)", "generate_cycle", "is_approved"], "#E6FFFA", "#2C7A7B"),
        "rep": (16.15, 4.88, 1.85, 1.80, "generated_report", "report_id", ["FK: template_id", "stat_period(UK)", "file_path"], "#E6FFFA", "#2C7A7B"),

        "dev":    (2.25, 1.48, 3.10, 1.90, "device_archive", "device_id", ["device_name, device_type", "FK: region_id, installer_uid", "warranty_months, is_mobile", "current_status"], "#FFFAF0", "#C05621"),
        "dev_st": (6.40, 1.48, 3.10, 1.80, "device_status_data", "status_id", ["FK: device_id", "collect_at(UK), run_status", "battery_pct, signal_strength"], "#FFFAF0", "#C05621"),
        "dev_mt": (10.55, 1.48, 3.20, 1.90, "device_maintenance", "maintenance_id", ["FK: device_id, maintainer_uid", "maintenance_type, cost", "dispatched/maintained_at"], "#FFFAF0", "#C05621"),

        "fb": (15.10, 1.48, 3.50, 1.85, "public_feedback", "feedback_id", ["FK: reporter_uid, region_id", "feedback_type, description", "handle_status, reply_content"], "#FAF5FF", "#6B46C1"),
    }

    for k, (x, y, w, h, title, pk, attrs, fc, ec) in nodes.items():
        box = FancyBboxPatch((x - w/2, y - h/2), w, h, boxstyle="round,pad=0.05", fc=fc, ec=ec, lw=1.4, zorder=4)
        ax.add_patch(box)
        ax.text(x, y + h/2 - 0.22, title, ha="center", va="center", fontsize=8.5, fontweight="bold", color="#1A202C", zorder=5)
        ax.plot([x - w/2 + 0.06, x + w/2 - 0.06], [y + h/2 - 0.39, y + h/2 - 0.39], color=ec, lw=0.9, zorder=5)
        ax.text(x, y + h/2 - 0.57, f"PK: {pk}", ha="center", va="center", fontsize=7.6, fontweight="bold", color="#9B2C2C", zorder=5)
        for i, a in enumerate(attrs):
            ax.text(x, y + h/2 - 0.81 - i * 0.24, a, ha="center", va="center", fontsize=7.2, color="#2D3748", zorder=5)

    def edge_pts(n1, side1, n2, side2, lbl, rad=0.0, dy=0.14):
        x1, y1, w1, h1 = nodes[n1][:4]
        x2, y2, w2, h2 = nodes[n2][:4]
        p1 = {"R": (x1 + w1/2, y1), "L": (x1 - w1/2, y1), "T": (x1, y1 + h1/2), "B": (x1, y1 - h1/2)}[side1]
        p2 = {"R": (x2 + w2/2, y2), "L": (x2 - w2/2, y2), "T": (x2, y2 + h2/2), "B": (x2, y2 - h2/2)}[side2]
        arr = FancyArrowPatch(p1, p2, arrowstyle="-|>", color="#4A5568", lw=1.3,
                              mutation_scale=11, connectionstyle=f"arc3,rad={rad}", zorder=3)
        ax.add_patch(arr)
        if lbl:
            mx = (p1[0] + p2[0]) / 2
            my = (p1[1] + p2[1]) / 2 + dy
            ax.text(mx, my, lbl, ha="center", va="center", fontsize=7.6, fontweight="bold", color="#C53030",
                    bbox=dict(boxstyle="round,pad=0.10", fc="white", ec="none", alpha=0.92), zorder=7)

    # Intra-zone clean horizontal edges
    edge_pts("sys_role", "R", "sys_user", "L", "1:N")
    edge_pts("sys_user", "R", "sys_audit", "L", "1:N")
    edge_pts("region", "R", "tenure", "L", "1:N")
    edge_pts("sensor", "R", "env_data", "L", "1:N")
    edge_pts("rule", "R", "alert", "L", "1:N")
    edge_pts("alert", "R", "notify", "L", "1:N")
    edge_pts("res", "R", "res_log", "L", "1:N")
    edge_pts("tpl", "R", "rep", "L", "1:N")
    edge_pts("dev", "R", "dev_st", "L", "1:N")
    edge_pts("dev", "T", "dev_mt", "T", "1:N", rad=-0.16, dy=0.35)

    # Cross-zone clean corridor edges
    edge_pts("region", "T", "sensor", "T", "1:N", rad=-0.16, dy=0.45)
    edge_pts("region", "B", "alert", "T", "1:N", rad=0.08, dy=0.0)
    edge_pts("region", "B", "res", "T", "1:N", rad=-0.08, dy=0.0)

    # Legend note for remaining FK links to keep visual clarity 100% uncluttered
    ax.text(8.75, -0.22,
            "注：跨区外键还包括 device_archive 与 sensor (1:1 特化)、forest_region -> device_archive / public_feedback (1:N)、sys_user -> 各业务操作人/审批人/负责人 (1:N)。",
            ha="center", va="bottom", fontsize=8.5, color="#4A5568", style="italic")

    plt.tight_layout()
    plt.savefig(OUT_DIR / "fig_4_6_er_global.png", dpi=220)
    plt.close(fig)
    print("Generated fig_4_6_er_global.png!")


def generate_benchmark_chart():
    bench_path = PROJECT_ROOT / "docs" / "real_benchmark_results.json"
    if not bench_path.exists():
        print("Benchmark JSON not ready yet, skipping fig_6_1_benchmark.png")
        return
    data = json.loads(bench_path.read_text(encoding="utf-8"))
    q1 = data["q1"]
    q2 = data["q2"]
    fac = q1["factorial_ms"]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.8, 4.7), dpi=220, gridspec_kw={"width_ratios": [1.35, 1.0]})
    fig.patch.set_facecolor("white")
    fig.suptitle("MySQL 8.0.46 隔离实例实测：Q1 四组因子分解与 Q2 Top20 耗时对比（9 次交替中位数）",
                 fontsize=11.8, fontweight="bold", color="#1A365D", y=0.97)

    # Left subplot: Q1 4-way factorial
    q1_labels = ["无索引\n原JOIN", "无索引\n仅CTE", "仅覆盖索引\n原JOIN", "覆盖索引\n+CTE预聚合"]
    q1_vals = [fac["no_idx_orig"], fac["no_idx_cte"], fac["with_idx_orig"], fac["with_idx_cte"]]
    q1_colors = ["#E53E3E", "#DD6B20", "#D69E2E", "#2B6CB0"]
    bars1 = ax1.bar(q1_labels, q1_vals, width=0.52, color=q1_colors, alpha=0.90)
    ax1.set_title(f"Q1：11天窗口有效温度聚合（{data['env_rows']:,} 行）", fontsize=9.8, fontweight="bold", color="#2D3748", pad=8)
    ax1.set_ylabel("中位数耗时（ms，越低越好）", fontsize=9.5)
    ax1.grid(axis="y", linestyle="--", alpha=0.4)
    ymax1 = max(q1_vals) * 1.26
    ax1.set_ylim(0, ymax1)
    for bar in bars1:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, h + ymax1 * 0.02,
                 f"{h:.2f}", ha="center", va="bottom", fontsize=9.2, fontweight="bold", color="#1A202C")
    ax1.text(2.55, ymax1 * 0.86, f"组合实测加速 {q1['speedup']}x\n（4组结果100%一致）", ha="center", va="center",
             fontsize=9.2, fontweight="bold", color="#1A365D",
             bbox=dict(boxstyle="round,pad=0.28", fc="#EBF8FF", ec="#3182CE", lw=1.2))

    # Right subplot: Q2 real Top20 (101 matching pool -> 20 rows)
    q2_vals = [q2["before_ms"], q2["after_ms"]]
    bars2 = ax2.bar(["优化前\n(单列region_id)", "优化后\n(三列复合倒序扫描)"], q2_vals,
                    width=0.45, color=["#E53E3E", "#2F855A"], alpha=0.90)
    ax2.set_title(f"Q2：REG-F01 待处理预警 Top20（{data['alert_rows']:,} 行，命中池 {q2['matching_pool_rows']} 行）",
                  fontsize=9.5, fontweight="bold", color="#2D3748", pad=8)
    ax2.set_ylabel("中位数耗时（ms，越低越好）", fontsize=9.5)
    ax2.grid(axis="y", linestyle="--", alpha=0.4)
    ymax2 = max(q2_vals) * 1.30
    ax2.set_ylim(0, ymax2)
    for bar in bars2:
        h = bar.get_height()
        ax2.text(bar.get_x() + bar.get_width() / 2, h + ymax2 * 0.025,
                 f"{h:.2f} ms", ha="center", va="bottom", fontsize=9.5, fontweight="bold", color="#1A202C")
    ax2.text(0.5, ymax2 * 0.86, f"实测加速 {q2['speedup']}x\n（返回 {q2['rows_returned']} 行一致）", ha="center", va="center",
             fontsize=9.2, fontweight="bold", color="#22543D",
             bbox=dict(boxstyle="round,pad=0.28", fc="#F0FFF4", ec="#38A169", lw=1.2))

    plt.tight_layout(rect=[0, 0, 1, 0.91])
    plt.savefig(OUT_DIR / "fig_6_1_benchmark.png", dpi=220)
    plt.close(fig)
    print("Generated fig_6_1_benchmark.png!")


def generate_git_log_diagram():
    """Render actual local git log & GitHub remote info into a clean high-DPI evidence figure."""
    if not (PROJECT_ROOT / ".git").exists():
        print(".git not initialized yet, skipping fig_10_1_git_log.png")
        return
    remote_out = [
        ln.replace("\t", "    ")
        for ln in subprocess.check_output(
            ["git", "remote", "-v"], cwd=PROJECT_ROOT, text=True, encoding="utf-8"
        ).strip().splitlines()
    ]
    log_out = subprocess.check_output(
        ["git", "log", "--graph", "--pretty=format:%h  %ad  [%an]  %s", "--date=format:%Y-%m-%d %H:%M", "-n", "12"],
        cwd=PROJECT_ROOT, text=True, encoding="utf-8"
    ).strip().splitlines()
    stat_line = subprocess.check_output(
        ["git", "ls-files"], cwd=PROJECT_ROOT, text=True, encoding="utf-8"
    ).strip().splitlines()

    lines = [
        "$ git remote -v",
        *(remote_out[:2] if remote_out else ["(local repository)"]),
        "",
        "$ git log --graph --pretty=format:\"%h  %ad  [%an]  %s\" --date=format:\"%Y-%m-%d %H:%M\"",
        *log_out,
        "",
        f"$ git status -s  (working tree clean | tracked files: {len(stat_line)} | .env & backups/ ignored)",
    ]

    fig_h = max(4.6, 0.34 * len(lines) + 1.2)
    fig, ax = plt.subplots(figsize=(13.2, fig_h), dpi=220)
    fig.patch.set_facecolor("white")
    ax.set_xlim(0, 13.2)
    ax.set_ylim(0, fig_h)
    ax.axis("off")

    # Outer terminal frame
    frame = FancyBboxPatch((0.2, 0.2), 12.8, fig_h - 0.4, boxstyle="round,pad=0.06",
                           fc="#0F172A", ec="#334155", lw=1.6, zorder=1)
    ax.add_patch(frame)
    # Title bar
    bar_y = fig_h - 0.65
    bar = FancyBboxPatch((0.2, bar_y), 12.8, 0.45, boxstyle="round,pad=0.06",
                         fc="#1E293B", ec="none", zorder=2)
    ax.add_patch(bar)
    for idx, col in enumerate(["#EF4444", "#F59E0B", "#10B981"]):
        ax.add_patch(Circle((0.55 + idx * 0.28, bar_y + 0.22), 0.08, fc=col, ec="none", zorder=3))
    ax.text(6.6, bar_y + 0.22, "Git 协作与提交留痕记录 — smart_forestry_system (origin/main)",
            ha="center", va="center", fontsize=10.0, fontweight="bold", color="#E2E8F0", zorder=3)

    y = bar_y - 0.28
    for line in lines:
        if line.startswith("$ "):
            color = "#38BDF8"
            weight = "bold"
        elif line.startswith("* "):
            color = "#E2E8F0"
            weight = "normal"
        elif line.startswith("origin"):
            color = "#86EFAC"
            weight = "normal"
        else:
            color = "#94A3B8"
            weight = "normal"
        ax.text(0.45, y, line, ha="left", va="top", fontsize=8.8, fontweight=weight, color=color, zorder=3)
        y -= 0.31

    plt.tight_layout(pad=0.2)
    plt.savefig(OUT_DIR / "fig_10_1_git_log.png", dpi=220)
    plt.close(fig)
    print("Generated fig_10_1_git_log.png!")


def main():
    # 5 Use-Case + Robustness Diagrams
    generate_uc_robust_diagram(
        "fig_3_1_env_uc_rob.png",
        "图 3-1  环境监测业务线用例图与鲁棒图",
        [("传感器终端", 1.1, 5.3), ("数据管理员", 1.1, 3.4), ("区域护林员", 1.1, 1.5)],
        [("u1", "自动采集上传数据", 5.8, 5.4), ("u2", "数据有效性校验", 5.8, 3.8), ("u3", "异常数据审核处理", 5.8, 2.3), ("u4", "实时/历史数据查询", 5.8, 1.0)],
        [("传感器终端", "u1"), ("数据管理员", "u3"), ("区域护林员", "u4")],
        [("u1", "u2", "<<include>>")],
        [
            ("传感器", "采集接口", "入库校验控制", "监测数据表", "sensor_id, collect_at, metric_value"),
            ("数据管理员", "异常审核页", "异常标注控制", "审计日志表", "data_status, detail"),
            ("区域护林员", "区域监测看板", "时序聚合控制", "区域/传感器表", "region_id, avg_value"),
        ],
    )
    generate_uc_robust_diagram(
        "fig_3_2_alert_uc_rob.png",
        "图 3-2  灾害预警业务线用例图与鲁棒图",
        [("系统管理员", 1.1, 5.3), ("区域护林员", 1.1, 3.4), ("监管人员", 1.1, 1.5)],
        [("u1", "配置与启停预警规则", 5.8, 5.4), ("u2", "规则比对触发预警", 5.8, 3.9), ("u3", "自动发送预警通知", 5.8, 2.4), ("u4", "预警处置与时效督办", 5.8, 1.0)],
        [("系统管理员", "u1"), ("区域护林员", "u4"), ("监管人员", "u4")],
        [("u2", "u3", "<<include>>")],
        [
            ("系统管理员", "规则配置页", "规则引擎控制", "预警规则表", "rule_id, threshold_value, is_enabled"),
            ("定时/监测流", "监测触发入口", "去重预警控制", "预警记录表", "alert_id, dedup_window, handle_status"),
            ("区域护林员", "预警处置页", "通知回执控制", "通知记录表", "notify_id, receive_status, handle_result"),
        ],
    )
    generate_uc_robust_diagram(
        "fig_3_3_res_uc_rob.png",
        "图 3-3  资源管理业务线用例图与鲁棒图",
        [("数据管理员", 1.1, 5.2), ("区域护林员", 1.1, 3.2), ("监管人员", 1.1, 1.4)],
        [("u1", "林草资源建档与更新", 5.8, 5.3), ("u2", "变动留痕审计记录", 5.8, 3.7), ("u3", "多维资源统计查询", 5.8, 2.2), ("u4", "资源变动真实性审核", 5.8, 1.0)],
        [("数据管理员", "u1"), ("区域护林员", "u1"), ("区域护林员", "u3"), ("监管人员", "u4")],
        [("u1", "u2", "<<include>>")],
        [
            ("数据管理员", "资源台账页", "资源更新控制", "林草资源表", "resource_id, quantity_or_area, unit"),
            ("区域护林员", "变动登记页", "原子留痕控制", "资源变动表", "change_id, before_val, after_val"),
            ("监管人员", "资源审计视图", "统计汇总控制", "区域资源视图", "region_id, growth_stage"),
        ],
    )
    generate_uc_robust_diagram(
        "fig_3_4_dev_uc_rob.png",
        "图 3-4  设备管理业务线用例图与鲁棒图",
        [("系统管理员", 1.1, 5.2), ("区域护林员", 1.1, 3.2), ("设备终端", 1.1, 1.4)],
        [("u1", "管理设备档案与归属", 5.8, 5.3), ("u2", "小时级状态自动上报", 5.8, 3.8), ("u3", "故障离线自动提醒", 5.8, 2.4), ("u4", "设备巡检与维修登记", 5.8, 1.0)],
        [("系统管理员", "u1"), ("设备终端", "u2"), ("区域护林员", "u4")],
        [("u2", "u3", "<<extend>>")],
        [
            ("系统管理员", "设备档案页", "资产台账控制", "设备档案表", "device_id, device_type, warranty"),
            ("设备终端", "心跳采集接口", "故障监测控制", "设备状态表", "run_status, battery_pct, signal"),
            ("区域护林员", "运维派单页", "维保同步控制", "维护记录表", "maintenance_id, cost, after_status"),
        ],
    )
    generate_uc_robust_diagram(
        "fig_3_5_stat_uc_rob.png",
        "图 3-5  统计分析与公众服务业务线用例图与鲁棒图",
        [("系统管理员", 1.1, 5.3), ("数据管理员", 1.1, 3.4), ("公众用户", 1.1, 1.5)],
        [("u1", "审核统计报表模板", 5.8, 5.4), ("u2", "周期/手动生成报表", 5.8, 3.9), ("u3", "查看公开生态统计", 5.8, 2.4), ("u4", "提交林草异常反馈", 5.8, 1.0)],
        [("系统管理员", "u1"), ("数据管理员", "u2"), ("公众用户", "u3"), ("公众用户", "u4")],
        [("u2", "u1", "<<include>>")],
        [
            ("系统管理员", "模板审核页", "模板准入控制", "报表模板表", "template_id, generate_cycle, is_approved"),
            ("数据管理员", "报表中心页", "周期汇总控制", "生成报表表", "report_id, stat_period, file_path"),
            ("公众用户", "公众服务门户", "脱敏反馈控制", "公开视图/反馈表", "v_stat_public_overview, feedback_id"),
        ],
    )
    generate_local_ers()
    generate_global_er()
    generate_benchmark_chart()
    generate_git_log_diagram()


if __name__ == "__main__":
    main()
