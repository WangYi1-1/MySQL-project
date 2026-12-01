# -*- coding: utf-8 -*-
"""
Run 7 dirty-data statements against MySQL 8.0.46 and assert EXACT expected error code
and constraint/trigger message substring for every single case (exits non-zero on mismatch).
Each statement runs inside a rolled-back transaction so database state is never mutated.
"""
import json
import sys
from pathlib import Path
import pymysql

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))
from app.config import load_env
from scripts.run_sql_pipeline import run_sql_file, _drop_db_if_exists, unique_database_name

DIRTY_DB = unique_database_name("smart_forestry_dirty_verify")

# (seq, scene, expected_label, expected_errno, expected_msg_substr, sql)
DIRTY_CASES = [
    (
        1,
        "监测值超出量程（湿度 150.00%）",
        "CHECK 约束 ck_env_metric_range",
        3819,
        "ck_env_metric_range",
        "INSERT INTO env_monitor_data (sensor_id, collect_at, monitor_type, metric_value, data_status) "
        "VALUES ('SEN-002', '2026-11-26 10:00:00', 'HUMIDITY', 150.00, 'VALID')",
    ),
    (
        2,
        "预警记录引用不存在的规则编号 RULE-999",
        "外键约束 fk_alert_rule",
        1452,
        "fk_alert_rule",
        "INSERT INTO alert_record (rule_id, region_id, triggered_at, dedup_window, alert_content) "
        "VALUES ('RULE-999', 'REG-F01', '2026-11-26 10:00:00', '2026-11-26 10', '非法规则测试预警')",
    ),
    (
        3,
        "维护完成时间早于派单时间（12:00 < 14:00）",
        "CHECK 约束 ck_dm_time",
        3819,
        "ck_dm_time",
        "INSERT INTO device_maintenance (device_id, maintenance_type, dispatched_at, maintained_at, maintainer_user_id, "
        "before_status, after_status, maintenance_cost, maintenance_content, maintenance_result) "
        "VALUES ('DEV-001', 'REPAIR', '2026-11-26 14:00:00', '2026-11-26 12:00:00', 5, 'FAULT', 'NORMAL', 100.00, '时间倒置测试', '测试')",
    ),
    (
        4,
        "树木资源错误使用“公顷”作为计量单位",
        "CHECK 约束 ck_res_unit",
        3819,
        "ck_res_unit",
        "INSERT INTO forestry_resource (resource_id, resource_type, region_id, species_name, quantity_or_area, measure_unit, growth_stage, planted_date) "
        "VALUES ('RES-BAD1', 'TREE', 'REG-F01', '测试油松', 500.00, '公顷', 'SEEDLING', '2026-04-01')",
    ),
    (
        5,
        "尝试删除林草资源变动留痕记录（change_id=1）",
        "触发器 trg_resource_log_prevent_delete",
        1644,
        "禁止执行删除操作",
        "DELETE FROM resource_change_log WHERE change_id = 1",
    ),
    (
        6,
        "基于未审核通过的模板 TPL-010 登记统计报表",
        "触发器 trg_report_prevent_unapproved",
        1644,
        "尚未经系统管理员审核通过",
        "INSERT INTO generated_report (template_id, stat_period, generator_user_id, file_path, data_source_desc) "
        "VALUES ('TPL-010', '2026-11', 3, '/reports/2026/11/illegal.pdf', '未审核模板测试')",
    ),
    (
        7,
        "数值型 HUMIDITY 传入 metric_value = NULL（防三值逻辑 UNKNOWN 绕过）",
        "CHECK 约束 ck_env_metric_range",
        3819,
        "ck_env_metric_range",
        "INSERT INTO env_monitor_data (sensor_id, collect_at, monitor_type, metric_value, image_path, data_status) "
        "VALUES ('SEN-002', '2026-11-26 10:05:00', 'HUMIDITY', NULL, NULL, 'VALID')",
    ),
]


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    env_cfg = load_env()
    if env_cfg["MYSQL_DATABASE"] == DIRTY_DB:
        raise SystemExit(f"MYSQL_DATABASE cannot match isolated verify DB `{DIRTY_DB}`")

    sql_dir = PROJECT_ROOT / "sql"
    results = []
    failures = []
    try:
        for fname in ["01_schema.sql", "02_index_view.sql", "03_init_data.sql", "04_test_data.sql"]:
            run_sql_file(sql_dir / fname, env_cfg, DIRTY_DB)

        conn = pymysql.connect(
            host=env_cfg["MYSQL_HOST"],
            port=int(env_cfg["MYSQL_PORT"]),
            user=env_cfg["MYSQL_USER"],
            password=env_cfg["MYSQL_PASSWORD"],
            database=DIRTY_DB,
            charset="utf8mb4",
            autocommit=False,
        )
        try:
            with conn.cursor() as cur:
                for seq, desc, expected_label, exp_errno, exp_sub, sql in DIRTY_CASES:
                    try:
                        cur.execute(sql)
                        conn.rollback()
                        msg = f"Case #{seq} unexpectedly SUCCEEDED!"
                        failures.append(msg)
                        results.append({
                            "seq": seq,
                            "scene": desc,
                            "expected": expected_label,
                            "expected_errno": exp_errno,
                            "expected_substr": exp_sub,
                            "rejected": False,
                            "matched": False,
                            "error_code": None,
                            "error_msg": "UNEXPECTEDLY SUCCEEDED",
                        })
                    except pymysql.MySQLError as e:
                        conn.rollback()
                        err_code = e.args[0] if len(e.args) > 0 else None
                        err_msg = str(e.args[1]) if len(e.args) > 1 else str(e)
                        matched = (err_code == exp_errno) and (exp_sub in err_msg)
                        if not matched:
                            failures.append(
                                f"Case #{seq} mismatch: expected errno={exp_errno} substr={exp_sub!r}, "
                                f"got errno={err_code} msg={err_msg!r}"
                            )
                        status_tag = "MATCHED OK" if matched else "MISMATCH"
                        print(f"[{status_tag} #{seq}] {desc} -> Error {err_code}: {err_msg}")
                        results.append({
                            "seq": seq,
                            "scene": desc,
                            "expected": expected_label,
                            "expected_errno": exp_errno,
                            "expected_substr": exp_sub,
                            "rejected": True,
                            "matched": matched,
                            "error_code": err_code,
                            "error_msg": err_msg,
                        })
        finally:
            conn.close()
    finally:
        _drop_db_if_exists(env_cfg, DIRTY_DB)
        print(f"[OK] Cleaned up isolated dirty-verify DB `{DIRTY_DB}`; live `{env_cfg['MYSQL_DATABASE']}` untouched.")

    out = PROJECT_ROOT / "docs" / "dirty_data_results.json"
    out.write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8")

    if failures:
        print("\n[FAILED] Dirty-data assertion errors:")
        for f in failures:
            print("  -", f)
        sys.exit(1)

    print(f"\n[ALL {len(results)} DIRTY CASES EXACTLY MATCHED] Saved to {out}")


if __name__ == "__main__":
    main()
