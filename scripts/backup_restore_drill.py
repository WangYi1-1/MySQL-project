# -*- coding: utf-8 -*-
"""
Isolated Full-Snapshot Logical Backup & Restore Verification Drill via mysqldump.exe & mysql.exe:
1. Records pre-backup counts (asserting 18 base tables) and SHA-256 content digests on source DB
   WITHOUT ever mutating or dropping the source DB!
2. Executes mysqldump --single-transaction --routines --triggers --events into backups/.
3. Restores snapshot into an isolated drill database `smart_forestry_restore_drill`.
4. Simulates accidental DELETE FROM public_feedback ONLY inside the isolated drill DB.
5. Re-restores the drill DB from the snapshot and measures actual restore elapsed seconds.
6. Verifies inside the drill DB: 18/18 table row counts match, SHA-256 content digests match,
   all 15 views are queryable, all 5 procedures and 5 triggers exist, and runs SP smoke calls.
7. Always drops `smart_forestry_restore_drill` in finally.
"""
import hashlib
import json
import os
import re
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path
from uuid import uuid4
import pymysql

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))
from app.config import load_env

MYSQL_BIN = Path(r"C:\Program Files\MySQL\MySQL Server 8.0\bin")
MYSQL_EXE = str(MYSQL_BIN / "mysql.exe")
MYSQLDUMP_EXE = str(MYSQL_BIN / "mysqldump.exe")
DRILL_PREFIX = "smart_forestry_restore_drill_"


def inspect_database(env_cfg: dict, db_name: str) -> dict:
    conn = pymysql.connect(
        host=env_cfg["MYSQL_HOST"],
        port=int(env_cfg["MYSQL_PORT"]),
        user=env_cfg["MYSQL_USER"],
        password=env_cfg["MYSQL_PASSWORD"],
        database=db_name,
        charset="utf8mb4",
    )
    try:
        with conn.cursor() as cur:
            cur.execute("SHOW FULL TABLES WHERE Table_type = 'BASE TABLE'")
            tables = sorted(t for t, _ in cur.fetchall())
            counts = {}
            for t in tables:
                cur.execute(f"SELECT COUNT(*) FROM `{t}`")
                counts[t] = cur.fetchone()[0]

            # Deterministic SHA-256 content digests across ALL 18 base tables (ordered by PK)
            digests = {}
            for tbl in tables:
                cur.execute(
                    "SELECT COLUMN_NAME FROM information_schema.KEY_COLUMN_USAGE "
                    "WHERE TABLE_SCHEMA = %s AND TABLE_NAME = %s AND CONSTRAINT_NAME = 'PRIMARY' "
                    "ORDER BY ORDINAL_POSITION",
                    (db_name, tbl),
                )
                pk_cols = [r[0] for r in cur.fetchall()]
                order_clause = ", ".join(f"`{c}` ASC" for c in pk_cols)
                cur.execute(f"SELECT * FROM `{tbl}` ORDER BY {order_clause}")
                payload = json.dumps(list(cur.fetchall()), ensure_ascii=False, default=str).encode("utf-8")
                digests[tbl] = hashlib.sha256(payload).hexdigest()

            cur.execute("SHOW FULL TABLES WHERE Table_type = 'VIEW'")
            views = sorted(v for v, _ in cur.fetchall())
            views_queryable = 0
            for v in views:
                cur.execute(f"SELECT COUNT(*) FROM `{v}`")
                cur.fetchone()
                views_queryable += 1

            cur.execute(
                "SELECT ROUTINE_NAME FROM information_schema.ROUTINES "
                "WHERE ROUTINE_SCHEMA = %s AND ROUTINE_TYPE = 'PROCEDURE' ORDER BY ROUTINE_NAME",
                (db_name,),
            )
            procedures = [r[0] for r in cur.fetchall()]

            cur.execute(
                "SELECT TRIGGER_NAME FROM information_schema.TRIGGERS "
                "WHERE TRIGGER_SCHEMA = %s ORDER BY TRIGGER_NAME",
                (db_name,),
            )
            triggers = [r[0] for r in cur.fetchall()]

            return {
                "table_count": len(tables),
                "table_counts": counts,
                "total_rows": sum(counts.values()),
                "content_digests": digests,
                "view_count": len(views),
                "views_queryable": views_queryable,
                "procedure_count": len(procedures),
                "trigger_count": len(triggers),
                "views": views,
                "procedures": procedures,
                "triggers": triggers,
            }
    finally:
        conn.close()


def exec_mysql_admin(env_cfg: dict, sql: str):
    conn = pymysql.connect(
        host=env_cfg["MYSQL_HOST"],
        port=int(env_cfg["MYSQL_PORT"]),
        user=env_cfg["MYSQL_USER"],
        password=env_cfg["MYSQL_PASSWORD"],
        charset="utf8mb4",
        autocommit=True,
    )
    try:
        with conn.cursor() as cur:
            cur.execute(sql)
    finally:
        conn.close()


def restore_dump_into(env_cfg: dict, dump_file: Path, target_db: str, proc_env: dict) -> float:
    cmd_restore = [
        MYSQL_EXE,
        f"-h{env_cfg['MYSQL_HOST']}",
        f"-P{env_cfg['MYSQL_PORT']}",
        f"-u{env_cfg['MYSQL_USER']}",
        "--default-character-set=utf8mb4",
        target_db,
    ]
    t0 = time.perf_counter()
    with open(dump_file, "rb") as f:
        res_r = subprocess.run(cmd_restore, stdin=f, env=proc_env, capture_output=True)
    elapsed_sec = round(time.perf_counter() - t0, 3)
    if res_r.returncode != 0:
        raise RuntimeError(f"Restore into `{target_db}` failed:\n{res_r.stderr.decode('utf-8', errors='replace')}")
    return elapsed_sec


def smoke_test_drill_routines(env_cfg: dict, drill_db: str) -> list[str]:
    """Verify all 5 public entry SPs (which also invoke internal sp_match_env_alerts) are callable inside isolated drill DB."""
    conn = pymysql.connect(
        host=env_cfg["MYSQL_HOST"],
        port=int(env_cfg["MYSQL_PORT"]),
        user=env_cfg["MYSQL_USER"],
        password=env_cfg["MYSQL_PASSWORD"],
        database=drill_db,
        charset="utf8mb4",
    )
    called: list[str] = []
    try:
        with conn.cursor() as cur:
            # SP1 (internally invokes sp_match_env_alerts for hour 2026-11-28 12)
            cur.execute("SELECT COUNT(*) FROM alert_record WHERE dedup_window = '2026-11-28 12'")
            before_sp1_alerts = cur.fetchone()[0]
            cur.execute("CALL sp_ingest_env_data('SEN-001', '2026-11-28 12:00:00', 'TEMP', 39.50, NULL, 'VALID')")
            cur.execute("SELECT COUNT(*) FROM alert_record WHERE dedup_window = '2026-11-28 12'")
            after_sp1_alerts = cur.fetchone()[0]
            assert after_sp1_alerts > before_sp1_alerts, "Expected SP1 to trigger alerts via sp_match_env_alerts"
            called.append("sp_ingest_env_data")
            # SP2 (evaluate in a distinct hour window 2026-11-28 13 so dedup does not mask creation)
            cur.execute("CALL sp_evaluate_and_trigger_alert('SEN-001', 'TEMP', 39.50, '2026-11-28 13:00:00', @cnt)")
            cur.execute("SELECT @cnt")
            created = cur.fetchone()[0]
            assert created >= 2, f"Expected >=2 alerts created by restored SP2, got {created}"
            called.append("sp_evaluate_and_trigger_alert")
            # SP3
            cur.execute("CALL sp_update_resource_with_log('RES-T001', 10.00, 'MATURE', 'ADD', '隔离恢复SP3冒烟', 5)")
            called.append("sp_update_resource_with_log")
            # SP4
            cur.execute(
                "CALL sp_record_device_maintenance('DEV-010', 'REPAIR', '2026-11-28 08:00:00', "
                "'2026-11-28 10:00:00', 8, 'NORMAL', 100.00, '隔离恢复SP4冒烟', '正常')"
            )
            called.append("sp_record_device_maintenance")
            # SP5
            cur.execute(
                "CALL sp_generate_periodic_report('TPL-001', '2026-11-28', 3, '/reports/2026/11/drill.pdf', '隔离恢复SP5冒烟')"
            )
            called.append("sp_generate_periodic_report")
            return called
    finally:
        conn.close()


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    env_cfg = load_env()
    src_db = env_cfg["MYSQL_DATABASE"]
    if not re.fullmatch(r"[A-Za-z0-9_]+", src_db) or src_db.startswith(DRILL_PREFIX):
        raise SystemExit("Invalid source schema for the snapshot drill")
    drill_db = DRILL_PREFIX + uuid4().hex[:12]
    backup_dir = PROJECT_ROOT / "backups"
    backup_dir.mkdir(exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    dump_file = backup_dir / f"{src_db}_full_{ts}.sql"

    proc_env = os.environ.copy()
    proc_env["MYSQL_PWD"] = env_cfg["MYSQL_PASSWORD"]

    created = False
    create_drill_sql = f"CREATE DATABASE `{drill_db}` DEFAULT CHARACTER SET utf8mb4 DEFAULT COLLATE utf8mb4_0900_ai_ci"
    try:
        # Step 1: Inspect live source DB (read-only!)
        before = inspect_database(env_cfg, src_db)
        assert before["table_count"] == 18, f"Expected 18 tables, got {before['table_count']}"
        print(
            f"[1] Source `{src_db}` pre-backup verified (READ-ONLY): "
            f"{before['table_count']} tables, {before['total_rows']} rows, "
            f"{before['view_count']} views, {before['procedure_count']} SPs, {before['trigger_count']} triggers"
        )

        # Step 2: Full logical snapshot dump (single-transaction + routines + triggers + events)
        cmd_dump = [
            MYSQLDUMP_EXE,
            f"-h{env_cfg['MYSQL_HOST']}",
            f"-P{env_cfg['MYSQL_PORT']}",
            f"-u{env_cfg['MYSQL_USER']}",
            "--default-character-set=utf8mb4",
            "--single-transaction",
            "--routines",
            "--triggers",
            "--events",
            src_db,
        ]
        res = subprocess.run(cmd_dump, env=proc_env, capture_output=True)
        if res.returncode != 0:
            raise RuntimeError(f"mysqldump failed:\n{res.stderr.decode('utf-8', errors='replace')}")
        dump_file.write_bytes(res.stdout)
        size_kb = round(dump_file.stat().st_size / 1024.0, 2)
        print(f"[2] Full logical snapshot created: {dump_file.name} ({size_kb} KB)")

        # Step 3: Load into isolated drill DB, then simulate accidental DELETE inside drill DB ONLY
        exec_mysql_admin(env_cfg, create_drill_sql)
        created = True
        restore_dump_into(env_cfg, dump_file, drill_db, proc_env)
        conn_drill = pymysql.connect(
            host=env_cfg["MYSQL_HOST"],
            port=int(env_cfg["MYSQL_PORT"]),
            user=env_cfg["MYSQL_USER"],
            password=env_cfg["MYSQL_PASSWORD"],
            database=drill_db,
            charset="utf8mb4",
        )
        try:
            with conn_drill.cursor() as cur:
                cur.execute("DELETE FROM public_feedback")
                conn_drill.commit()
                cur.execute("SELECT COUNT(*) FROM public_feedback")
                after_delete_cnt = cur.fetchone()[0]
        finally:
            conn_drill.close()
        assert after_delete_cnt == 0
        print(f"[3] Simulated accidental DELETE on `{drill_db}.public_feedback` -> rows left: {after_delete_cnt} (source `{src_db}` untouched)")

        # Step 4: Restore isolated drill DB cleanly from snapshot and measure restore time
        exec_mysql_admin(env_cfg, f"DROP DATABASE `{drill_db}`")
        created = False
        exec_mysql_admin(env_cfg, create_drill_sql)
        created = True
        restore_sec = restore_dump_into(env_cfg, dump_file, drill_db, proc_env)

        # Step 5: Verify 18 table counts, content SHA-256 digests, 15 views, 5 SPs, 5 triggers, and SP execution
        after = inspect_database(env_cfg, drill_db)
        assert after["table_count"] == 18
        assert before["table_counts"] == after["table_counts"], "Table counts mismatch after restore!"
        assert before["content_digests"] == after["content_digests"], "Content SHA-256 digest mismatch after restore!"
        assert after["views_queryable"] == after["view_count"] >= 15
        for key in ("views", "procedures", "triggers"):
            assert before[key] == after[key], f"Restored database objects differ: {key}"
        assert after["procedure_count"] >= 5 and after["trigger_count"] >= 5
        sp_called = smoke_test_drill_routines(env_cfg, drill_db)
        assert len(sp_called) == 5

        print(
            f"[4] Isolated restore succeeded in {restore_sec}s! "
            f"18/18 tables & all 18 SHA-256 digests match 100%, "
            f"{after['views_queryable']} views queryable, 5 public SPs called, {after['trigger_count']} triggers retained."
        )

        report = {
            "drill_mode": "全量逻辑快照隔离恢复演练（不影响源业务库）",
            "timestamp": ts,
            "source_database": src_db,
            "isolated_drill_database": drill_db,
            "backup_file": dump_file.name,
            "backup_size_kb": size_kb,
            "restore_elapsed_seconds": restore_sec,
            "simulated_loss_table": "public_feedback",
            "rows_after_accident": after_delete_cnt,
            "rows_restored": after["table_counts"]["public_feedback"],
            "table_count": after["table_count"],
            "total_rows": after["total_rows"],
            "all_18_tables_match": before["table_counts"] == after["table_counts"],
            "content_digests_count": len(after["content_digests"]),
            "content_digests_match": before["content_digests"] == after["content_digests"],
            "content_digests": after["content_digests"],
            "views_queryable": after["views_queryable"],
            "procedure_count": after["procedure_count"],
            "trigger_count": after["trigger_count"],
            "sp_smoke_called": sp_called,
            "sp_smoke_callable": len(sp_called) == 5,
            "table_counts": after["table_counts"],
        }
        (PROJECT_ROOT / "docs" / "backup_drill_result.json").write_text(
            json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    finally:
        if created:
            exec_mysql_admin(env_cfg, f"DROP DATABASE IF EXISTS `{drill_db}`")
            print(f"[5] Cleaned up isolated drill database `{drill_db}`; source `{src_db}` remained 100% untouched.")


if __name__ == "__main__":
    main()
