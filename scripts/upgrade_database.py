"""Upgrade the existing course schema in place, preserving its business rows."""
import argparse
import re
import sys
from pathlib import Path

import pymysql

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))
from app.config import load_env
from scripts.run_sql_pipeline import execute_mysql_script, rewrite_target_db


ADDED_COLUMNS = {
    "forest_region": {"is_public_env": "TINYINT(1) NOT NULL DEFAULT 0"},
    "alert_rule": {
        "secondary_monitor_type": "VARCHAR(16) DEFAULT NULL",
        "secondary_operator": "VARCHAR(8) DEFAULT NULL",
        "secondary_threshold_value": "DECIMAL(10,2) DEFAULT NULL",
    },
    "resource_change_log": {
        "before_stage": "VARCHAR(16) DEFAULT NULL",
        "after_stage": "VARCHAR(16) DEFAULT NULL",
    },
    "generated_report": {"published_at": "DATETIME DEFAULT NULL"},
}


def upgrade_database(target: str | None = None) -> None:
    cfg = load_env()
    database = target or cfg["MYSQL_DATABASE"]
    if not re.fullmatch(r"[A-Za-z0-9_]{1,64}", database):
        raise ValueError("数据库名不合法")
    schema = (PROJECT_ROOT / "sql" / "01_schema.sql").read_text(encoding="utf-8")
    seed = (PROJECT_ROOT / "sql" / "03_init_data.sql").read_text(encoding="utf-8")
    objects = (PROJECT_ROOT / "sql" / "02_index_view.sql").read_text(encoding="utf-8")
    # The configured database must be the expected project, never a database guessed by name.
    expected_tables = set(re.findall(r"(?m)^CREATE TABLE (\w+) \(", schema))
    added_checks = {
        ("alert_rule", "ck_rule_secondary"): re.search(
            r"CONSTRAINT ck_rule_secondary CHECK \([\s\S]*?\n    \)", schema
        ).group(),
        ("forest_region", "ck_region_public_env"): "CONSTRAINT ck_region_public_env CHECK (is_public_env IN (0, 1))",
    }
    role_rows = re.findall(r"(?m)^\((?:6|7|8|9|10), '([A-Z_]+)', '([^']+)', '([^']+)'\)[,;]", seed)
    if len(role_rows) != 5:
        raise RuntimeError("角色种子与迁移元数据不一致")
    conn = pymysql.connect(
        host=cfg["MYSQL_HOST"], port=int(cfg["MYSQL_PORT"]), user=cfg["MYSQL_USER"],
        password=cfg["MYSQL_PASSWORD"], database=database, charset="utf8mb4", autocommit=True,
    )
    try:
        with conn.cursor() as cur:
            lock_name = f"forestry_upgrade:{database}"[:64]
            cur.execute("SELECT GET_LOCK(%s, 0)", (lock_name,))
            if cur.fetchone()[0] != 1:
                raise RuntimeError("该库正在升级")
            cur.execute("SHOW FULL TABLES WHERE Table_type = 'BASE TABLE'")
            if set(row[0] for row in cur.fetchall()) != expected_tables:
                raise RuntimeError("表结构清单与智慧林草系统不一致")

            for table, columns in ADDED_COLUMNS.items():
                cur.execute(f"SHOW COLUMNS FROM `{table}`")
                current = {row[0] for row in cur.fetchall()}
                changes = [f"ADD COLUMN `{col}` {definition}" for col, definition in columns.items()
                           if col not in current]
                if changes:
                    cur.execute(f"ALTER TABLE `{table}` " + ", ".join(changes))
            for (table, name), definition in added_checks.items():
                cur.execute(
                    "SELECT CONSTRAINT_NAME FROM information_schema.TABLE_CONSTRAINTS "
                    "WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = %s AND CONSTRAINT_NAME = %s",
                    (table, name),
                )
                if cur.fetchone() is None:
                    cur.execute(f"ALTER TABLE `{table}` ADD {definition}")
            for name in ("fk_rc_res", "fk_rc_user"):
                replacement = f"{name}_history"
                cur.execute(
                    "SELECT UPDATE_RULE FROM information_schema.REFERENTIAL_CONSTRAINTS "
                    "WHERE CONSTRAINT_SCHEMA = DATABASE() AND CONSTRAINT_NAME = %s",
                    (name,),
                )
                row = cur.fetchone()
                if row and row[0] == "CASCADE":
                    fk = re.search(rf"CONSTRAINT {replacement}\s+FOREIGN KEY [^\n]+\n\s+ON UPDATE RESTRICT ON DELETE RESTRICT", schema)
                    cur.execute(f"ALTER TABLE resource_change_log DROP FOREIGN KEY `{name}`, ADD {fk.group()}")
            for code, name, desc in role_rows:
                cur.execute(
                    "INSERT INTO sys_role (role_code, role_name, description) "
                    "SELECT %s, %s, %s WHERE NOT EXISTS (SELECT 1 FROM sys_role WHERE role_code = %s)",
                    (code, name, desc, code),
                )

            # The existing installation already has the original six indexes.
            definition_start = objects.index("CREATE OR REPLACE VIEW")
            definitions = "USE smart_forestry;\n" + objects[definition_start:]
            definitions = re.sub(
                r"(?m)^CREATE (PROCEDURE|TRIGGER) (\w+)",
                r"DROP \1 IF EXISTS \2$$\nCREATE \1 \2",
                definitions,
            )
            execute_mysql_script(rewrite_target_db(definitions, database), cfg, "刷新视图、存储过程与触发器")
    finally:
        conn.close()
    print(f"[OK] {database} 已升级，保留原有业务记录。")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--database", help="Existing course database, defaults to MYSQL_DATABASE")
    upgrade_database(parser.parse_args().database)
