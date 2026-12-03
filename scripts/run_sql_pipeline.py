# -*- coding: utf-8 -*-
"""
Execute SQL scripts 01~04 against the configured target database (never hardcoded to smart_forestry
when MYSQL_DATABASE or --database differs), verify 18 tables / 15 views / 5 SPs / 5 triggers,
and assert 100% column & row equality across all 15 A/B query pairs in 05_queries.sql.
"""
import argparse
import json
import os
import re
import subprocess
import sys
from pathlib import Path
from uuid import uuid4
import pymysql

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))
from app.config import load_env

MYSQL_EXE = r"C:\Program Files\MySQL\MySQL Server 8.0\bin\mysql.exe"


def rewrite_target_db(sql_text: str, target_db: str) -> str:
    """Safely retarget DDL/DML scripts to target_db when executing against an alternate/isolated DB."""
    if target_db == "smart_forestry":
        return sql_text
    if not re.fullmatch(r"[A-Za-z0-9_]+", target_db):
        raise ValueError(f"Unsafe database name: {target_db}")
    out = re.sub(r"DROP\s+DATABASE\s+IF\s+EXISTS\s+`?smart_forestry`?\s*;", f"DROP DATABASE IF EXISTS `{target_db}`;", sql_text, flags=re.IGNORECASE)
    out = re.sub(r"CREATE\s+DATABASE\s+`?smart_forestry`?", f"CREATE DATABASE `{target_db}`", out, flags=re.IGNORECASE)
    out = re.sub(r"USE\s+`?smart_forestry`?\s*;", f"USE `{target_db}`;", out, flags=re.IGNORECASE)
    return out


def unique_database_name(prefix: str) -> str:
    return f"{prefix}_{uuid4().hex[:12]}"


def execute_mysql_script(sql_text: str, env_cfg: dict, description: str) -> None:
    cmd = [
        MYSQL_EXE,
        f"-h{env_cfg['MYSQL_HOST']}",
        f"-P{env_cfg['MYSQL_PORT']}",
        f"-u{env_cfg['MYSQL_USER']}",
        "--default-character-set=utf8mb4",
    ]
    proc_env = os.environ.copy()
    proc_env["MYSQL_PWD"] = env_cfg["MYSQL_PASSWORD"]
    res = subprocess.run(cmd, input=sql_text.encode("utf-8"), env=proc_env, capture_output=True)
    if res.returncode != 0:
        raise RuntimeError(f"Failed executing {description}:\n{res.stderr.decode('utf-8', errors='replace')}")


def run_sql_file(sql_file: Path, env_cfg: dict, target_db: str, *, allow_reset: bool = False):
    sql_text = rewrite_target_db(sql_file.read_text(encoding="utf-8"), target_db)
    if not allow_reset:
        # CREATE DATABASE deliberately fails if the target already exists.
        sql_text = re.sub(r"(?im)^DROP DATABASE IF EXISTS (?:`[A-Za-z0-9_]+`|[A-Za-z0-9_]+);\s*", "", sql_text)
    execute_mysql_script(sql_text, env_cfg, f"{sql_file.name} on `{target_db}`")
    print(f"[OK] Executed {sql_file.name} on `{target_db}`")


def parse_ab_query_pairs(sql_file: Path) -> list[dict]:
    """Parse 05_queries.sql into ordered pairs [{id, impl_a, impl_b}]."""
    text = sql_file.read_text(encoding="utf-8")
    current_qid: str | None = None
    current_impl: str | None = None
    pairs: dict[str, dict] = {}
    order: list[str] = []
    buf: list[str] = []

    def flush():
        nonlocal buf
        stmt = "\n".join(buf).strip()
        buf = []
        if not stmt or stmt.upper().startswith("USE "):
            return
        if current_qid is None or current_impl is None:
            raise ValueError(f"Statement outside Qx-y / 实现A|B marker:\n{stmt[:120]}")
        pairs[current_qid][current_impl] = stmt

    for line in text.splitlines():
        s = line.strip()
        m_q = re.match(r"^--\s*(Q\d+-\d+)\s*[：:]", s)
        if m_q:
            flush()
            current_qid = m_q.group(1)
            current_impl = None
            if current_qid not in pairs:
                pairs[current_qid] = {"id": current_qid, "A": None, "B": None}
                order.append(current_qid)
            continue
        m_i = re.match(r"^--\s*实现\s*([AB])\b", s)
        if m_i:
            flush()
            current_impl = m_i.group(1)
            continue
        if not s or s.startswith("--"):
            continue
        buf.append(line)
        if s.endswith(";"):
            flush()
    flush()

    result = [pairs[qid] for qid in order]
    for p in result:
        if not p["A"] or not p["B"]:
            raise ValueError(f"Incomplete A/B pair for {p['id']}")
    return result


VERIFY_DB = "smart_forestry_verify"


def _drop_db_if_exists(env_cfg: dict, db_name: str):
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
            cur.execute(f"DROP DATABASE IF EXISTS `{db_name}`")
    finally:
        conn.close()


def deploy_and_verify(target_db: str | None = None, write_json: bool = True,
                      cleanup: bool = False, allow_reset: bool = False) -> dict:
    env_cfg = load_env()
    db_name = target_db or unique_database_name(VERIFY_DB)
    sql_dir = PROJECT_ROOT / "sql"
    owns_database = False

    try:
        for fname in ["01_schema.sql", "02_index_view.sql", "03_init_data.sql", "04_test_data.sql"]:
            run_sql_file(sql_dir / fname, env_cfg, db_name, allow_reset=allow_reset)
            owns_database = True

        conn = pymysql.connect(
            host=env_cfg["MYSQL_HOST"],
            port=int(env_cfg["MYSQL_PORT"]),
            user=env_cfg["MYSQL_USER"],
            password=env_cfg["MYSQL_PASSWORD"],
            database=db_name,
            charset="utf8mb4",
        )
        summary: dict = {
            "database": db_name,
            "isolated_verification": db_name != env_cfg["MYSQL_DATABASE"],
            "tables": {},
            "total_baseline_rows": 0,
            "views": [],
            "procedures": [],
            "triggers": [],
            "queries_ok": 0,
            "ab_pairs_total": 0,
            "ab_pairs_equal": 0,
            "ab_pair_details": [],
        }
        try:
            with conn.cursor() as cur:
                cur.execute("SHOW FULL TABLES WHERE Table_type = 'BASE TABLE'")
                tables = sorted(r[0] for r in cur.fetchall())
                cur.execute("SELECT VERSION()")
                summary["mysql_version"] = cur.fetchone()[0]
                print(f"\n=== Base Tables ({len(tables)}) ===")
                for t in tables:
                    cur.execute(f"SELECT COUNT(*) FROM `{t}`")
                    cnt = cur.fetchone()[0]
                    summary["tables"][t] = cnt
                    print(f"  {t:25s}: {cnt} rows")
                summary["total_baseline_rows"] = sum(summary["tables"].values())
                assert len(tables) == 18, f"Expected 18 base tables, got {len(tables)}"
                undersized = {t: n for t, n in summary["tables"].items() if n < 10}
                assert not undersized, f"Tables with fewer than 10 seed rows: {undersized}"

                cur.execute("SHOW FULL TABLES WHERE Table_type = 'VIEW'")
                summary["views"] = sorted(r[0] for r in cur.fetchall())
                print(f"\n=== Views ({len(summary['views'])}) ===")
                for v in summary["views"]:
                    cur.execute(f"SELECT COUNT(*) FROM `{v}`")
                    print(f"  {v:30s}: {cur.fetchone()[0]} rows")
                assert len(summary["views"]) == 15, f"Expected 15 views, got {len(summary['views'])}"

                cur.execute(
                    "SELECT ROUTINE_NAME FROM information_schema.ROUTINES "
                    "WHERE ROUTINE_SCHEMA = %s AND ROUTINE_TYPE = 'PROCEDURE' ORDER BY ROUTINE_NAME",
                    (db_name,),
                )
                summary["procedures"] = [r[0] for r in cur.fetchall()]
                print(f"\n=== Stored Procedures ({len(summary['procedures'])}) ===", summary["procedures"])
                assert set(summary["procedures"]) == {
                    "sp_ingest_env_data", "sp_evaluate_and_trigger_alert", "sp_match_env_alerts",
                    "sp_update_resource_with_log", "sp_record_device_maintenance", "sp_generate_periodic_report",
                }, f"Unexpected procedures: {summary['procedures']}"

                cur.execute(
                    "SELECT TRIGGER_NAME FROM information_schema.TRIGGERS "
                    "WHERE TRIGGER_SCHEMA = %s ORDER BY TRIGGER_NAME",
                    (db_name,),
                )
                summary["triggers"] = [r[0] for r in cur.fetchall()]
                print(f"=== Triggers ({len(summary['triggers'])}) ===", summary["triggers"])
                assert {
                    "trg_env_data_after_insert", "trg_alert_after_insert_notify",
                    "trg_resource_log_prevent_delete", "trg_resource_log_prevent_update",
                    "trg_device_status_fault_alert", "trg_report_prevent_unapproved", "trg_report_prevent_delete",
                } <= set(summary["triggers"]), f"Missing required triggers: {summary['triggers']}"

                # Verify all 15 A/B pairs execute AND return identical columns and rows
                pairs = parse_ab_query_pairs(sql_dir / "05_queries.sql")
                summary["ab_pairs_total"] = len(pairs)
                assert len(pairs) == 15, f"Expected 15 A/B query pairs, got {len(pairs)}"

                print(f"\n=== Verifying 05_queries.sql ({len(pairs)} A/B pairs = {len(pairs) * 2} queries) ===")
                for pair in pairs:
                    qid = pair["id"]
                    cur.execute(pair["A"])
                    cols_a = [d[0] for d in cur.description]
                    rows_a = list(cur.fetchall())
                    summary["queries_ok"] += 1

                    cur.execute(pair["B"])
                    cols_b = [d[0] for d in cur.description]
                    rows_b = list(cur.fetchall())
                    summary["queries_ok"] += 1

                    if cols_a != cols_b:
                        raise AssertionError(f"[{qid}] Column mismatch!\n  A: {cols_a}\n  B: {cols_b}")
                    if rows_a != rows_b:
                        raise AssertionError(
                            f"[{qid}] Result mismatch!\n  A ({len(rows_a)} rows): {rows_a[:3]}\n  B ({len(rows_b)} rows): {rows_b[:3]}"
                        )
                    summary["ab_pairs_equal"] += 1
                    plans = {}
                    for impl in ("A", "B"):
                        cur.execute("EXPLAIN " + pair[impl])
                        columns = [item[0] for item in cur.description]
                        plans[impl] = [dict(zip(columns, row)) for row in cur.fetchall()]
                    # Measure 9 alternating warm runs per implementation (A vs B) on the baseline dataset
                    import statistics, time as _time
                    timings = {"A": [], "B": []}
                    for r_idx in range(9):
                        order = ("A", "B") if r_idx % 2 == 0 else ("B", "A")
                        for impl in order:
                            t0 = _time.perf_counter()
                            cur.execute(pair[impl])
                            cur.fetchall()
                            timings[impl].append((_time.perf_counter() - t0) * 1000.0)
                    med_a = round(statistics.median(timings["A"]), 3)
                    med_b = round(statistics.median(timings["B"]), 3)
                    summary["ab_pair_details"].append({
                        "id": qid,
                        "columns": cols_a,
                        "row_count": len(rows_a),
                        "equal": True,
                        "median_ms": {"A": med_a, "B": med_b, "runs": 9},
                        "explain": plans,
                    })
                    print(f"  [EQUAL OK] {qid}: {len(cols_a)} cols, {len(rows_a)} rows | median A={med_a:.3f}ms vs B={med_b:.3f}ms")

                assert summary["ab_pairs_equal"] == 15
                print(f"\n[OK] All {summary['queries_ok']} queries executed and all {summary['ab_pairs_equal']}/15 A/B pairs matched 100%!")
        finally:
            conn.close()
    finally:
        if cleanup and owns_database and db_name != env_cfg["MYSQL_DATABASE"]:
            _drop_db_if_exists(env_cfg, db_name)
            print(f"[OK] Cleaned up isolated verify database `{db_name}`; live `{env_cfg['MYSQL_DATABASE']}` untouched.")

    if write_json:
        docs_dir = PROJECT_ROOT / "docs"
        docs_dir.mkdir(exist_ok=True)
        (docs_dir / "schema_verification.json").write_text(
            json.dumps(summary, ensure_ascii=False, indent=2, default=str), encoding="utf-8"
        )
    return summary


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    env_cfg = load_env()
    parser = argparse.ArgumentParser(
        description="Deploy & verify Smart Forestry SQL pipeline in a fresh isolated database by default"
    )
    parser.add_argument("--database", default=None, help="Explicit target database name")
    parser.add_argument(
        "--init-live",
        action="store_true",
        help="Explicitly drop & rebuild configured MYSQL_DATABASE (disabled by default to protect live DB)",
    )
    parser.add_argument("--no-json", action="store_true", help="Do not overwrite docs/schema_verification.json")
    args = parser.parse_args()

    live_db = env_cfg["MYSQL_DATABASE"]
    if args.init_live:
        target = args.database or live_db
        deploy_and_verify(target_db=target, write_json=not args.no_json, cleanup=False, allow_reset=True)
    else:
        target = args.database or unique_database_name(VERIFY_DB)
        if target == live_db:
            raise SystemExit(
                f"Refusing to DROP/recreate live database `{live_db}` without explicit --init-live flag!"
            )
        deploy_and_verify(target_db=target, write_json=not args.no_json, cleanup=(args.database is None))


if __name__ == "__main__":
    main()
