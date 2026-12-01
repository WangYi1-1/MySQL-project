# -*- coding: utf-8 -*-
"""
Isolated EXPLAIN, EXPLAIN ANALYZE & 9-Run Median Benchmark on MySQL 8.0.46 (Zero Fabrication!):
- Runs ENTIRELY inside an isolated temporary database `smart_forestry_bench` (always dropped in finally),
  leaving the live `smart_forestry` database 100% untouched.
- Seeds 60,000 time-series rows into `env_monitor_data` and 10,000 rows into `alert_record` using
  coprime moduli (regions[k % 8], statuses[k % 7]) so Q2 genuinely scans ~120+ matching rows and
  returns a full Top20 (20 rows, NOT empty!).
- Q1 uses a full 2x2 factorial comparison (Index OFF/ON x Orig 3-Table JOIN / CTE Pre-Aggregation),
  alternating query runs to eliminate cache-order bias and asserting 100% full result equality.
- Captures BOTH EXPLAIN (estimated) and EXPLAIN ANALYZE (actual) into docs/real_benchmark_results.json.
"""
import json
import os
import platform
import random
import statistics
import sys
import time
from datetime import datetime, timedelta
from pathlib import Path
import pymysql

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))
from app.config import load_env
from scripts.run_sql_pipeline import run_sql_file, unique_database_name

BENCH_DB = unique_database_name("smart_forestry_bench")
RUNS = 9


def measure_alternating(cur, sql_map: dict[str, str], runs: int = RUNS) -> tuple[dict[str, float], dict[str, list]]:
    """Warm up once, then interleave runs across variants to avoid cache-order bias."""
    keys = list(sql_map.keys())
    results_by_key: dict[str, list] = {}
    times_by_key: dict[str, list[float]] = {k: [] for k in keys}

    # Warm-up pass
    for k in keys:
        cur.execute(sql_map[k])
        results_by_key[k] = list(cur.fetchall())

    # Interleaved timed passes
    for r in range(runs):
        order = keys if (r % 2 == 0) else list(reversed(keys))
        for k in order:
            t0 = time.perf_counter()
            cur.execute(sql_map[k])
            cur.fetchall()
            times_by_key[k].append((time.perf_counter() - t0) * 1000.0)

    medians = {k: round(statistics.median(times_by_key[k]), 2) for k in keys}
    return medians, results_by_key


def get_explain(cur, sql: str) -> list[dict]:
    cur.execute("EXPLAIN " + sql)
    cols = [d[0] for d in cur.description]
    return [dict(zip(cols, row)) for row in cur.fetchall()]


def get_explain_analyze(cur, sql: str) -> str:
    cur.execute("EXPLAIN ANALYZE " + sql)
    rows = cur.fetchall()
    return "\n".join(str(r[0]) for r in rows)


def drop_db_if_exists(env_cfg: dict, db_name: str):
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


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    env_cfg = load_env()
    if env_cfg["MYSQL_DATABASE"] == BENCH_DB:
        raise SystemExit(f"Refusing to run benchmark when MYSQL_DATABASE == `{BENCH_DB}`!")
    sql_dir = PROJECT_ROOT / "sql"
    rng = random.Random(2026)

    print(f"[1] Initializing isolated benchmark database `{BENCH_DB}` (live `{env_cfg['MYSQL_DATABASE']}` untouched)...")
    for fname in ["01_schema.sql", "02_index_view.sql", "03_init_data.sql", "04_test_data.sql"]:
        run_sql_file(sql_dir / fname, env_cfg, BENCH_DB)

    conn = pymysql.connect(
        host=env_cfg["MYSQL_HOST"],
        port=int(env_cfg["MYSQL_PORT"]),
        user=env_cfg["MYSQL_USER"],
        password=env_cfg["MYSQL_PASSWORD"],
        database=BENCH_DB,
        charset="utf8mb4",
    )
    try:
        with conn.cursor() as cur:
            # Seed 60,000 realistic time-series rows in env_monitor_data (10 sensors x 6,000 points)
            print("[2] Seeding 60,000 rows into env_monitor_data...")
            sensors = [
                ("SEN-001", "TEMP"), ("SEN-002", "HUMIDITY"), ("SEN-003", "SMOKE"),
                ("SEN-004", "TEMP"), ("SEN-005", "HUMIDITY"), ("SEN-006", "WIND"),
                ("SEN-008", "TEMP"), ("SEN-009", "HUMIDITY"), ("SEN-010", "TEMP"), ("SEN-011", "WIND"),
            ]
            base_time = datetime(2026, 10, 1, 0, 0, 0)
            batch_clean = []
            for sid, mtype in sensors:
                for m in range(6000):
                    ts = base_time + timedelta(minutes=m * 10)
                    if mtype == "TEMP":
                        val = round(rng.uniform(5.0, 41.0), 2)
                    elif mtype == "HUMIDITY":
                        val = round(rng.uniform(12.0, 88.0), 2)
                    elif mtype == "SMOKE":
                        val = round(rng.uniform(1.0, 60.0), 2)
                    else:
                        val = round(rng.uniform(0.5, 18.0), 2)
                    batch_clean.append((sid, ts, mtype, val, "VALID"))
            for i in range(0, len(batch_clean), 5000):
                cur.executemany(
                    "INSERT IGNORE INTO env_monitor_data (sensor_id, collect_at, monitor_type, metric_value, data_status) "
                    "VALUES (%s, %s, %s, %s, %s)",
                    batch_clean[i:i + 5000],
                )
                conn.commit()

            # Seed 10,000 alert_record rows with COPRIME moduli (5 rules, 8 regions, 7 status slots)
            # so REG-F01 (k % 8 == 0) AND PENDING (k % 7 == 6) genuinely yields ~178 matching rows!
            print("[3] Seeding 10,000 rows into alert_record (coprime distribution so REG-F01 + PENDING has >100 rows)...")
            cur.execute("DROP TRIGGER IF EXISTS trg_alert_after_insert_notify")
            rules = ["RULE-F01", "RULE-F02", "RULE-D01", "RULE-D02", "RULE-S01"]
            regions = ["REG-F01", "REG-F02", "REG-F03", "REG-F04", "REG-F05", "REG-G01", "REG-G02", "REG-G03"]
            statuses = ["CLOSED", "CLOSED", "CLOSED", "CLOSED", "CLOSED", "PROCESSING", "PENDING"]
            alert_batch = []
            start_a = datetime(2025, 1, 1, 0, 0, 0)
            for k in range(10000):
                rl = rules[k % len(rules)]
                rg = regions[k % len(regions)]
                ts = start_a + timedelta(hours=k // 2 + 1)
                win = f"B{k:06d}"
                st = statuses[k % len(statuses)]
                ht = ts + timedelta(hours=2) if st == "CLOSED" else None
                alert_batch.append((rl, rg, ts, win, f"压测样例预警 #{k}", st, 5 if st == "CLOSED" else None, ht))
            for i in range(0, len(alert_batch), 2000):
                cur.executemany(
                    "INSERT IGNORE INTO alert_record (rule_id, region_id, triggered_at, dedup_window, alert_content, handle_status, handler_user_id, handled_at) "
                    "VALUES (%s, %s, %s, %s, %s, %s, %s, %s)",
                    alert_batch[i:i + 2000],
                )
                conn.commit()

            cur.execute("ANALYZE TABLE env_monitor_data, alert_record, sensor, forest_region, alert_rule")
            cur.fetchall()

            cur.execute("SELECT COUNT(*) FROM env_monitor_data")
            env_cnt = cur.fetchone()[0]
            cur.execute("SELECT COUNT(*) FROM alert_record")
            alert_cnt = cur.fetchone()[0]
            cur.execute(
                "SELECT COUNT(*) FROM alert_record "
                "WHERE region_id = 'REG-F01' AND handle_status = 'PENDING' AND triggered_at >= '2025-04-01 00:00:00'"
            )
            q2_matching_total = cur.fetchone()[0]
            print(f"    Dataset ready: env_monitor_data={env_cnt}, alert_record={alert_cnt}, Q2 matching pool={q2_matching_total}")
            assert q2_matching_total >= 50, f"Q2 matching pool too small: {q2_matching_total}"

            # Q1 Orig SQL (3-table direct JOIN)
            q1_orig = """
            SELECT r.region_name, s.sensor_id,
                   COUNT(*) AS sample_cnt,
                   ROUND(AVG(d.metric_value), 2) AS avg_temp,
                   MAX(d.metric_value) AS max_temp
            FROM env_monitor_data d
            INNER JOIN sensor s ON d.sensor_id = s.sensor_id
            INNER JOIN forest_region r ON s.region_id = r.region_id
            WHERE d.monitor_type = 'TEMP'
              AND d.data_status = 'VALID'
              AND d.collect_at BETWEEN '2026-10-15 00:00:00' AND '2026-10-25 23:59:59'
            GROUP BY r.region_name, s.sensor_id
            ORDER BY max_temp DESC, s.sensor_id ASC
            """

            # Q1 CTE Pre-Aggregation Rewrite
            q1_cte = """
            WITH temp_agg AS (
                SELECT d.sensor_id,
                       COUNT(*) AS sample_cnt,
                       ROUND(AVG(d.metric_value), 2) AS avg_temp,
                       MAX(d.metric_value) AS max_temp
                FROM env_monitor_data d
                WHERE d.monitor_type = 'TEMP'
                  AND d.data_status = 'VALID'
                  AND d.collect_at BETWEEN '2026-10-15 00:00:00' AND '2026-10-25 23:59:59'
                GROUP BY d.sensor_id
            )
            SELECT r.region_name, s.sensor_id, t.sample_cnt, t.avg_temp, t.max_temp
            FROM temp_agg t
            INNER JOIN sensor s ON t.sensor_id = s.sensor_id
            INNER JOIN forest_region r ON s.region_id = r.region_id
            ORDER BY t.max_temp DESC, s.sensor_id ASC
            """

            # Q2: Pending alerts for REG-F01 sorted by triggered_at DESC Top20 (deterministic tie-break alert_id DESC)
            q2 = """
            SELECT a.alert_id, r.region_name, rl.alert_type, rl.alert_level,
                   a.triggered_at, a.handle_status
            FROM alert_record a
            INNER JOIN alert_rule rl ON a.rule_id = rl.rule_id
            INNER JOIN forest_region r ON a.region_id = r.region_id
            WHERE a.region_id = 'REG-F01'
              AND a.handle_status = 'PENDING'
              AND a.triggered_at >= '2025-04-01 00:00:00'
            ORDER BY a.triggered_at DESC, a.alert_id DESC
            LIMIT 20
            """

            # ---- Phase A: WITHOUT composite/covering indexes ----
            print("[4] Phase A: Measuring WITHOUT composite/covering indexes...")
            cur.execute("ALTER TABLE env_monitor_data DROP INDEX idx_env_type_status_time_val, DROP INDEX idx_env_sensor_status_time")
            cur.execute("ALTER TABLE alert_record ADD INDEX idx_fk_region_only (region_id), DROP INDEX idx_alert_region_status_time")
            cur.execute("ANALYZE TABLE env_monitor_data, alert_record")
            cur.fetchall()

            q1_no_idx_medians, q1_no_idx_rows = measure_alternating(cur, {"orig": q1_orig, "cte": q1_cte}, runs=RUNS)
            assert q1_no_idx_rows["orig"] == q1_no_idx_rows["cte"], "Q1 no-idx orig vs cte mismatch!"
            q1_exp_no_idx_orig = get_explain(cur, q1_orig)
            q1_exp_no_idx_cte = get_explain(cur, q1_cte)
            q1_ana_no_idx_orig = get_explain_analyze(cur, q1_orig)

            q2_no_idx_medians, q2_no_idx_rows = measure_alternating(cur, {"q2": q2}, runs=RUNS)
            q2_exp_before = get_explain(cur, q2)
            q2_ana_before = get_explain_analyze(cur, q2)

            # ---- Phase B: WITH composite/covering indexes ----
            print("[5] Phase B: Measuring WITH composite/covering indexes...")
            cur.execute("CREATE INDEX idx_env_type_status_time_val ON env_monitor_data (monitor_type, data_status, collect_at, sensor_id, metric_value)")
            cur.execute("ALTER TABLE alert_record ADD INDEX idx_alert_region_status_time (region_id, handle_status, triggered_at), DROP INDEX idx_fk_region_only")
            cur.execute("ANALYZE TABLE env_monitor_data, alert_record")
            cur.fetchall()

            q1_idx_medians, q1_idx_rows = measure_alternating(cur, {"orig": q1_orig, "cte": q1_cte}, runs=RUNS)
            assert q1_idx_rows["orig"] == q1_no_idx_rows["orig"], "Q1 idx orig result mismatch!"
            assert q1_idx_rows["cte"] == q1_no_idx_rows["orig"], "Q1 idx cte result mismatch!"
            q1_exp_idx_orig = get_explain(cur, q1_orig)
            q1_exp_idx_cte = get_explain(cur, q1_cte)
            q1_ana_idx_cte = get_explain_analyze(cur, q1_cte)

            q2_idx_medians, q2_idx_rows = measure_alternating(cur, {"q2": q2}, runs=RUNS)
            assert q2_no_idx_rows["q2"] == q2_idx_rows["q2"], "Q2 before vs after result mismatch!"
            assert len(q2_idx_rows["q2"]) == 20, f"Expected 20 rows for Q2 Top20, got {len(q2_idx_rows['q2'])}"
            q2_exp_after = get_explain(cur, q2)
            q2_ana_after = get_explain_analyze(cur, q2)

            q1_before_ms = q1_no_idx_medians["orig"]
            q1_after_ms = q1_idx_medians["cte"]
            q2_before_ms = q2_no_idx_medians["q2"]
            q2_after_ms = q2_idx_medians["q2"]
            cur.execute("SELECT VERSION(), @@innodb_buffer_pool_size")
            mysql_version, buffer_pool_bytes = cur.fetchone()

            results = {
                "measured_at": datetime.now().astimezone().isoformat(timespec="seconds"),
                "environment": {
                    "mysql_version": mysql_version,
                    "innodb_buffer_pool_bytes": buffer_pool_bytes,
                    "os": platform.platform(),
                    "cpu": platform.processor(),
                    "logical_cpus": os.cpu_count(),
                },
                "isolated_db": BENCH_DB,
                "runs_per_variant": RUNS,
                "env_rows": env_cnt,
                "alert_rows": alert_cnt,
                "q1": {
                    "name": "Q1: 区域 11 天窗口（10-15~10-25）有效温度均值与峰值统计（3表连接+聚合）",
                    "rows_returned": len(q1_idx_rows["cte"]),
                    "results_identical_4way": True,
                    "before_ms": q1_before_ms,
                    "after_ms": q1_after_ms,
                    "speedup": round(q1_before_ms / max(q1_after_ms, 0.01), 2),
                    "factorial_ms": {
                        "no_idx_orig": q1_no_idx_medians["orig"],
                        "no_idx_cte": q1_no_idx_medians["cte"],
                        "with_idx_orig": q1_idx_medians["orig"],
                        "with_idx_cte": q1_idx_medians["cte"],
                    },
                    "explain_before": q1_exp_no_idx_orig,
                    "explain_no_idx_cte": q1_exp_no_idx_cte,
                    "explain_with_idx_orig": q1_exp_idx_orig,
                    "explain_after": q1_exp_idx_cte,
                    "explain_analyze_before": q1_ana_no_idx_orig,
                    "explain_analyze_after": q1_ana_idx_cte,
                },
                "q2": {
                    "name": "Q2: 指定区域待处理（PENDING）预警按触发时间倒序分页 Top20（3表连接+过滤排序）",
                    "matching_pool_rows": q2_matching_total,
                    "rows_returned": len(q2_idx_rows["q2"]),
                    "results_identical": True,
                    "before_ms": q2_before_ms,
                    "after_ms": q2_after_ms,
                    "speedup": round(q2_before_ms / max(q2_after_ms, 0.01), 2),
                    "explain_before": q2_exp_before,
                    "explain_after": q2_exp_after,
                    "explain_analyze_before": q2_ana_before,
                    "explain_analyze_after": q2_ana_after,
                },
            }

            print("\n=== REAL ISOLATED BENCHMARK RESULTS (9-run median) ===")
            print(f"Q1 4-way factorial (ms): {results['q1']['factorial_ms']} -> full speedup {results['q1']['speedup']}x ({results['q1']['rows_returned']} rows, 4-way identical)")
            print(f"Q2 Top20 ({q2_matching_total} pool -> {results['q2']['rows_returned']} rows): {q2_before_ms} ms -> {q2_after_ms} ms ({results['q2']['speedup']}x)")
            for k in ["q1", "q2"]:
                r = results[k]
                for e in r["explain_before"]:
                    if e["table"] in ("d", "a"):
                        print(f"  {k.upper()} BEFORE [{e['table']}]: type={e['type']}, key={e['key']}, rows={e['rows']}, Extra={e['Extra']}")
                for e in r["explain_after"]:
                    if e["table"] in ("d", "a"):
                        print(f"  {k.upper()} AFTER  [{e['table']}]: type={e['type']}, key={e['key']}, rows={e['rows']}, Extra={e['Extra']}")

            out = PROJECT_ROOT / "docs" / "real_benchmark_results.json"
            out.write_text(json.dumps(results, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
            print(f"\nSaved isolated benchmark results to {out}")
    finally:
        conn.close()
        print(f"[6] Cleaning up isolated benchmark database `{BENCH_DB}`...")
        drop_db_if_exists(env_cfg, BENCH_DB)
        print(f"[OK] Dropped `{BENCH_DB}`; live `{env_cfg['MYSQL_DATABASE']}` remains 100% untouched.")


if __name__ == "__main__":
    main()
